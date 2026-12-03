"""Export a one-way Excel projection and recommendation workbook for a filing snapshot.

The workbook is generated from the active snapshot (and optional memo). Edits made in
Excel never flow back to the dashboard or the JSON snapshot; export again to refresh.
Every formula cell also stores the value of the Python reference model below, so viewers
that do not recalculate still show consistent numbers, and Excel's recalculation can be
checked against an independent implementation (see verify_excel.py).
"""
import argparse
import io
import json
import math
import re
import sys
from datetime import date, datetime, timezone
from pathlib import Path
from urllib.parse import urlsplit

from analyst import ROOT, packet
from ratings import proposal_rating

YEARS = 5
APPLE_PATH = ROOT / "examples/apple.json"
SOURCES_PATH = ROOT / "examples/apple-valuation-sources.json"
MEMO_PATH = ROOT / "examples/apple-claude.md"
EXAMPLE = ROOT / "examples/apple-investment-model.xlsx"
SHEETS = ("About", "Proposal", "Inputs", "Projections", "Valuation", "Historical", "Memo")
MEMO_LIMIT = 20000
TEXT_LIMIT = 2000
BAD_CHARS = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ud800-\udfff￾￿]")
SAVED_MEMO_NOTE = (
    "Reviewer note: the director attributes the FCF margin decline to higher capex. The cash flow "
    "bridge shows lower operating cash flow explains about 67% of the $10.04 billion FCF decline and "
    "higher capex about 33%. The evidence packet also cannot establish pricing power.")
ONE_WAY = ("One-way export: this file is generated from the dashboard snapshot. Edits here do not flow "
           "back to the dashboard or the JSON snapshot. Export again to refresh the historical figures.")
TIMING = ("Timing: FY labels use the calendar year in which the fiscal year ends. Projected period ends are "
          "approximate (same day, later years). Implied change compares the target value with the dated price "
          "at one point in time. It is not annualized, excludes dividends, and the model does not estimate when "
          "or whether the price would reach the target value.")

# Input cells on the Inputs sheet (Excel A1 addresses). Year rows use columns C:G.
YEAR_COLS = "CDEFG"
INPUT_ROWS = {"growth": 6, "margin": 7, "nonop": 8, "tax": 9, "share_change": 10}
SINGLE_INPUTS = {"shares": "C13", "shares_date": "C14", "shares_source": "C15",
                 "price": "C18", "price_date": "C19", "price_source": "C20",
                 "target_pe": "C23", "buy": "C24", "sell": "C25"}
GATES = [
    ("Revenue growth entered for all five years", "COUNT(Growth)=5"),
    ("Operating margin entered for all five years", "COUNT(Margin)=5"),
    ("Net nonoperating income entered for all five years", "COUNT(NonOp)=5"),
    ("Tax rate entered for all five years, each from 0% to below 100%",
     "AND(COUNT(TaxRate)=5,MIN(TaxRate)>=0,MAX(TaxRate)<1)"),
    ("Diluted share count above zero with an as-of date and source",
     "AND(IF(ISNUMBER(Shares),Shares>0,FALSE),ISNUMBER(SharesDate),LEN(SharesSource)>0)"),
    ("Share-count change entered for all five years", "COUNT(ShareChg)=5"),
    ("FY+1E diluted EPS is positive", "IF(ISNUMBER(FwdEPS),FwdEPS>0,FALSE)"),
    ("Share price above zero with an as-of date and source",
     "AND(IF(ISNUMBER(Price),Price>0,FALSE),ISNUMBER(PriceDate),LEN(PriceSource)>0)"),
    ("Price date is on or after the latest fiscal year end and before the approximate FY+1 end",
     "IF(ISNUMBER(PriceDate),AND(PriceDate>=FiscalEnd,PriceDate<FY1End),FALSE)"),
    ("Target forward P/E entered and above zero", "IF(ISNUMBER(TargetPE),TargetPE>0,FALSE)"),
    ("Buy hurdle is above sell hurdle",
     "IF(AND(ISNUMBER(BuyHurdle),ISNUMBER(SellHurdle)),BuyHurdle>SellHurdle,FALSE)"),
]


# ---------------------------------------------------------------- validation helpers

def real(value):
    """Return a finite int/float (never bool), else None."""
    if isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value):
        return value
    return None


def clean(value, limit=TEXT_LIMIT):
    """Text for a cell: strip XML-invalid characters and cap length. Always written as a string."""
    if not isinstance(value, str):
        raise ValueError("Expected text.")
    value = BAD_CHARS.sub("", value)
    return value if len(value) <= limit else value[:limit - 1] + "…"


def web(url, hosts=()):
    """Accept only plain https URLs (optionally on given hosts) for hyperlinks."""
    if not isinstance(url, str) or len(url) > 1000 or re.search(r"[\s\"'<>\\`]", url):
        return ""
    parts = urlsplit(url)
    host = parts.hostname or ""
    if parts.scheme != "https" or not host:
        return ""
    if hosts and not any(host == h or host.endswith("." + h) for h in hosts):
        return ""
    return url


def day(value):
    if isinstance(value, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", value):
        try:
            return date.fromisoformat(value)
        except ValueError:
            return None
    return None


def later(when, years):
    try:
        return when.replace(year=when.year + years)
    except ValueError:  # 29 February
        return when.replace(year=when.year + years, day=28)


def check(data):
    """Validate the snapshot shape before any workbook is built."""
    if not isinstance(data, dict):
        raise ValueError("The snapshot must be a JSON object.")
    for key in ("issuer", "basis", "filing"):
        if not isinstance(data.get(key), str) or not data[key].strip():
            raise ValueError(f"The snapshot needs a text '{key}'.")
    years = data.get("years")
    if not isinstance(years, list) or len(years) != 2 or not all(isinstance(y, dict) for y in years):
        raise ValueError("The snapshot needs exactly two annual periods.")
    for year in years:
        if day(year.get("end")) is None:
            raise ValueError("Each period needs an ISO end date (YYYY-MM-DD).")
        for key in ("revenue", "operating_income", "operating_cash", "capex"):
            if real(year.get(key)) is None:
                raise ValueError(f"'{key}' must be a finite number.")
    packet(data)  # Same period, sign and finiteness rules as the research brief.


def is_apple_demo(data):
    """The bundled Apple case, unchanged, and the sources file describing that exact filing."""
    if data != json.loads(APPLE_PATH.read_text()):
        return False
    sources = json.loads(SOURCES_PATH.read_text())
    return sources.get("period_end") == data["years"][-1]["end"] and sources.get("filing") == data["filing"]


# ---------------------------------------------------------------- assumptions

def assumptions(data):
    """Seed editable inputs. Only the exact Apple demo or the snapshot's own market_inputs fill
    per-share, tax, nonoperating and quote fields; everything else stays blank (and gated)."""
    old, new = data["years"]
    end = new["end"]
    growth = new["revenue"] / old["revenue"] - 1
    margin = new["operating_income"] / new["revenue"]
    a = {"growth": [growth] * YEARS, "margin": [margin] * YEARS,
         "nonop": [None] * YEARS, "tax": [None] * YEARS, "share_change": [0.0] * YEARS,
         "shares": None, "shares_date": None, "shares_source": "",
         "price": None, "price_date": None, "price_source": "",
         "target_pe": None, "buy": 0.15, "sell": -0.10,
         "hist": {"nonop": None, "tax_rate": None},
         "tieout": None, "origin": "snapshot only", "sources": [], "notes": []}
    a["notes"].append(f"Revenue growth and operating margin are mechanical placeholders that hold the FY{end[:4]} "
                      "reported values flat. They are not forecasts. Replace them with your view.")
    a["notes"].append("Share-count change defaults to 0% a year (constant diluted shares). Edit for buybacks or issuance.")
    a["notes"].append("Target forward P/E is left blank. Enter your own multiple to complete the valuation.")
    a["notes"].append("Buy and sell hurdles (+15% / -10%) are editable policy defaults, not market data.")

    if is_apple_demo(data):
        s = json.loads(SOURCES_PATH.read_text())
        filing = s["filing"]
        rate = s["fy2025_income_tax_usd_millions"] / s["fy2025_pretax_income_usd_millions"]
        nonop = s["fy2025_net_nonoperating_income_usd_millions"]
        a.update(origin="bundled Apple FY2025 demo",
                 nonop=[nonop] * YEARS, tax=[rate] * YEARS,
                 shares=s["fy2025_diluted_weighted_average_shares_millions"],
                 shares_date=day(s["period_end"]),
                 shares_source=("Apple FY2025 Form 10-K, " + s["filing_location"] +
                                " Weighted-average diluted shares, fiscal year ended " + s["period_end"] + ". " + filing),
                 price=s["unadjusted_close_usd"], price_date=day(s["quote_date"]),
                 price_source=(f"Unadjusted close on {s['quote_date']} (historical demo quote, not current). "
                               f"{s['quote_source']} ; confirmed at {s['quote_confirmation_source']}"))
        a["hist"] = {"nonop": nonop, "tax_rate": rate}
        a["tieout"] = {"pretax": s["fy2025_pretax_income_usd_millions"], "tax": s["fy2025_income_tax_usd_millions"],
                       "eps": s["fy2025_reported_diluted_eps"]}
        loc = "Apple FY2025 Form 10-K, " + s["filing_location"]
        a["sources"] += [
            ("Net nonoperating income FY2025", f"{nonop:,} USD m", s["period_end"], loc, filing),
            ("Pretax income FY2025 (reported)", f"{s['fy2025_pretax_income_usd_millions']:,} USD m", s["period_end"], loc, filing),
            ("Income tax FY2025 (reported)", f"{s['fy2025_income_tax_usd_millions']:,} USD m", s["period_end"], loc, filing),
            ("Diluted EPS FY2025 (reported)", f"{s['fy2025_reported_diluted_eps']} USD", s["period_end"], loc, filing),
            ("Weighted-average diluted shares FY2025", f"{a['shares']:,} million", s["period_end"], loc, filing),
            ("AAPL unadjusted close", f"{a['price']} USD", s["quote_date"], "Historical quote, chartexchange", s["quote_source"]),
            ("AAPL unadjusted close (confirmation)", f"{a['price']} USD", s["quote_date"], "Historical quote, Yahoo Finance",
             s["quote_confirmation_source"]),
        ]
        a["notes"].append(f"Tax rate and net nonoperating income are held at FY2025 reported levels "
                          f"({rate:.2%}, {nonop:,} USD m) for all five years. Edit them on Inputs.")
        return a

    market = data.get("market_inputs")
    if isinstance(market, dict):
        ticker = market.get("ticker") if isinstance(market.get("ticker"), str) else ""
        ticker = ticker if re.fullmatch(r"[A-Za-z0-9.^=-]{1,20}", ticker) else "ticker"
        quote, quote_day = real(market.get("quote_usd")), day(market.get("quote_date"))
        quote_url = web(market.get("quote_url"), ("finance.yahoo.com",))
        if quote is not None and quote > 0 and quote_day and quote_url:
            a.update(price=quote, price_date=quote_day, origin="snapshot market_inputs (Yahoo Finance)",
                     price_source=(f"Yahoo Finance via yfinance: regularMarketPrice for {ticker}. The date is the UTC "
                                   f"date of regularMarketTime. May be delayed or intraday, not an official close. {quote_url}"))
            a["sources"].append((f"{ticker} market price", f"{quote} USD", quote_day.isoformat(),
                                 "Yahoo Finance regularMarketPrice", quote_url))
        elif any(market.get(k) is not None for k in ("quote_usd", "quote_date")):
            a["notes"].append("Quote left blank: market_inputs needs a positive USD price, an ISO date and a Yahoo quote URL.")
        annual = ("diluted_shares_millions", "effective_tax_rate", "net_nonoperating_usd_millions")
        if market.get("annual_end") != end:
            if any(market.get(k) is not None for k in annual):
                a["notes"].append("Per-share, tax and nonoperating inputs left blank: market_inputs.annual_end does "
                                  "not match the snapshot's latest fiscal year end.")
        else:
            label = f"Yahoo Finance annual income statement, fiscal year ended {end}"
            yahoo = f"https://finance.yahoo.com/quote/{ticker}/financials/"
            shares = real(market.get("diluted_shares_millions"))
            if shares is not None and shares > 0:
                a.update(shares=shares, shares_date=day(end),
                         shares_source=f"{label}. {clean(str(market.get('diluted_share_basis') or 'Reported diluted average shares'), 220)}. {yahoo}")
                a["sources"].append(("Diluted average shares", f"{shares:,.3f} million", end, a["shares_source"], yahoo))
            elif market.get("diluted_shares_millions") is not None:
                a["notes"].append("Share count left blank: market_inputs value was not a positive number.")
            rate = real(market.get("effective_tax_rate"))
            if rate is not None and 0 <= rate < 1:
                a["tax"] = [rate] * YEARS
                a["hist"]["tax_rate"] = rate
                a["sources"].append(("Effective tax rate (derived)", f"{rate:.2%}", end,
                                     label + ": Tax Provision ÷ Pretax Income", yahoo))
                a["notes"].append(f"Tax rate held at the FY{end[:4]} derived rate ({rate:.2%}) for all five years.")
            elif market.get("effective_tax_rate") is not None:
                a["notes"].append("Tax rate left blank: market_inputs value was outside 0% to below 100%.")
            nonop = real(market.get("net_nonoperating_usd_millions"))
            if nonop is not None:
                a["nonop"] = [nonop] * YEARS
                a["hist"]["nonop"] = nonop
                a["sources"].append(("Net nonoperating income (derived)", f"{nonop:,.1f} USD m", end,
                                     label + ": Pretax Income − Operating Income", yahoo))
                a["notes"].append(f"Net nonoperating income held at the FY{end[:4]} derived level for all five years.")
    if a["price"] is None:
        a["notes"].append("Share price is blank. Enter a dated quote and its source; the model does not supply prices.")
    if a["shares"] is None:
        a["notes"].append("Diluted share count is blank. Enter it with its as-of date and source.")
    return a


# ---------------------------------------------------------------- reference model

def isnum(value):
    return real(value) is not None


def compute(data, a):
    """Python mirror of every workbook formula. Returns per-column series and valuation outputs."""
    old, new = data["years"]
    end = day(new["end"])
    rev = [new["revenue"]]
    growth = [new["revenue"] / old["revenue"] - 1]
    margin = [new["operating_income"] / new["revenue"]]
    oi = [new["operating_income"]]
    nonop = [a["hist"]["nonop"]]
    tax_rate = [a["hist"]["tax_rate"]]
    shares = [a["shares"] if isnum(a["shares"]) else None]
    pretax, tax, ni, eps, eps_growth = [], [], [], [], [None]

    def tail(i):
        pretax.append(oi[i] + nonop[i] if isnum(oi[i]) and isnum(nonop[i]) else None)
        tax.append(pretax[i] * tax_rate[i] if isnum(pretax[i]) and isnum(tax_rate[i]) else None)
        ni.append(pretax[i] - tax[i] if isnum(pretax[i]) and isnum(tax[i]) else None)
        eps.append(ni[i] / shares[i] if isnum(ni[i]) and isnum(shares[i]) and shares[i] > 0 else None)

    tail(0)
    for i in range(1, YEARS + 1):
        g, m = a["growth"][i - 1], a["margin"][i - 1]
        rev.append(rev[i - 1] * (1 + g) if isnum(rev[i - 1]) and isnum(g) else None)
        growth.append(rev[i] / rev[i - 1] - 1 if isnum(rev[i]) and isnum(rev[i - 1]) and rev[i - 1] > 0 else None)
        margin.append(m if isnum(m) else None)
        oi.append(rev[i] * margin[i] if isnum(rev[i]) and isnum(margin[i]) else None)
        nonop.append(a["nonop"][i - 1] if isnum(a["nonop"][i - 1]) else None)
        tax_rate.append(a["tax"][i - 1] if isnum(a["tax"][i - 1]) else None)
        chg = a["share_change"][i - 1]
        shares.append(shares[i - 1] * (1 + chg) if isnum(shares[i - 1]) and isnum(chg) else None)
        tail(i)
        eps_growth.append(eps[i] / eps[i - 1] - 1 if isnum(eps[i]) and isnum(eps[i - 1]) and eps[i - 1] > 0 else None)

    price, target = a["price"], a["target_pe"]
    price = price if isnum(price) else None
    target = target if isnum(target) else None
    eps1 = eps[1]
    fwd_pe = price / eps1 if isnum(price) and isnum(eps1) and price > 0 and eps1 > 0 else None
    value = target * eps1 if isnum(target) and isnum(eps1) and target > 0 and eps1 > 0 else None
    change = value / price - 1 if isnum(value) and isnum(price) and price > 0 else None
    fy1_end = later(end, 1)

    def count(xs):
        return sum(isnum(x) for x in xs)

    taxes = [x for x in a["tax"] if isnum(x)]
    gates = [
        count(a["growth"]) == YEARS,
        count(a["margin"]) == YEARS,
        count(a["nonop"]) == YEARS,
        count(a["tax"]) == YEARS and min(taxes or [0]) >= 0 and max(taxes or [0]) < 1,
        (isnum(a["shares"]) and a["shares"] > 0) and a["shares_date"] is not None and len(a["shares_source"]) > 0,
        count(a["share_change"]) == YEARS,
        isnum(eps1) and eps1 > 0,
        (isnum(a["price"]) and a["price"] > 0) and a["price_date"] is not None and len(a["price_source"]) > 0,
        a["price_date"] is not None and end <= a["price_date"] < fy1_end,
        isnum(target) and target > 0,
        isnum(a["buy"]) and isnum(a["sell"]) and a["buy"] > a["sell"],
    ]
    gates = [bool(g) for g in gates]
    if not all(gates):
        rec = "INCOMPLETE"
    elif change >= a["buy"]:
        rec = "BUY"
    elif change <= a["sell"]:
        rec = "SELL"
    else:
        rec = "HOLD"
    return {"rev": rev, "growth": growth, "margin": margin, "oi": oi, "nonop": nonop, "pretax": pretax,
            "tax_rate": tax_rate, "tax": tax, "ni": ni, "shares": shares, "eps": eps, "eps_growth": eps_growth,
            "eps1": eps1, "price": price, "price_date": a["price_date"], "price_source": a["price_source"],
            "fwd_pe": fwd_pe, "target": target, "value": value, "change": change, "fy1_end": fy1_end,
            "gates": gates, "passed": sum(gates), "recommendation": rec}


# ---------------------------------------------------------------- workbook

def guard(refs, expr, cond=None):
    test = f"ISNUMBER({refs[0]})" if len(refs) == 1 else "AND(" + ",".join(f"ISNUMBER({r})" for r in refs) + ")"
    inner = f'IF({cond},{expr},"")' if cond else expr
    return f'=IF({test},{inner},"")'


def cached(value):
    if value is None:
        return ""
    if isinstance(value, date):
        return (value - date(1899, 12, 30)).days
    return value


def build(data, memo=None, a=None, exported=None):
    """Return (xlsx bytes, expected) where expected maps 'Sheet!A1' to the reference value of each formula."""
    import xlsxwriter
    from xlsxwriter.utility import xl_rowcol_to_cell

    check(data)
    a = a or assumptions(data)
    r = compute(data, a)
    old, new = data["years"]
    end = day(new["end"])
    fy = end.year
    labels = [f"FY{fy}A"] + [f"FY{fy + i}E" for i in range(1, YEARS + 1)]
    issuer = clean(data["issuer"], 200)
    exported = exported or datetime.now(timezone.utc)
    expected = {}

    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {"in_memory": True, "strings_to_formulas": False,
                                   "strings_to_urls": False, "strings_to_numbers": False})
    wb.set_properties({"title": f"{issuer} investment model", "subject": "Equity research projection",
                       "author": "Wall Street Analyst", "created": exported.replace(tzinfo=None),
                       "comments": ONE_WAY})
    wb.set_calc_mode("auto")

    base = {"font_name": "Calibri", "font_size": 11, "valign": "vcenter"}

    props = {}
    quoted = {}

    def fmt(**kw):
        f = wb.add_format({**base, **kw})
        props[id(f)] = {**base, **kw}
        return f

    def literal(style):
        """Same style with Excel's quote prefix, so text that starts like a formula stays text even
        when a user opens the cell for editing and presses Enter."""
        key = id(style)
        if key not in quoted:
            quoted[key] = wb.add_format({**props.get(key, base), "quote_prefix": True})
        return quoted[key]

    title = fmt(bold=True, font_size=18, font_color="#12473E")
    subtitle = fmt(italic=True, font_color="#526B61", text_wrap=True, valign="top")
    head = fmt(bold=True, font_color="#FFFFFF", bg_color="#12473E", border=1, border_color="#12473E")
    head_r = fmt(bold=True, font_color="#FFFFFF", bg_color="#12473E", align="right", border=1, border_color="#12473E")
    section = fmt(bold=True, font_color="#12473E", bottom=2, bottom_color="#12473E")
    label = fmt(text_wrap=True)
    note = fmt(font_color="#526B61", font_size=10, text_wrap=True, valign="top")
    wrap = fmt(text_wrap=True, valign="top")
    link = fmt(font_color="#1F5FAD", underline=1)
    inp = {"font_color": "#1F4E9E", "bg_color": "#FFF2CC", "border": 1, "border_color": "#C9B458", "locked": False}
    i_pct = fmt(num_format="0.0%", **inp)
    i_num = fmt(num_format="#,##0.0;(#,##0.0)", **inp)
    i_shr = fmt(num_format="#,##0.000", **inp)
    i_usd = fmt(num_format="$#,##0.00", **inp)
    i_date = fmt(num_format="yyyy-mm-dd", **inp)
    i_x = fmt(num_format='0.0"x"', **inp)
    i_text = fmt(text_wrap=True, valign="top", **inp)
    c_num = fmt(num_format="#,##0;(#,##0)")
    c_num1 = fmt(num_format="#,##0.0;(#,##0.0)")
    c_pct = fmt(num_format="0.0%")
    c_pct2 = fmt(num_format="0.00%")
    c_usd = fmt(num_format="$#,##0.00")
    c_x = fmt(num_format='0.0"x"')
    c_date = fmt(num_format="yyyy-mm-dd")
    c_mon = fmt(num_format="mmm yyyy", align="right", font_color="#526B61")
    c_bool = fmt(align="center")
    bold_num = fmt(num_format="#,##0;(#,##0)", bold=True)
    bold_usd = fmt(num_format="$#,##0.00", bold=True)
    rec_fmt = fmt(bold=True, font_size=20, font_color="#FFFFFF", bg_color="#12473E", align="center")
    pass_fmt = wb.add_format({"font_color": "#1E6B3A", "bg_color": "#E2EFDA"})
    fail_fmt = wb.add_format({"font_color": "#9C2B1E", "bg_color": "#FBE3D6"})
    box = fmt(text_wrap=True, valign="top", border=1, border_color="#A2B9AA", locked=False,
              font_color="#1F4E9E", bg_color="#FFFBEA")

    sheets = {name: wb.add_worksheet(name) for name in SHEETS}
    for ws in sheets.values():
        ws.hide_gridlines(2)
        ws.set_zoom(110)

    def fx(sheet, cell, formula, value, style=None):
        sheets[sheet].write_formula(cell, formula, style, cached(value))
        expected[f"{sheet}!{cell}"] = value

    def text(ws, cell, value, style=None):
        value = clean(value, 32000)
        if value[:1] in ("=", "+", "-", "@", "\t", "\r"):
            style = literal(style)
        ws.write_string(cell, value, style)

    def url(ws, cell, target, shown, style=link):
        safe = web(target)
        if safe:
            ws.write_url(cell, safe, style, clean(shown, 255))
        else:
            ws.write_string(cell, clean(shown or target, 2000))

    # ------------------------------------------------ Historical
    hs = sheets["Historical"]
    hs.set_column("A:A", 44)
    hs.set_column("B:B", 7)
    hs.set_column("C:E", 15)
    hs.set_column("F:F", 70)
    text(hs, "A1", f"{issuer} | Historical sources", title)
    text(hs, "A2", clean(data["basis"]), subtitle)
    url(hs, "A3", data["filing"], "Source filing ↗" if web(data["filing"]) else clean(data["filing"]))
    for c, h in zip("ABCDEF", ["USD millions", "ID", f"FY ended {old['end']}", f"FY ended {new['end']}", "Change", "Source"]):
        hs.write_string(f"{c}5", h, head_r if c in "CDE" else head)
    src = f"Snapshot: {clean(data['basis'], 300)}"
    keys = ["revenue", "operating_income", "operating_cash", "capex"]
    names = ["Revenue", "Operating income", "Operating cash flow", "Capital expenditure (cash outflow)"]
    for i, (k, n) in enumerate(zip(keys, names)):
        row = 6 + i
        text(hs, f"A{row}", n)
        text(hs, f"B{row}", f"E{i + 1}")
        hs.write_number(f"C{row}", old[k], c_num1)
        hs.write_number(f"D{row}", new[k], c_num1)
        fx("Historical", f"E{row}", f'=IF(C{row}>0,D{row}/C{row}-1,"n/m")',
           new[k] / old[k] - 1 if old[k] > 0 else "n/m", c_pct)
        text(hs, f"F{row}", src, note)
    fcf = [y["operating_cash"] - y["capex"] for y in (old, new)]
    text(hs, "A10", "Free cash flow (operating cash flow − capex)")
    text(hs, "B10", "E5")
    fx("Historical", "C10", "=C8-C9", fcf[0], c_num1)
    fx("Historical", "D10", "=D8-D9", fcf[1], c_num1)
    fx("Historical", "E10", '=IF(C10>0,D10/C10-1,"n/m")', fcf[1] / fcf[0] - 1 if fcf[0] > 0 else "n/m", c_pct)
    text(hs, "F10", "Calculated", note)
    for row, n, eid, num, vals in [(11, "Operating margin", "E6", 7, [y["operating_income"] / y["revenue"] for y in (old, new)]),
                                    (12, "FCF margin", "E7", 10, [f / y["revenue"] for f, y in zip(fcf, (old, new))])]:
        text(hs, f"A{row}", n)
        text(hs, f"B{row}", eid)
        fx("Historical", f"C{row}", f"=C{num}/C6", vals[0], c_pct2)
        fx("Historical", f"D{row}", f"=D{num}/D6", vals[1], c_pct2)
        fx("Historical", f"E{row}", f"=(D{row}-C{row})*10000", (vals[1] - vals[0]) * 10000, fmt(num_format='+0" bp";-0" bp"'))
        text(hs, f"F{row}", "Calculated; change in basis points", note)

    text(hs, "A14", f"Below-the-line and per-share detail, FY ended {new['end']}", section)
    for c in "BCDEF":
        hs.write_blank(f"{c}14", None, section)
    hs.write_datetime("D15", datetime.combine(end, datetime.min.time()), c_date)
    text(hs, "A15", "Latest fiscal year end")
    text(hs, "F15", "Snapshot period end", note)
    text(hs, "A16", "Net nonoperating income")
    text(hs, "A17", "Effective tax rate")
    text(hs, "A18", "Diluted shares, millions (see Inputs for the dated source)")
    if isnum(a["hist"]["nonop"]):
        hs.write_number("D16", a["hist"]["nonop"], c_num1)
    else:
        text(hs, "D16", "not provided", note)
    if a["tieout"]:
        fx("Historical", "D17", "=D21/D20", a["hist"]["tax_rate"], c_pct2)
        text(hs, "F17", "Calculated: reported income tax ÷ reported pretax income", note)
    elif isnum(a["hist"]["tax_rate"]):
        hs.write_number("D17", a["hist"]["tax_rate"], c_pct2)
    else:
        text(hs, "D17", "not provided", note)
    fx("Historical", "D18", '=IF(ISNUMBER(Shares),Shares,"")', a["shares"] if isnum(a["shares"]) else None, c_num1)
    by_item = {s[0]: s for s in a["sources"]}
    def source_note(cell, *items):
        found = [by_item[i] for i in items if i in by_item]
        if found:
            text(hs, cell, "; ".join(f"{f[3]} ({f[2]})" for f in found), note)
    source_note("F16", "Net nonoperating income FY2025", "Net nonoperating income (derived)")
    if not a["tieout"]:
        source_note("F17", "Effective tax rate (derived)")
    source_note("F18", "Weighted-average diluted shares FY2025", "Diluted average shares")
    if a["tieout"]:
        t = a["tieout"]
        text(hs, "A19", "Filing tie-out", section)
        for c in "BCDEF":
            hs.write_blank(f"{c}19", None, section)
        rows = [(20, "Pretax income (reported)", t["pretax"], c_num1),
                (21, "Income tax (reported)", t["tax"], c_num1),
                (22, "Diluted EPS (reported)", t["eps"], c_usd)]
        for row, n, v, f in rows:
            text(hs, f"A{row}", n)
            hs.write_number(f"D{row}", v, f)
            source_note(f"F{row}", "Pretax income FY2025 (reported)" if row == 20 else
                        "Income tax FY2025 (reported)" if row == 21 else "Diluted EPS FY2025 (reported)")
        pre_calc = new["operating_income"] + a["hist"]["nonop"]
        text(hs, "A23", "Check: operating income + nonoperating − reported pretax")
        fx("Historical", "D23", "=D7+D16-D20", pre_calc - t["pretax"], c_num1)
        text(hs, "F23", "Should be 0", note)
        shares = a["shares"] if isnum(a["shares"]) else None
        eps_gap = (t["pretax"] - t["tax"]) / shares - t["eps"] if shares and shares > 0 else None
        text(hs, "A24", "Check: (pretax − tax) ÷ diluted shares − reported EPS")
        fx("Historical", "D24", guard(["D18"], "(D20-D21)/D18-D22", "D18>0"), eps_gap, fmt(num_format="0.0000"))
        text(hs, "F24", "Reported EPS is rounded to cents; within ±0.005 ties", note)
    hs.freeze_panes(5, 1)

    # ------------------------------------------------ Inputs
    ins = sheets["Inputs"]
    ins.set_column("A:A", 46)
    ins.set_column("B:G", 14)
    ins.set_column("H:H", 62)
    text(ins, "A1", f"{issuer} | Inputs", title)
    ins.merge_range("A2:H2", "", subtitle)
    text(ins, "A2", "Blue cells on yellow are editable inputs. Every other cell is calculated or sourced. "
                    "Blank inputs keep the valuation gated.", subtitle)
    ins.set_row(1, 30)
    for c, h in zip("ABCDEFGH", ["Assumption", labels[0] + " (ref.)"] + labels[1:] + ["Basis"]):
        ins.write_string(f"{c}4", h, head if c in "AH" else head_r)
    text(ins, "A5", "Fiscal year ends (approximate)", note)
    for i, c in enumerate("BCDEFG"):
        ins.write_datetime(f"{c}5", datetime.combine(later(end, i), datetime.min.time()), c_mon)
    rows = [("growth", "Revenue growth, year over year", i_pct, "Projections!B7", r["growth"][0], c_pct,
             f"Placeholder: FY{fy}A growth held flat. Not a forecast."),
            ("margin", "Operating margin", i_pct, "Projections!B8", r["margin"][0], c_pct,
             f"Placeholder: FY{fy}A margin held flat. Not a forecast."),
            ("nonop", "Net nonoperating income, USD millions", i_num, "Projections!B10", r["nonop"][0], c_num1,
             "Held at the latest reported or derived level when sourced; blank otherwise."),
            ("tax", "Effective tax rate", i_pct, "Projections!B12", r["tax_rate"][0], c_pct,
             "Held at the latest reported or derived rate when sourced; blank otherwise."),
            ("share_change", "Change in diluted shares, year over year", i_pct, None, None, None,
             "Default 0% (constant share count). Negative for buybacks.")]
    for key, n, style, ref, val, rstyle, basis in rows:
        row = INPUT_ROWS[key]
        text(ins, f"A{row}", n, label)
        if ref:
            fx("Inputs", f"B{row}", f'=IF(ISNUMBER({ref}),{ref},"")', val, rstyle)
        for i, c in enumerate(YEAR_COLS):
            v = a[key][i]
            if isnum(v):
                ins.write_number(f"{c}{row}", v, style)
            else:
                ins.write_blank(f"{c}{row}", None, style)
        text(ins, f"H{row}", basis, note)

    def single(key, n, style, basis, kind="number"):
        cell = SINGLE_INPUTS[key]
        row = cell[1:]
        text(ins, f"A{row}", n, label)
        v = a[key]
        if kind == "text":
            ins.merge_range(f"C{row}:G{row}", "", style)
            if v:
                ins.write_string(cell, clean(v, 500), style)
            ins.set_row(int(row) - 1, 48)
        elif kind == "date":
            if v:
                ins.write_datetime(cell, datetime.combine(v, datetime.min.time()), style)
            else:
                ins.write_blank(cell, None, style)
        elif isnum(v):
            ins.write_number(cell, v, style)
        else:
            ins.write_blank(cell, None, style)
        text(ins, f"H{row}", basis, note)

    text(ins, "A12", "Per-share base", section)
    single("shares", "Diluted shares, millions", i_shr, "Base for FY+1 onward; must carry a date and source.")
    single("shares_date", "Share count as-of or period-end date", i_date, "Date the share count refers to.", "date")
    single("shares_source", "Share count source", i_text, "Filing location or URL.", "text")
    text(ins, "A17", "Market quote", section)
    single("price", "Share price, USD", i_usd, "Enter a real dated quote. The model never supplies prices.")
    single("price_date", "Price as-of date", i_date, "Must be on or after the latest fiscal year end and before the approximate FY+1 end.", "date")
    single("price_source", "Price source", i_text, "Quote provider and URL.", "text")
    text(ins, "A22", "Valuation policy", section)
    single("target_pe", "Target forward P/E on FY+1E diluted EPS", i_x, "Analyst judgment. Blank until you enter one.")
    single("buy", "BUY if implied change is at least", i_pct, "Policy hurdle (editable).")
    single("sell", "SELL if implied change is at most", i_pct, "Policy hurdle (editable). Must be below the buy hurdle.")
    for c in "BCDEFGH":
        for row in (12, 17, 22):
            ins.write_blank(f"{c}{row}", None, section)
    text(ins, "A27", "Input notes", section)
    for i, n in enumerate(a["notes"]):
        ins.merge_range(f"A{28 + i}:H{28 + i}", "", note)
        text(ins, f"A{28 + i}", "• " + n, note)
        ins.set_row(27 + i, 30)
    # Validation keeps typed inputs in sensible ranges.
    def valid(rng, kind, lo, hi, msg):
        ins.data_validation(rng, {"validate": kind, "criteria": "between", "minimum": lo, "maximum": hi,
                                  "error_title": "Out of range", "error_message": msg, "ignore_blank": True})
    valid("C6:G6", "decimal", -0.9, 3, "Enter growth between -90% and 300%.")
    valid("C7:G7", "decimal", -1, 1, "Enter an operating margin between -100% and 100%.")
    valid("C8:G8", "decimal", -1e9, 1e9, "Enter USD millions.")
    valid("C9:G9", "decimal", 0, 0.99, "Enter a tax rate from 0% to 99%.")
    valid("C10:G10", "decimal", -0.5, 0.5, "Enter a share-count change between -50% and 50%.")
    valid("C13", "decimal", 0.001, 1e9, "Enter diluted shares in millions.")
    for cell in ("C14", "C19"):
        valid(cell, "date", date(1990, 1, 1), date(2100, 12, 31), "Enter a date (YYYY-MM-DD).")
    valid("C18", "decimal", 0.0001, 1e7, "Enter a positive USD price.")
    valid("C23", "decimal", 0.1, 500, "Enter a positive P/E multiple.")
    valid("C24:C25", "decimal", -1, 10, "Enter a percentage hurdle.")
    for cell in ("C15", "C20"):
        ins.data_validation(cell, {"validate": "length", "criteria": "<=", "value": 500, "ignore_blank": True,
                                   "error_message": "Keep the source under 500 characters."})
    ins.freeze_panes(4, 1)

    names = {"Growth": "$C$6:$G$6", "Margin": "$C$7:$G$7", "NonOp": "$C$8:$G$8", "TaxRate": "$C$9:$G$9",
             "ShareChg": "$C$10:$G$10"}
    for key, cell in SINGLE_INPUTS.items():
        nm = {"shares": "Shares", "shares_date": "SharesDate", "shares_source": "SharesSource", "price": "Price",
              "price_date": "PriceDate", "price_source": "PriceSource", "target_pe": "TargetPE",
              "buy": "BuyHurdle", "sell": "SellHurdle"}[key]
        names[nm] = "$" + cell[0] + "$" + cell[1:]
    for nm, ref in names.items():
        wb.define_name(nm, f"=Inputs!{ref}")
    wb.define_name("FiscalEnd", "=Historical!$D$15")
    # Names must not look like A1 references (EPS1 would be column EPS, row 1).
    wb.define_name("FwdEPS", "=Projections!$C$16")
    wb.define_name("FY1End", "=Valuation!$B$5")
    wb.define_name("Upside", "=Valuation!$B$12")
    wb.define_name("Recommendation", "=Valuation!$B$30")

    # ------------------------------------------------ Projections
    ps = sheets["Projections"]
    ps.set_column("A:A", 40)
    ps.set_column("B:G", 14)
    ps.set_column("H:H", 52)
    text(ps, "A1", f"{issuer} | Five-year projection", title)
    ps.merge_range("A2:H2", "", subtitle)
    text(ps, "A2", "USD millions except per-share data and ratios. Column B is the latest reported year; C to G "
                   "follow from Inputs. Blank cells mean an input is missing.", subtitle)
    ps.set_row(1, 30)
    for c, h in zip("ABCDEFGH", ["USD millions"] + labels + ["How it is calculated"]):
        ps.write_string(f"{c}4", h, head if c in "AH" else head_r)
    text(ps, "A5", "Fiscal year ends (approximate)", note)
    for i, c in enumerate("BCDEFG"):
        ps.write_datetime(f"{c}5", datetime.combine(later(end, i), datetime.min.time()), c_mon)
    cols = "BCDEFG"
    spec = [
        (6, "Revenue", "rev", bold_num, "Prior year × (1 + growth input)"),
        (7, "Revenue growth", "growth", c_pct, "Year over year"),
        (8, "Operating margin", "margin", c_pct, "Input"),
        (9, "Operating income", "oi", c_num, "Revenue × operating margin"),
        (10, "Net nonoperating income", "nonop", c_num, "Input (USD millions)"),
        (11, "Pretax income", "pretax", c_num, "Operating income + net nonoperating income"),
        (12, "Effective tax rate", "tax_rate", c_pct, "Input"),
        (13, "Income tax", "tax", c_num, "Pretax income × tax rate"),
        (14, "Net income", "ni", bold_num, "Pretax income − income tax"),
        (15, "Diluted shares, millions", "shares", c_num1, "Base from Inputs; then × (1 + share change)"),
        (16, "Diluted EPS, USD", "eps", bold_usd, "Net income ÷ diluted shares"),
        (17, "Diluted EPS growth", "eps_growth", c_pct, "Year over year"),
    ]
    for row, n, key, style, how in spec:
        text(ps, f"A{row}", n, label)
        text(ps, f"H{row}", how, note)
        for i, c in enumerate(cols):
            cell, prev = f"{c}{row}", (cols[i - 1] if i else None)
            v = r[key][i]
            if i == 0:
                formula = {
                    "rev": "=Historical!D6", "growth": "=Historical!E6", "margin": "=Historical!D11",
                    "oi": "=Historical!D7",
                    "nonop": '=IF(ISNUMBER(Historical!D16),Historical!D16,"")',
                    "tax_rate": '=IF(ISNUMBER(Historical!D17),Historical!D17,"")',
                    "shares": '=IF(ISNUMBER(Shares),Shares,"")',
                }.get(key)
                if key == "eps_growth":
                    ps.write_blank(cell, None, style)
                    continue
            else:
                ic = YEAR_COLS[i - 1]
                formula = {
                    "rev": guard([f"{prev}6", f"Inputs!{ic}6"], f"{prev}6*(1+Inputs!{ic}6)"),
                    "growth": guard([f"{c}6", f"{prev}6"], f"{c}6/{prev}6-1", f"{prev}6>0"),
                    "margin": guard([f"Inputs!{ic}7"], f"Inputs!{ic}7"),
                    "oi": None,
                    "nonop": guard([f"Inputs!{ic}8"], f"Inputs!{ic}8"),
                    "tax_rate": guard([f"Inputs!{ic}9"], f"Inputs!{ic}9"),
                    "shares": guard([f"{prev}15", f"Inputs!{ic}10"], f"{prev}15*(1+Inputs!{ic}10)"),
                    "eps_growth": guard([f"{c}16", f"{prev}16"], f"{c}16/{prev}16-1", f"{prev}16>0"),
                }.get(key)
                if key == "oi":
                    formula = guard([f"{c}6", f"{c}8"], f"{c}6*{c}8")
            if formula is None:
                formula = {
                    "pretax": guard([f"{c}9", f"{c}10"], f"{c}9+{c}10"),
                    "tax": guard([f"{c}11", f"{c}12"], f"{c}11*{c}12"),
                    "ni": guard([f"{c}11", f"{c}13"], f"{c}11-{c}13"),
                    "eps": guard([f"{c}14", f"{c}15"], f"{c}14/{c}15", f"{c}15>0"),
                }[key]
            fx("Projections", cell, formula, v, style)
    ps.merge_range("A19:H19", "", note)
    text(ps, "A19", "Tax is pretax income × the rate, so a pretax loss produces a tax benefit. Projections are "
                    "analyst inputs, not company guidance.", note)
    ps.freeze_panes(5, 1)

    # ------------------------------------------------ Valuation
    vs = sheets["Valuation"]
    vs.set_column("A:A", 62)
    vs.set_column("B:B", 18)
    vs.set_column("C:C", 18)
    vs.set_column("D:D", 50)
    text(vs, "A1", f"{issuer} | Forward P/E valuation", title)
    vs.merge_range("A2:D2", "", subtitle)
    text(vs, "A2", TIMING, subtitle)
    vs.set_row(1, 62)
    fy1 = labels[1]
    vrows = [
        (4, f"{fy1} diluted EPS (fiscal year ending about {r['fy1_end']:%b %Y})", "=Projections!C16", r["eps1"], c_usd),
        (6, "Share price, USD", '=IF(ISNUMBER(Price),Price,"")', r["price"], c_usd),
        (7, "Price as-of date", '=IF(ISNUMBER(PriceDate),PriceDate,"")', r["price_date"], c_date),
        (8, "Price source", '=IF(LEN(PriceSource)=0,"",PriceSource)', r["price_source"] or None, wrap),
        (9, f"Current forward P/E (price ÷ {fy1} EPS)", guard(["B6", "B4"], "B6/B4", "AND(B6>0,B4>0)"), r["fwd_pe"], c_x),
        (10, "Target forward P/E", '=IF(ISNUMBER(TargetPE),TargetPE,"")', r["target"], c_x),
        (11, f"Implied value per share (target P/E × {fy1} EPS)", guard(["B10", "B4"], "B10*B4", "AND(B10>0,B4>0)"), r["value"], bold_usd),
        (12, "Implied change vs. dated price (point estimate, not annualized, excludes dividends)",
         guard(["B11", "B6"], "B11/B6-1", "B6>0"), r["change"], fmt(num_format="+0.0%;-0.0%", bold=True)),
        (13, "BUY hurdle", '=IF(ISNUMBER(BuyHurdle),BuyHurdle,"")', a["buy"] if isnum(a["buy"]) else None, c_pct),
        (14, "SELL hurdle", '=IF(ISNUMBER(SellHurdle),SellHurdle,"")', a["sell"] if isnum(a["sell"]) else None, c_pct),
    ]
    for row, n, formula, v, style in vrows:
        text(vs, f"A{row}", n, label)
        fx("Valuation", f"B{row}", formula, v, style)
    vs.set_row(7, 45)
    text(vs, "A5", f"{fy1} approximate fiscal year end", label)
    vs.write_datetime("B5", datetime.combine(r["fy1_end"], datetime.min.time()), c_date)
    text(vs, "D5", "Same day one year after the latest fiscal year end", note)
    text(vs, "A16", "Gate", head)
    vs.write_string("B16", "Result", head)
    vs.write_string("C16", "Status", head)
    for i, ((n, test), ok) in enumerate(zip(GATES, r["gates"])):
        row = 17 + i
        text(vs, f"A{row}", n, label)
        fx("Valuation", f"B{row}", "=" + test, ok, c_bool)
        fx("Valuation", f"C{row}", f'=IF(B{row},"Pass","Needs input")', "Pass" if ok else "Needs input", c_bool)
    last = 16 + len(GATES)
    vs.conditional_format(f"B17:C{last}", {"type": "formula", "criteria": "=$B17=TRUE", "format": pass_fmt})
    vs.conditional_format(f"B17:C{last}", {"type": "formula", "criteria": "=$B17=FALSE", "format": fail_fmt})
    text(vs, "A29", "Gates passing", label)
    fx("Valuation", "B29", f"=COUNTIF(B17:B{last},TRUE)", r["passed"], c_bool)
    text(vs, "C29", f"of {len(GATES)}")
    text(vs, "A30", "Recommendation", fmt(bold=True, font_size=14))
    fx("Valuation", "B30", f'=IF(COUNTIF(B17:B{last},FALSE)>0,"INCOMPLETE",IF(B12>=B13,"BUY",IF(B12<=B14,"SELL","HOLD")))',
       r["recommendation"], rec_fmt)
    vs.merge_range("A31:D31", "", note)
    text(vs, "A31", "Rule: BUY when implied change ≥ the buy hurdle, SELL when ≤ the sell hurdle, otherwise HOLD. "
                    "The result stays INCOMPLETE until every gate passes.", note)
    vs.set_row(30, 30)

    # ------------------------------------------------ Proposal (printable)
    pr = sheets["Proposal"]
    pr.set_column("A:A", 26)
    pr.set_column("B:G", 13)
    pr.set_column("H:H", 4)
    pr.merge_range("A1:G1", "", title)
    text(pr, "A1", f"{issuer} | Investment proposal", title)
    pr.merge_range("A2:G2", "", subtitle)
    text(pr, "A2", f"Draft for discussion. Historical figures: {clean(data['basis'], 300)} Projections and valuation "
                   "are analyst inputs from this workbook.", subtitle)
    pr.set_row(1, 45)
    text(pr, "A4", "Recommendation", fmt(bold=True, font_size=14))
    pr.merge_range("B4:C4", "", rec_fmt)
    call = proposal_rating(data)
    text(pr, "B4", call["position"], rec_fmt)
    text(pr, "E4", "Strength", label)
    pr.write_number("F4", call["strength"], c_num)
    text(pr, "G4", "/ 100")
    pr.set_row(3, 30)
    metrics = [
        ("A6", "Share price", "B6", "=Valuation!B6", r["price"], c_usd),
        ("D6", "Price as of", "F6", "=Valuation!B7", r["price_date"], c_date),
        ("A7", f"{fy1} diluted EPS", "B7", "=Valuation!B4", r["eps1"], c_usd),
        ("D7", "Current forward P/E", "F7", "=Valuation!B9", r["fwd_pe"], c_x),
        ("A8", "Target forward P/E", "B8", "=Valuation!B10", r["target"], c_x),
        ("D8", "Implied value / share", "F8", "=Valuation!B11", r["value"], bold_usd),
        ("A9", "Implied change vs. price", "B9", "=Valuation!B12", r["change"], fmt(num_format="+0.0%;-0.0%", bold=True)),
        ("D9", "Buy / sell hurdles", "F9", "=Valuation!B13", a["buy"] if isnum(a["buy"]) else None, c_pct),
    ]
    for lc, n, vc, formula, v, style in metrics:
        text(pr, lc, n, label)
        fx("Proposal", vc, formula, v, style)
    fx("Proposal", "G9", "=Valuation!B14", a["sell"] if isnum(a["sell"]) else None, c_pct)
    text(pr, "A10", "Price source", label)
    pr.merge_range("B10:G10", "", note)
    fx("Proposal", "B10", "=Valuation!B8", r["price_source"] or None, note)
    pr.set_row(9, 42)
    for c, h in zip("ABCDEFG", ["USD millions"] + labels):
        pr.write_string(f"{c}12", h, head if c == "A" else head_r)
    for row, n, key, style, src_row in [(13, "Revenue", "rev", c_num, 6), (14, "Operating margin", "margin", c_pct, 8),
                                         (15, "Net income", "ni", c_num, 14), (16, "Diluted EPS, USD", "eps", c_usd, 16)]:
        text(pr, f"A{row}", n, label)
        for i, c in enumerate("BCDEFG"):
            fx("Proposal", f"{c}{row}", f"=Projections!{c}{src_row}", r[key][i], style)
    old_fcf, new_fcf = fcf
    evidence = (f"Evidence (FY{fy}A vs. prior year): revenue {new['revenue'] / old['revenue'] - 1:+.1%}, operating margin "
                f"{(new['operating_income'] / new['revenue'] - old['operating_income'] / old['revenue']) * 1e4:+.0f} bp, "
                f"free cash flow {new_fcf - old_fcf:+,.0f} USD m (operating cash flow {new['operating_cash'] - old['operating_cash']:+,.0f}, "
                f"capex effect {old['capex'] - new['capex']:+,.0f}). See Historical.")
    pr.merge_range("A18:G18", "", wrap)
    text(pr, "A18", evidence, wrap)
    pr.set_row(17, 32)
    for row, heading in [(20, "Investment thesis"), (24, "Catalysts"), (28, "Risks")]:
        text(pr, f"A{row}", heading + " (editable)", section)
        for c in "BCDEFG":
            pr.write_blank(f"{c}{row}", None, section)
        pr.merge_range(f"A{row + 1}:G{row + 2}", "", box)
        draft = {20: call["basis"] + " as of " + str(call["as_of"]) + ". " + " ".join(call["evidence"]),
                 24: "Next earnings release: compare actual results with the projections and reassess the thesis.",
                 28: call["risk"]}[row]
        pr.write_string(f"A{row + 1}", draft, box)
        pr.set_row(row, 38)
        pr.set_row(row + 1, 38)
    pr.merge_range("A33:G33", "", note)
    text(pr, "A33", "The dated recommendation summarizes observed evidence. Its strength measures agreement, not probability. The editable forward P/E scenario is shown separately on Valuation.", note)
    pr.set_row(32, 58)
    pr.merge_range("A34:G34", "", note)
    text(pr, "A34", ONE_WAY + f" Exported {exported:%Y-%m-%d %H:%M} UTC.", note)
    pr.set_row(33, 32)
    pr.print_area("A1:G34")
    pr.set_portrait()
    pr.set_paper(1)
    pr.fit_to_pages(1, 1)
    pr.set_margins(left=0.5, right=0.5, top=0.6, bottom=0.6)
    pr.set_footer(f"&L&8{clean(issuer, 60).replace('&', '&&')} investment proposal&R&8Page &P of &N")
    pr.center_horizontally()

    # ------------------------------------------------ Memo
    ms = sheets["Memo"]
    ms.set_column("A:A", 120)
    text(ms, "A1", f"{issuer} | Research memo", title)
    if memo and memo.get("text"):
        text(ms, "A2", clean(memo.get("title") or "Research memo", 300), fmt(bold=True))
        text(ms, "A3", "AI-generated by Claude Code from the evidence packet only. Not verified. Check every claim "
                       "against Historical before relying on it.", note)
        row = 4
        if memo.get("note"):
            text(ms, f"A{row + 1}", clean(memo["note"], 1000), fmt(text_wrap=True, bg_color="#FBE3D6", font_color="#9C2B1E"))
            ms.set_row(row, 45)
            row += 2
        lines = [line for line in clean(memo["text"], MEMO_LIMIT).splitlines() if line.strip()]
        for line in lines[:400]:
            row += 1
            if line.startswith("### "):
                text(ms, f"A{row}", line[4:], section)
            elif line.startswith("## "):
                row -= 1
            else:
                text(ms, f"A{row}", line.replace("**", ""), wrap)
                ms.set_row(row - 1, 15 * max(1, math.ceil(len(line) / 115)))
    else:
        text(ms, "A2", "No memo was active when this workbook was exported.", note)

    # ------------------------------------------------ About
    ab = sheets["About"]
    ab.set_column("A:A", 34)
    ab.set_column("B:B", 24)
    ab.set_column("C:C", 14)
    ab.set_column("D:D", 44)
    ab.set_column("E:E", 60)
    text(ab, "A1", f"{issuer} | Investment model", title)
    ab.merge_range("A2:E2", "", subtitle)
    text(ab, "A2", ONE_WAY, subtitle)
    ab.set_row(1, 32)
    facts = [("Snapshot basis", clean(data["basis"])),
             ("Latest fiscal year", f"{labels[0]}, ended {new['end']}"),
             ("Per-share and quote inputs from", a["origin"]),
             ("Exported (UTC)", f"{exported:%Y-%m-%d %H:%M}"),
             ("Memo", clean(memo.get("title"), 300) if memo and memo.get("text") else "None")]
    for i, (k, v) in enumerate(facts):
        text(ab, f"A{4 + i}", k, fmt(bold=True))
        ab.merge_range(f"B{4 + i}:E{4 + i}", "", wrap)
        text(ab, f"B{4 + i}", v, wrap)
    text(ab, "A9", "Source filing", fmt(bold=True))
    url(ab, "B9", data["filing"], "Open source filing ↗")
    text(ab, "A11", "How to use", section)
    for c in "BCDE":
        ab.write_blank(f"{c}11", None, section)
    guide = [
        "Inputs: edit the blue-on-yellow cells. Growth and margin start as placeholders that hold the latest year flat.",
        "Projections: five fiscal years of revenue, operating income, pretax income, tax, net income and diluted EPS.",
        "Valuation: forward P/E on FY+1E diluted EPS against a dated price, with gates that keep the result "
        "INCOMPLETE while any required input is missing or inconsistent.",
        "Proposal: one printable page. Write the thesis, catalysts and risks in the boxes.",
        "Historical: the snapshot figures (E1 to E7) and any sourced per-share detail, with tie-out checks.",
        "Sheets are protected without a password so formulas are not overwritten by accident. Use Review > Unprotect Sheet to change a formula.",
        TIMING,
    ]
    for i, g in enumerate(guide):
        ab.merge_range(f"A{12 + i}:E{12 + i}", "", wrap)
        text(ab, f"A{12 + i}", "• " + g, wrap)
        ab.set_row(11 + i, 32 if len(g) > 110 else 18)
    ab.set_row(17, 48)
    top = 12 + len(guide) + 1
    text(ab, f"A{top}", "Sources for per-share, tax and quote inputs", section)
    for c in "BCDE":
        ab.write_blank(f"{c}{top}", None, section)
    for c, h in zip("ABCDE", ["Item", "Value", "Date", "Source", "Link"]):
        ab.write_string(f"{c}{top + 1}", h, head)
    if a["sources"]:
        for i, (item, value, when, where, href) in enumerate(a["sources"]):
            row = top + 2 + i
            text(ab, f"A{row}", item, label)
            text(ab, f"B{row}", value)
            text(ab, f"C{row}", when)
            text(ab, f"D{row}", where, note)
            url(ab, f"E{row}", href, href)
            ab.set_row(row - 1, 30)
    else:
        ab.merge_range(f"A{top + 2}:E{top + 2}", "", note)
        text(ab, f"A{top + 2}", "None. This snapshot carries no sourced per-share, tax or quote data, so those inputs "
                                "are blank and the valuation is gated until you enter them with dates and sources.", note)
    ab.activate()

    for name, ws in sheets.items():
        ws.protect("", {"select_locked_cells": True, "select_unlocked_cells": True,
                        "format_columns": True, "format_rows": True})
    ins.set_landscape()
    ins.fit_to_pages(1, 0)
    wb.close()
    return out.getvalue(), expected


def saved_memo():
    body = MEMO_PATH.read_text().split("## Claude research notes", 1)[1]
    return {"title": "Saved Apple review: three-role Claude Code memo from the first end-to-end run (unedited)",
            "text": body, "note": SAVED_MEMO_NOTE}


def filename(data):
    slug = re.sub(r"[^A-Za-z0-9]+", "-", data["issuer"]).strip("-").lower()[:40] or "company"
    return f"{slug}-fy{data['years'][-1]['end'][:4]}-investment-model.xlsx"


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--input", type=Path, help="Snapshot JSON (default: bundled Apple demo)")
    parser.add_argument("--memo", type=Path, help="Markdown memo to include (default: saved Apple memo for the demo)")
    parser.add_argument("--output", type=Path, help=f"Output .xlsx (default: {EXAMPLE.relative_to(ROOT)} for the demo)")
    args = parser.parse_args()
    try:
        data = json.loads((args.input or APPLE_PATH).read_text())
        check(data)
        if args.memo:
            memo = {"title": f"Memo from {args.memo.name}", "text": args.memo.read_text()}
        else:
            memo = saved_memo() if is_apple_demo(data) else None
        output = args.output or (EXAMPLE if is_apple_demo(data) else Path(filename(data)))
        raw, _ = build(data, memo)
        output.write_bytes(raw)
        print(output)
    except ModuleNotFoundError:
        sys.exit("Excel export needs XlsxWriter: python3 -m pip install -r requirements.txt")
    except (ValueError, OSError, KeyError, TypeError) as exc:
        sys.exit(f"Excel model: {exc}")


if __name__ == "__main__":
    main()

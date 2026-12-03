"""Daily US equity opportunity screen using Yahoo Finance via yfinance."""
import argparse
from collections import Counter
from zoneinfo import ZoneInfo
import json
import math
import os
import tempfile
import time
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import quote
from ratings import market_rating

CACHE = Path.home() / "Library/Caches/wall-street-analyst/latest-market.json"
EXCHANGES = ("NYQ", "NMS", "NGM", "NCM", "ASE")
LIMIT = 250


def numeric(value):
    if isinstance(value, (float, int)) and math.isfinite(value):
        return value
    return None


def evaluate(row):
    """Flag two auditable signals on liquid dollar-denominated common equities."""
    price, volume, avg, change, high, pe, forward = [numeric(row.get(k)) for k in (
        "regularMarketPrice", "regularMarketVolume", "averageDailyVolume3Month",
        "regularMarketChangePercent", "fiftyTwoWeekHigh", "trailingPE", "forwardPE")]
    if row.get("currency") != "USD" or price is None or price < 5 or not avg or price * avg < 5_000_000:
        return None
    rvol = volume / avg if volume is not None else None
    stamp = numeric(row.get("regularMarketTime"))
    as_of = datetime.fromtimestamp(stamp, ZoneInfo("America/New_York")).date().isoformat() if stamp else None
    call = market_rating(row, as_of)
    if call["aligned"] < 2 or call["strength"] < 45 or not as_of:
        return None
    return {"symbol": row["symbol"], "name": row.get("shortName") or row["symbol"],
            "price": price, "change_pct": change, "relative_volume": rvol,
            "trailing_pe": pe, "forward_pe": forward, "rating": call,
            "quote_time": row.get("regularMarketTime"), "exchange": row.get("exchange"),
            "url": "https://finance.yahoo.com/quote/" + quote(row["symbol"], safe="") + "/"}


def scan(provider, pause=time.sleep, exchanges=EXCHANGES):
    quotes = {}
    segments = []
    for exchange in exchanges:
        offset, total, error = 0, None, None
        seen = set()
        try:
            while total is None or offset < total:
                page = provider(exchange, offset)
                total = int(page["total"])
                rows = page["quotes"]
                if not rows:
                    if offset < total:
                        error = "Provider pagination stopped early"
                    break
                before = len(seen)
                for item in rows:
                    symbol = item.get("symbol")
                    if symbol:
                        seen.add(symbol)
                        quotes[symbol] = item
                if before == len(seen):
                    error = "Provider repeated a page"
                    break
                offset += len(rows)
                pause(.5)
            if total is not None and len(seen) < total and not error:
                error = "Unique symbols below reported total"
        except Exception as exc:
            error = str(exc) or type(exc).__name__
        segments.append({"exchange": exchange, "expected": total, "seen": len(seen), "error": error})
        if error and ("429" in error or "rate limit" in error.lower() or "too many requests" in error.lower()):
            break
    # The dominant regular-session date avoids ranking halted or stale listings.
    ny = ZoneInfo("America/New_York")
    dates = {sym: datetime.fromtimestamp(stamp, ny).date().isoformat()
             for sym, row in quotes.items() if (stamp := numeric(row.get("regularMarketTime"))) and stamp > 0}
    # Thinly traded OTC listings can outnumber active listings and carry older timestamps.
    # Anchor the comparison to liquid primary-exchange quotes when available.
    primary = [day for sym, day in dates.items() if quotes[sym].get("exchange") in EXCHANGES
               and (numeric(quotes[sym].get("regularMarketVolume")) or 0) >= 100000]
    counts = Counter(primary or dates.values())
    session = max(counts, key=lambda day: (counts[day], day)) if counts else None
    session_rows = [quotes[sym] for sym, day in dates.items() if day == session]
    matching = [result for row in session_rows if (result := evaluate(row))]
    matching.sort(key=lambda x: (-x["rating"]["strength"], -x["rating"]["aligned"], x["symbol"]))
    return {"rating_version": 1, "scanned_at": datetime.now(timezone.utc).isoformat(), "source": "Yahoo Finance / yfinance",
            "scope": "Yahoo equity listings across the selected US exchange codes",
            "requested_exchanges": list(exchanges),
            "complete": len(segments) == len(exchanges) and all(not s["error"] for s in segments),
            "seen": len(quotes), "quote_session": session, "session_count": len(session_rows), "matches": len(matching), "segments": segments, "candidates": matching}


def yahoo():
    import yfinance as yf
    def page(exchange, offset):
        query = yf.EquityQuery("eq", ["exchange", exchange])
        return yf.screen(query, offset=offset, size=LIMIT, sortField="ticker", sortAsc=True)
    us_codes = yf.EquityQuery("eq", ["region", "us"]).valid_values["exchange"]["us"]
    exchanges = [*EXCHANGES, *sorted(set(us_codes) - set(EXCHANGES))]
    return scan(page, exchanges=exchanges)


def filing_snapshot(symbol):
    """Normalize Yahoo annual statements to the filing dashboard input units."""
    import re
    import yfinance as yf
    from analyst import packet
    if not isinstance(symbol, str) or not re.fullmatch(r"[A-Za-z0-9.^=-]{1,20}", symbol):
        raise ValueError("Enter a valid Yahoo ticker.")
    ticker = yf.Ticker(symbol.upper())
    try:
        info = ticker.get_info()
        income, cash = ticker.income_stmt, ticker.cashflow
    except Exception as exc:
        raise ValueError(f"Yahoo could not load {symbol.upper()}: {exc}") from exc
    if info.get("financialCurrency") != "USD":
        raise ValueError("The model requires annual financial statements explicitly reported in USD.")
    years = []
    for end in sorted(set(income.columns) & set(cash.columns), reverse=True):
        try:
            revenue = float(income.at["Total Revenue", end])
            operating = float(income.at["Operating Income", end])
            ocf = float(cash.at["Operating Cash Flow", end])
            capex = float(cash.at["Capital Expenditure", end])
        except (TypeError, KeyError, ValueError):
            continue
        if not all(math.isfinite(n) for n in (revenue, operating, ocf, capex)) or capex > 0:
            continue
        years.append({"end": end.date().isoformat(), "revenue": revenue / 1e6,
                      "operating_income": operating / 1e6, "operating_cash": ocf / 1e6,
                      "capex": -capex / 1e6})
        if len(years) == 2:
            break
    if len(years) < 2:
        raise ValueError("Yahoo lacks comparable annual income and cash flow data for this symbol.")
    data = {"issuer": info.get("longName") or symbol.upper(), "years": years[::-1],
            "basis": f"{symbol.upper()} annual statements from Yahoo Finance. USD millions. Verify against the issuer filing.",
            "filing": f"https://finance.yahoo.com/quote/{quote(symbol.upper(), safe='')}/financials/"}
    # Keep market observations separate from annual financial statements.
    # Timestamps and FY labels prevent historical cases from appearing current.
    price = numeric(info.get("regularMarketPrice"))
    stamp = numeric(info.get("regularMarketTime"))
    latest = max(d for d in income.columns if d.date().isoformat() == years[0]["end"])
    def line(key):
        if key not in income.index:
            return None
        try:
            return numeric(float(income.at[key, latest]))
        except (TypeError, ValueError):
            return None
    pretax, tax, shares = line("Pretax Income"), line("Tax Provision"), line("Diluted Average Shares")
    share_basis = "Reported diluted average shares"
    if shares is None:
        diluted_income = line("Diluted NI Availto Com Stockholders")
        diluted_eps = line("Diluted EPS")
        if diluted_income is not None and diluted_eps and diluted_income / diluted_eps > 0:
            shares = diluted_income / diluted_eps
            share_basis = "Estimated from diluted earnings available to common shareholders divided by reported diluted EPS (EPS rounding affects precision)"
    data["market_inputs"] = {"ticker": symbol.upper(), "annual_end": years[0]["end"],
        "quote_usd": price if info.get("currency") == "USD" and stamp else None,
        "quote_date": datetime.fromtimestamp(stamp, timezone.utc).date().isoformat() if stamp else None,
        "quote_url": f"https://finance.yahoo.com/quote/{quote(symbol.upper(), safe='')}/",
        "diluted_share_basis": share_basis,
        "diluted_shares_millions": shares / 1e6 if shares and shares > 0 else None,
        "effective_tax_rate": tax / pretax if tax is not None and pretax and pretax > 0 else None,
        "net_nonoperating_usd_millions": pretax / 1e6 - years[0]["operating_income"] if pretax is not None else None}
    day = data["market_inputs"]["quote_date"]
    call = market_rating(info, day) if day else None
    if CACHE.exists():
        try:
            cached = json.loads(CACHE.read_text())
        except (OSError, ValueError):
            cached = {}
        if cached.get("rating_version") == 1 and cached.get("quote_session") == day:
            call = next((c["rating"] for c in cached["candidates"] if c["symbol"] == symbol.upper()), call)
    if call and call["position"] != "NO CALL" and call["aligned"] >= 2 and call["strength"] >= 45:
        data["market_rating"] = call
    packet(data)
    return data


def save(report, path=CACHE):
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(mode="w", dir=path.parent, delete=False) as f:
        json.dump(report, f, allow_nan=False)
    os.replace(f.name, path)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=CACHE)
    args = parser.parse_args()
    result = yahoo()
    if result["seen"] or result["complete"]:
        save(result, args.output)
    print(json.dumps({**result, "candidates": result["candidates"][:10]}, indent=2))
    raise SystemExit(0 if result["complete"] else 2)

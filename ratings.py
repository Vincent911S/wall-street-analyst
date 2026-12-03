"""Directional research ratings. Strength measures signed evidence agreement."""
import math


def scaled(value, scale):
    return max(-1.0, min(1.0, value / scale))


def rating(factors, basis, as_of, risk):
    net = sum(weight for weight, _ in factors)
    return {"position": "BUY" if net > 0 else "SELL" if net < 0 else "NO CALL",
            "strength": round(100 * abs(net) / 3, 1), "basis": basis, "as_of": as_of,
            "evidence": [reason for _, reason in factors], "risk": risk,
            "aligned": sum(weight * net > 0 for weight, _ in factors)}


def market_rating(row, as_of):
    def n(key):
        value = row.get(key)
        return value if isinstance(value, (int, float)) and math.isfinite(value) else None

    factors = []
    change, volume, average = n("regularMarketChangePercent"), n("regularMarketVolume"), n("averageDailyVolume3Month")
    if change is not None and volume is not None and average and average > 0:
        relative = volume / average
        weight = scaled(change, 5) * min(1, max(0, relative) / 2)
        factors.append((weight, f"Price {change:+.1f}% on {relative:.2f}× average volume."))
    fast, slow = n("fiftyDayAverage"), n("twoHundredDayAverage")
    if fast and fast > 0 and slow and slow > 0:
        trend = fast / slow - 1
        factors.append((scaled(trend, .15), f"50-day average {trend:+.1%} versus the 200-day average."))
    trailing, forward = n("trailingPE"), n("forwardPE")
    if trailing and trailing > 0 and forward and forward > 0:
        growth = trailing / forward - 1
        factors.append((scaled(growth, .30), f"P/E {trailing:.1f}× trailing vs {forward:.1f}× forward implies {growth:+.0%} EPS change."))
    call = rating(factors, "Market screen", as_of, "")
    side = call["position"]
    reversal = "below" if side == "BUY" else "above"
    call["risk"] = (f"Recheck if the 50-day average crosses {reversal} the 200-day average "
                    "or forward earnings estimates change. Remove the call if fewer than two factors agree "
                    "or strength falls below 45/100.")
    return call


def proposal_rating(data):
    observed = data.get("market_rating")
    if (isinstance(observed, dict) and observed.get("position") in ("BUY", "SELL")
            and isinstance(observed.get("strength"), (float, int)) and 0 <= observed["strength"] <= 100
            and isinstance(observed.get("evidence"), list) and observed["evidence"]
            and all(isinstance(reason, str) for reason in observed["evidence"])
            and all(isinstance(observed.get(key), str) for key in ("as_of", "basis", "risk"))):
        return observed
    old, new = data["years"]
    growth = new["revenue"] / old["revenue"] - 1
    margin_delta = new["operating_income"] / new["revenue"] - old["operating_income"] / old["revenue"]
    def cash_margin(year):
        return (year["operating_cash"] - year["capex"]) / year["revenue"]
    cash_delta = cash_margin(new) - cash_margin(old)
    factors = [(scaled(growth, .15), f"Annual sales growth {growth:+.1%}."),
               (scaled(margin_delta, .05), f"Operating margin change {margin_delta*100:+.2f} pp."),
               (scaled(cash_delta, .05), f"Free cash flow margin change {cash_delta*100:+.2f} pp.")]
    return rating(factors, "Annual fundamentals", new["end"],
                  "Review at the next earnings release. This filing-only view omits the current share price and valuation.")

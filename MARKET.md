# Daily opportunity screen

Install the optional Yahoo client in the Python environment used to launch the dashboard.

```sh
python3 -m pip install -r requirements-market.txt
python3 market.py
python3 dashboard.py
```

Open **Market screen** for the latest saved scan. **Run Yahoo scan** refreshes it. **Analyze** imports the selected company's annual statements for the research and Excel workflows. The [yfinance screener](https://ranaroussi.github.io/yfinance/reference/api/yfinance.screen.html) is an unofficial Yahoo Finance client for personal research. Availability, coverage and quote delays depend on the provider.

The screen pages through each supported US exchange in groups of up to 250 stocks and keeps one quote per ticker. It reports retrieved and expected counts for each exchange. The live client enumerates every US exchange code supported by its Yahoo EquityQuery catalog, including the major exchanges and supported OTC venues. Non-US listings and instruments classified outside Yahoo equities are excluded. Stocks below $5 are counted in coverage and excluded from the shortlist. Signals use USD quotes and require at least $5 million in estimated average daily dollar volume (price times three-month average volume).

The 1–3 month screen scores three inputs. Each contributes between −1 and +1.

- **Price and volume** uses the daily percentage move divided by five percentage points (capped at ±1), multiplied by relative volume divided by two (capped at 1).
- **Trend** uses the 50-day moving average divided by the 200-day moving average minus one. A spread of ±15% earns a full directional point.
- **Earnings expectations** uses trailing P/E divided by forward P/E minus one. Both multiples must be positive. A change of ±30% earns a full point. Differences in earnings definitions and analyst forecast periods can affect this comparison.

A missing factor contributes zero. Positive net evidence gives BUY, negative gives SELL. Only candidates with two or more aligned factors and absolute net strength of at least 45 on a fixed 100-point scale appear. Opposing evidence cancels support. Sort order is descending strength for either direction, then aligned-factor count and ticker. Strength is a research heuristic without a calibrated probability or historical performance estimate. SELL means reduce or avoid exposure.

For a filing without a qualifying market call, the proposal uses annual revenue growth, operating margin change, and FCF margin change, with full contributions at ±15%, ±5 percentage points and ±5 percentage points, respectively. This view is dated to the filing period. Exact zero net evidence is labeled NO CALL. Each proposal identifies its basis and carries the evidence into Excel. The optional P/E valuation remains independently editable.

Data collected across multiple pages can change during a scan. A partial run exits with status 2. Zero-coverage failures leave the last successful cache intact. The cache lives outside Git and no vendor quotes are published. Re-run the command after the close for a full-session volume comparison.

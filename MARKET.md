# Daily opportunity screen

Install the optional Yahoo client in the Python environment used to launch the dashboard.

```sh
python3 -m pip install -r requirements-market.txt
python3 market.py
python3 dashboard.py
```

Open **Market screen** for the latest saved scan. **Run Yahoo scan** refreshes it. **Analyze** imports the selected company's annual statements for the research and Excel workflows. The [yfinance screener](https://ranaroussi.github.io/yfinance/reference/api/yfinance.screen.html) is an unofficial Yahoo Finance client for personal research. Availability, coverage and quote delays depend on the provider.

The screen pages through each supported US exchange in groups of up to 250 stocks and keeps one quote per ticker. It reports retrieved and expected counts for each exchange. The live client enumerates every US exchange code supported by its Yahoo EquityQuery catalog, including the major exchanges and supported OTC venues. Non-US listings and instruments classified outside Yahoo equities are excluded. Stocks below $5 are counted in coverage and excluded from the shortlist. Signals use USD quotes and require at least $5 million in estimated average daily dollar volume (price times three-month average volume).

- **Momentum + volume** requires a daily gain of at least 2% and relative volume of at least 1.5×.
- **Lower forward P/E near high** requires positive forward P/E at or below 20, below positive trailing P/E, and a price at least 85% of its 52-week high.

The session is the most common New York quote date among major-exchange listings with at least 100,000 shares of reported volume (latest date breaks ties). If this sample is unavailable the screen uses all timestamped quotes. Only quotes from that session qualify. A missing input prevents the affected rule from firing. The output retains quote timestamps and both multiples. The rank uses signal count, relative volume, then ticker. Data collected across multiple pages can change during a scan. A partial run exits with status 2. Zero-coverage failures leave the last successful cache intact. The cache lives outside Git and no vendor quotes are published. Re-run the command after the close for a full-session volume comparison.

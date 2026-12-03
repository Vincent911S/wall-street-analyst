# Wall Street Analyst

A filing-driven equity research tool built with Python and Claude Code. Start with a company's annual statements, reconcile earnings and cash flow, then run a three-role research review against the same evidence.

**Case study · Apple FY2025**

Revenue grew 6.4% and operating margin expanded 46 basis points. Free cash flow fell $10.04 billion. Of that decline, $6.77 billion came from lower operating cash flow and $3.27 billion from higher capital spending. A research analyst can then examine the operating cash flow reconciliation and tax disclosures to test whether the decline reflects payment timing or a sustained change in cash generation. [Read the financial brief](examples/apple-brief.md) · [Inspect the 10-K](https://www.sec.gov/Archives/edgar/data/320193/000032019325000079/aapl-20250927.htm)

## Find a company to research

Open **Market screen** on the dashboard to screen US equity listings using Yahoo Finance, filter the results, and open a company’s annual statements. You can also enter a Yahoo ticker directly. [Screening rules and installation](MARKET.md).

## Open the browser dashboard

For the complete workflow, install the dependencies in the project environment and launch the dashboard.

```sh
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt -r requirements-market.txt
.venv/bin/python dashboard.py
```
 The dashboard opens at `http://127.0.0.1:8765/` on your Mac. Explore the bundled Apple case, open a saved JSON snapshot, or load a filing by CIK using the SEC contact setting below. Expand the saved Apple review or run a fresh three-role memo with your signed-in Claude CLI. Press Control-C in the launch terminal to stop the server.

## Build an investment proposal in Excel

Click **Download Excel model** for the active company. Each export creates a new editable workbook containing the two annual statements, five projected fiscal years, a forward P/E valuation, a printable proposal and the current Claude memo when available. Re-export to capture a new dashboard snapshot. Excel edits stay in the downloaded copy.

1. On **Inputs**, check the dated quote and share count, then set annual growth, operating margin, net nonoperating income, tax and diluted-share changes. For Yahoo cases, available USD inputs carry their sources. Enter missing values with a source and date.
2. The **Proposal** already opens with a dated BUY or SELL and its evidence. To run your own valuation scenario, enter your **target forward P/E** in Inputs!C23. Check the price implied by FY+1 diluted EPS on **Valuation** and adjust the buy and sell thresholds to your research policy. The implied percentage change excludes dividends and has no assumed realization date.
3. Review the five-year EPS path on **Projections**. Write the thesis, catalysts, and risks on **Proposal**, then print that sheet to present your case.

[Download the worked Apple workbook](examples/apple-investment-model.xlsx). The October 31, 2025 price belongs to this historical case. The target multiple starts blank so the analyst can supply a defensible valuation assumption.

## Run the case study

Requires Python 3.9 or later. The bundled case runs offline using the standard library.

```sh
python3 analyst.py
python3 -m unittest -v
```

For the full memo, sign into Claude Code on your machine and run the following command. It makes three sequential model requests using your configured Claude account. Output is Markdown.

```sh
python3 analyst.py --claude > research-memo.md
```

## Research another company

Live retrieval depends on SEC network access. If EDGAR rejects the request with HTTP 403, use a saved snapshot with `--input`.

Pass a Central Index Key (CIK) to retrieve a company's latest original annual filing from SEC EDGAR. Set the user agent to your own name and contact email.

```sh
export SEC_USER_AGENT="Your Name contact@your-domain.com"
python3 analyst.py --cik 320193 --claude
```

For a point-in-time analysis, copy the [Apple snapshot](examples/apple.json), enter the comparative annual figures from one filing in USD millions, include the filing URL, and pass the file with `--input path/to/snapshot.json`. Enter capital spending as a positive outflow.

## How the research team works

| Stage | Responsibility |
|---|---|
| Python financial model | Computes revenue and operating income growth, free cash flow, operating and FCF margins, and a cash flow bridge. Labels evidence E1–E7. |
| Fundamental analyst | Develops a thesis and proposes an observation that would invalidate it. |
| Risk analyst | Reads the evidence and the first analyst's thesis, then challenges assumptions and identifies missing information. |
| Research director | Reconciles both views and selects the next disclosure to inspect. |

The model receives the evidence packet and earlier role outputs with tools disabled. The filing URL documents provenance. Claude does not retrieve the full filing in this workflow. Review its citations and hypotheses against the original statements before using the memo.

## Coverage

The EDGAR adapter selects USD-denominated US GAAP facts from one original 10-K accession and matches exact annual periods across the four input line items. Issuers using unsupported tags, non-USD units, or noncomparable periods may require manual inputs. Banks and insurers generally need sector-specific measures. The bundled 2025 Apple case stays fixed across runs. Live mode selects the latest original 10-K and can return a different year.

Free cash flow is operating cash flow less cash capital expenditure. Percentage growth is omitted for nonpositive comparison bases. This workflow evaluates reported fundamentals. Security valuation and return prediction require additional inputs.

## Screen a watchlist

```sh
python3 screen.py
python3 screen.py --cik 320193 --cik 789019
```

The offline filing screen flags companies with both revenue growth and operating margin expansion, then separates those whose free cash flow declined. Each row shows the fiscal end and links to its filing. Inspect the cash flow bridge for flagged companies. Repeat `--input` to compare saved point-in-time snapshots. The screen retains successful rows and returns a nonzero exit code if a company cannot be processed.

## Read the Claude case review

The [three-role Apple memo](examples/apple-claude.md) preserves the model's original responses from the first end-to-end run. The director prompt now explicitly checks both legs of the cash flow bridge. One issue survives the director's review. The director attributes the FCF margin decline to higher capex without accounting for lower operating cash flow or the change in the revenue denominator. Of the $10.04 billion decline in FCF dollars, lower operating cash flow explains roughly 67% and higher capex roughly 33%. The source packet also cannot establish pricing power. These are examples of why an analyst reviews AI commentary against the underlying model.

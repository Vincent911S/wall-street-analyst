"""Screen a watchlist for operating improvement and cash-flow divergence."""
import argparse
import json
import sys
import time
from pathlib import Path

from analyst import ROOT, from_sec, packet


def classify(data):
    packet(data)  # Apply the same annual-period, finite-value and sign checks as the brief.
    old, new = data["years"]
    growth = new["revenue"] / old["revenue"] - 1
    margin_change = new["operating_income"] / new["revenue"] - old["operating_income"] / old["revenue"]
    fcf_change = (new["operating_cash"] - new["capex"]) - (old["operating_cash"] - old["capex"])
    if growth > 0 and margin_change > 0:
        signal = "Growth with cash divergence" if fcf_change < 0 else "Growth with stable or rising FCF"
    else:
        signal = "Outside growth screen"
    return (f"| [{data['issuer']}]({data['filing']}) | {new['end']} | {growth:+.1%} | "
            f"{margin_change*10000:+.0f} | {fcf_change:+,.1f} | {signal} |")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, action="append", default=[])
    parser.add_argument("--cik", action="append", default=[])
    args = parser.parse_args()
    inputs = args.input or ([] if args.cik else [ROOT / "examples/apple.json"])
    print("| Issuer | Fiscal end | Revenue growth | Operating margin Δ (bp) | FCF Δ ($m) | Research flag |")
    print("|---|---|---:|---:|---:|---|")
    failed = False
    for source in [*inputs, *args.cik]:
        try:
            if isinstance(source, Path):
                data = json.loads(source.read_text())
            else:
                time.sleep(0.3)
                data = from_sec(source)
            print(classify(data))
        except (OSError, KeyError, TypeError, ValueError) as exc:
            print(f"{source}: {exc}", file=sys.stderr)
            failed = True
    return int(failed)


if __name__ == "__main__":
    sys.exit(main())

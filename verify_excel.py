"""Recalculate the Apple workbook in Microsoft Excel for Mac and compare every formula cell
with the Python reference model, across default, changed and missing-input scenarios.

Requires macOS, Microsoft Excel and permission for your terminal to control Excel.
Each scenario opens a fresh temporary copy, edits input cells, recalculates and closes
without saving. Exit code 0 means every formula cell matched in every scenario.
"""
import copy
import json
import math
import subprocess
import sys
import tempfile
import time
from datetime import date
from pathlib import Path

import excel_model as m

SEP = "\x1e"
HANDLER = '''
on fmt(v)
  set c to class of v
  if c is date then
    return "D:" & (year of v as text) & "-" & text -2 thru -1 of ("0" & ((month of v) as integer)) & "-" & text -2 thru -1 of ("0" & (day of v))
  else if c is boolean then
    return "B:" & (v as text)
  else if c is real or c is integer then
    return "N:" & (v as text)
  else
    return "S:" & (v as text)
  end if
end fmt
'''


def serial(when):
    return (when - date(1899, 12, 30)).days


def run(script):
    proc = subprocess.run(["osascript", "-"], input=script, text=True, capture_output=True, timeout=180)
    if proc.returncode:
        raise RuntimeError(proc.stderr.strip())
    return proc.stdout.rstrip("\n")


def excel(path, edits, cells):
    subprocess.run(["open", "-g", "-a", "Microsoft Excel", str(path)], check=True)
    name = path.name
    for _ in range(60):
        probe = f'tell application "Microsoft Excel" to return (exists workbook "{name}") as text'
        if run(probe) == "true":
            break
        time.sleep(0.5)
    lines = [HANDLER, 'tell application "Microsoft Excel"', f'set wb to workbook "{name}"']
    for cell, value in edits.items():
        sheet, ref = cell.split("!")
        target = f'range "{ref}" of worksheet "{sheet}" of wb'
        literal = json.dumps(value) if isinstance(value, str) else repr(value)  # AppleScript needs double quotes
        lines.append(f"clear contents {target}" if value is None else f"set value of {target} to {literal}")
    lines.append("calculate")
    lines.append("set out to {}")
    for cell in cells:
        sheet, ref = cell.split("!")
        lines.append(f'set end of out to my fmt(value of range "{ref}" of worksheet "{sheet}" of wb)')
    lines += ["close wb saving no", f"set AppleScript's text item delimiters to (ASCII character 30)",
              "return out as text", "end tell"]
    return dict(zip(cells, run("\n".join(lines)).split(SEP)))


def same(got, want):
    kind, _, raw = got.partition(":")
    if want is None or want == "":
        return kind == "S" and raw == ""
    if isinstance(want, bool):
        return kind == "B" and raw == str(want).lower()
    if isinstance(want, date):
        return kind == "D" and raw == want.isoformat()
    if isinstance(want, (int, float)):
        return kind == "N" and math.isclose(float(raw), want, rel_tol=1e-9, abs_tol=1e-9)
    return kind == "S" and raw == want


def scenarios(base):
    def tweak(**changes):
        a = copy.deepcopy(base)
        for key, value in changes.items():
            if isinstance(value, tuple):
                a[key][value[0]] = value[1]
            else:
                a[key] = value
        return a
    stale = date(2026, 10, 1)
    return [
        ("Defaults (target P/E blank)", {}, base, "INCOMPLETE"),
        ("Target P/E 30x", {"Inputs!C23": 30}, tweak(target_pe=30), "SELL"),
        ("Target P/E 40x", {"Inputs!C23": 40}, tweak(target_pe=40), "BUY"),
        ("Target 36x, FY+1 growth 10%, shares -3%/yr",
         {"Inputs!C23": 36, "Inputs!C6": 0.10, **{f"Inputs!{c}10": -0.03 for c in m.YEAR_COLS}},
         tweak(target_pe=36, growth=(0, 0.10), share_change=[-0.03] * m.YEARS), None),
        ("Tax rate missing for FY+3", {"Inputs!C23": 30, "Inputs!E9": None}, tweak(target_pe=30, tax=(2, None)), "INCOMPLETE"),
        ("Price missing", {"Inputs!C23": 30, "Inputs!C18": None}, tweak(target_pe=30, price=None), "INCOMPLETE"),
        ("Price dated after approximate FY+1 end", {"Inputs!C23": 30, "Inputs!C19": serial(stale)},
         tweak(target_pe=30, price_date=stale), "INCOMPLETE"),
        ("Share count missing", {"Inputs!C23": 30, "Inputs!C13": None}, tweak(target_pe=30, shares=None), "INCOMPLETE"),
    ]


def main():
    data = json.loads(m.APPLE_PATH.read_text())
    base = m.assumptions(data)
    raw, cells = m.build(data, m.saved_memo(), base)
    failures = 0
    with tempfile.TemporaryDirectory() as tmp:
        for i, (label, edits, a, want_rec) in enumerate(scenarios(base)):
            _, expected = m.build(data, m.saved_memo(), a)
            path = Path(tmp) / f"verify-{i}.xlsx"
            path.write_bytes(raw)
            got = excel(path, edits, list(expected))
            bad = [(c, got.get(c), v) for c, v in expected.items() if not same(got.get(c, "?:"), v)]
            rec = got["Valuation!B30"].partition(":")[2]
            if want_rec and rec != want_rec:
                bad.append(("Valuation!B30 expected", rec, want_rec))
            failures += bool(bad)
            print(f"{'PASS' if not bad else 'FAIL'}  {label}: {len(expected) - len(bad)}/{len(expected)} formula cells match; "
                  f"recommendation {rec}; FY+1E EPS {got['Valuation!B4'].partition(':')[2] or 'blank'}; "
                  f"implied change {got['Valuation!B12'].partition(':')[2] or 'blank'}")
            for cell, have, want in bad[:10]:
                print(f"      {cell}: Excel {have!r} vs reference {want!r}")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())

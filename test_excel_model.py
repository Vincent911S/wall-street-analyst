import copy
import io
import json
import re
import unittest
import zipfile
from datetime import date

import excel_model as m

try:
    import xlsxwriter  # noqa: F401
    HAVE_XLSX = True
except ModuleNotFoundError:
    HAVE_XLSX = False

NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
FUNCTIONS = {"IF", "AND", "ISNUMBER", "COUNT", "COUNTIF", "MIN", "MAX", "LEN"}


def parts(raw):
    with zipfile.ZipFile(io.BytesIO(raw)) as z:
        return {name: z.read(name).decode() for name in z.namelist()}


def sheet_xml(files, name):
    order = re.findall(r'<sheet name="([^"]+)"', files["xl/workbook.xml"])
    return files[f"xl/worksheets/sheet{order.index(name) + 1}.xml"]


@unittest.skipUnless(HAVE_XLSX, "Install requirements.txt to test the Excel export")
class ExcelModelTests(unittest.TestCase):
    def setUp(self):
        self.apple = json.loads(m.APPLE_PATH.read_text())
        self.other = copy.deepcopy(self.apple)
        self.other.update(issuer="Example Corp", filing="https://www.sec.gov/Archives/example.htm")

    def test_shape_names_and_protection(self):
        raw, expected = m.build(self.apple, m.saved_memo())
        files = parts(raw)
        workbook = files["xl/workbook.xml"]
        self.assertEqual(tuple(re.findall(r'<sheet name="([^"]+)"', workbook)), m.SHEETS)
        names = re.findall(r'<definedName name="([^"]+)"', workbook)
        for name in ("Growth", "TaxRate", "Shares", "Price", "PriceDate", "TargetPE", "FwdEPS", "Recommendation"):
            self.assertIn(name, names)
        for name in names:  # A name shaped like a cell address silently points at that cell.
            if not name.startswith("_xlnm"):
                self.assertNotRegex(name, r"^[A-Za-z]{1,3}\d+$|^[RrCc]\d*$|^[Rr]\d*[Cc]\d*$")
        self.assertIn("_xlnm.Print_Area", workbook)
        for name in m.SHEETS:
            self.assertIn("<sheetProtection", sheet_xml(files, name))
        self.assertIn("Projections!C16", expected)
        self.assertEqual(expected["Valuation!B30"], "INCOMPLETE")

    def test_apple_demo_inputs_are_sourced_and_tie(self):
        a = m.assumptions(self.apple)
        self.assertEqual((a["price"], a["price_date"]), (270.37, date(2025, 10, 31)))
        self.assertIn("chartexchange.com", a["price_source"])
        self.assertEqual((a["shares"], a["shares_date"]), (15004.697, date(2025, 9, 27)))
        self.assertIsNone(a["target_pe"])
        r = m.compute(self.apple, a)
        self.assertAlmostEqual(r["ni"][0], 112010, places=6)
        self.assertAlmostEqual(r["eps"][0], 7.465, places=3)
        self.assertEqual(r["gates"].count(False), 1)  # only the analyst's target multiple
        self.assertEqual(r["recommendation"], "INCOMPLETE")

    def test_recommendation_rules_and_gates(self):
        a = m.assumptions(self.apple)
        for pe, want in [(30, "SELL"), (40, "BUY"), (34, "HOLD")]:
            a["target_pe"] = pe
            self.assertEqual(m.compute(self.apple, a)["recommendation"], want)
        for key, value in [("price", None), ("shares", None), ("price_source", ""),
                           ("price_date", date(2026, 9, 27)), ("buy", -0.2)]:
            b = dict(a, **{key: value})
            self.assertEqual(m.compute(self.apple, b)["recommendation"], "INCOMPLETE", key)
        b = copy.deepcopy(a)
        b["tax"][3] = None
        r = m.compute(self.apple, b)
        self.assertIsNone(r["eps"][4])
        self.assertEqual(r["recommendation"], "INCOMPLETE")

    def test_no_carryover_to_other_issuers(self):
        a = m.assumptions(self.other)
        self.assertEqual(a["origin"], "snapshot only")
        self.assertIsNone(a["price"])
        self.assertIsNone(a["shares"])
        self.assertEqual(a["tax"], [None] * m.YEARS)
        raw, expected = m.build(self.other)
        text = "".join(parts(raw).values())
        for leaked in ("270.37", "15004.697", "chartexchange", "20719"):
            self.assertNotIn(leaked, text)
        self.assertEqual(expected["Valuation!B30"], "INCOMPLETE")
        self.assertEqual(expected["Projections!C16"], None)

    def test_market_inputs_are_consumed_with_sources(self):
        data = copy.deepcopy(self.other)
        data["market_inputs"] = {"ticker": "EXM", "annual_end": "2025-09-27", "quote_usd": 50.5,
                                 "quote_date": "2025-11-03", "quote_url": "https://finance.yahoo.com/quote/EXM/",
                                 "diluted_shares_millions": 1000.0, "effective_tax_rate": 0.2,
                                 "net_nonoperating_usd_millions": 12.5}
        a = m.assumptions(data)
        self.assertEqual((a["price"], a["price_date"], a["shares"]), (50.5, date(2025, 11, 3), 1000.0))
        self.assertEqual(a["tax"], [0.2] * m.YEARS)
        self.assertEqual(a["nonop"], [12.5] * m.YEARS)
        self.assertIn("regularMarketPrice", a["price_source"])
        self.assertEqual(len(a["sources"]), 4)
        # Missing values stay blank; mismatched or invalid values are rejected with a note.
        data["market_inputs"].update(quote_usd=None, effective_tax_rate=1.4, annual_end="2024-09-28")
        a = m.assumptions(data)
        self.assertIsNone(a["price"])
        self.assertIsNone(a["shares"])
        self.assertEqual(a["tax"], [None] * m.YEARS)
        self.assertTrue(any("annual_end" in n for n in a["notes"]))
        data["market_inputs"].update(annual_end="2025-09-27", quote_usd=10, quote_url="https://evil.example/q")
        a = m.assumptions(data)
        self.assertIsNone(a["price"])
        self.assertEqual(a["tax"], [None] * m.YEARS)

    def test_formula_injection_is_inert(self):
        data = copy.deepcopy(self.other)
        payloads = ['=HYPERLINK("https://evil.example","x")', "+SUM(1,1)", "-2+3", "@cmd", "=cmd|' /C calc'!A0"]
        data["issuer"] = payloads[0]
        data["basis"] = payloads[1] + " \x00\x07 basis"
        data["filing"] = "javascript:alert(1)"
        memo = {"title": payloads[3], "text": "\n".join(payloads) + "\n" + "x" * 30000}
        raw, _ = m.build(data, memo)
        files = parts(raw)
        formulas = [f for name, body in files.items() if name.startswith("xl/worksheets/")
                    for f in re.findall(r"<f>(.*?)</f>", body)]
        self.assertTrue(formulas)
        for formula in formulas:
            self.assertNotIn("evil", formula)
            self.assertNotIn("cmd", formula)
            self.assertTrue(set(re.findall(r"([A-Z]+)\(", formula)) <= FUNCTIONS, formula)
        strings = files["xl/sharedStrings.xml"]
        self.assertIn('=HYPERLINK("https://evil.example"', strings)
        self.assertIn("=cmd|", strings)
        self.assertNotIn("\x07", strings)
        self.assertNotIn("javascript:", "".join(b for n, b in files.items() if n.endswith(".rels")))
        self.assertEqual(m.filename(data), "hyperlink-https-evil-example-x-fy2025-investment-model.xlsx")

    def test_rejects_malformed_snapshots(self):
        for broken in ({}, dict(self.apple, years=self.apple["years"][:1]),
                       dict(self.apple, issuer=7)):
            with self.assertRaises(ValueError):
                m.build(broken)
        data = copy.deepcopy(self.apple)
        data["years"][1]["revenue"] = True
        with self.assertRaises(ValueError):
            m.check(data)

    def test_bundled_example_matches_generator(self):
        files = parts(m.EXAMPLE.read_bytes())
        self.assertEqual(tuple(re.findall(r'<sheet name="([^"]+)"', files["xl/workbook.xml"])), m.SHEETS)
        self.assertIn("270.37", "".join(files.values()))
        self.assertIn("Saved Apple review", files["xl/sharedStrings.xml"])


if __name__ == "__main__":
    unittest.main()

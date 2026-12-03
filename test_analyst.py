import json
import unittest
from unittest.mock import patch

from analyst import ROOT, TAGS, extract, packet, research


class AnalystTests(unittest.TestCase):
    def setUp(self):
        self.data = json.loads((ROOT / "examples/apple.json").read_text())

    def test_apple_reconciles(self):
        report = packet(self.data)
        self.assertIn("98,767.0 | -9.2%", report)
        self.assertIn("-10,040.0 million USD", report)
        self.assertIn("+46 bp", report)

    def test_missing_year_fails(self):
        self.data["years"][0]["end"] = "2023-09-30"
        with self.assertRaises(ValueError):
            packet(self.data)

    def test_negative_capex_fails(self):
        self.data["years"][0]["capex"] = -9447
        with self.assertRaises(ValueError):
            packet(self.data)

    def test_nonpositive_base(self):
        self.data["years"][0]["operating_income"] = -1
        self.assertIn("-1.0 | 133,050.0 | n/m", packet(self.data))

    def test_extractor_excludes_quarters_and_other_filings(self):
        facts = {}
        for field, tags in TAGS.items():
            rows = [{"start": str(int(y["end"][:4])-1) + "-10-01", "end": y["end"],
                     "form": "10-K", "accn": "A", "val": y[field] * 1000000} for y in self.data["years"]]
            rows.extend([dict(rows[-1], accn="B", val=123), dict(rows[-1], start="2025-07-01", val=456)])
            facts[tags[0]] = {"units": {"USD": rows}}
        self.assertEqual(self.data["years"], extract(facts, "A", "2025-09-27"))
        del facts[TAGS["capex"][0]]
        with self.assertRaises(ValueError):
            extract(facts, "A", "2025-09-27")

    @patch("analyst.ask", side_effect=["thesis", "challenge", "synthesis"])
    def test_director_receives_both_views(self, ask):
        self.assertIn("synthesis", research("evidence"))
        self.assertEqual(ask.call_args_list[-1].args[1:], ("evidence", "thesis\nchallenge"))


if __name__ == "__main__":
    unittest.main()

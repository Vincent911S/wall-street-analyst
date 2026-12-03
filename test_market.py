import unittest
from market import EXCHANGES, evaluate, scan


class MarketTests(unittest.TestCase):
    def setUp(self):
        self.row = dict(symbol="TEST", currency="USD", regularMarketTime=1796331600, regularMarketPrice=10,
                        regularMarketVolume=2000000, averageDailyVolume3Month=1000000,
                        regularMarketChangePercent=3, fiftyTwoWeekHigh=11, trailingPE=15, forwardPE=12)

    def test_signal_filters(self):
        self.assertEqual(evaluate(self.row)["rating"]["aligned"], 2)
        self.assertIsNone(evaluate(dict(self.row, currency="JPY")))
        self.assertIsNone(evaluate(dict(self.row, averageDailyVolume3Month=None)))

    def test_duplicate_page_and_partial_coverage(self):
        result = scan(lambda exchange, offset: {"total": 2, "quotes": [self.row]}, lambda _: None)
        self.assertFalse(result["complete"])
        self.assertEqual(result["matches"], 1)
        self.assertEqual(len(result["segments"]), len(EXCHANGES))

    def test_empty_universe(self):
        result = scan(lambda e, o: {"total": 0, "quotes": []}, lambda _: None)
        self.assertTrue(result["complete"])
        self.assertEqual(result["seen"], 0)

    def test_old_quotes_do_not_enter_today_shortlist(self):
        rows = [self.row, dict(self.row, symbol="SECOND"), dict(self.row, symbol="STALE", regularMarketTime=1600000000)]
        result = scan(lambda e, o: {"total": 3, "quotes": rows}, lambda _: None, ["NMS"])
        self.assertEqual(result["session_count"], 2)
        self.assertEqual(result["matches"], 2)
        self.assertNotIn("STALE", [c["symbol"] for c in result["candidates"]])

    def test_stale_otc_majority_cannot_set_the_market_date(self):
        rows = [dict(self.row, exchange="NMS")]
        rows += [dict(self.row, symbol=f"OTC{i}", exchange="PNK", regularMarketTime=1600000000)
                 for i in range(4)]
        result = scan(lambda e, o: {"total": len(rows), "quotes": rows}, lambda _: None, ["NMS"])
        self.assertEqual(result["quote_session"], "2026-12-03")
        self.assertEqual(result["session_count"], 1)

    def test_directional_order_and_conflict(self):
        bull = dict(self.row, symbol="UP", fiftyDayAverage=106, twoHundredDayAverage=100)
        bear = dict(self.row, symbol="DOWN", regularMarketChangePercent=-6,
                    fiftyDayAverage=80, twoHundredDayAverage=100, trailingPE=10, forwardPE=20)
        conflict = dict(bear, symbol="CONFLICT", regularMarketChangePercent=5)
        rows = [bull, bear, conflict]
        r = scan(lambda e, o: {"total": 3, "quotes": rows}, lambda _: None, ["NYQ"])
        self.assertEqual([c["symbol"] for c in r["candidates"]], ["DOWN", "UP"])
        self.assertEqual([c["rating"]["position"] for c in r["candidates"]], ["SELL", "BUY"])
        self.assertEqual(r["candidates"][0]["rating"]["strength"], 100)

    def test_optional_valuation_cannot_block_a_scanned_call(self):
        from ratings import proposal_rating
        call = evaluate(self.row)["rating"]
        self.assertEqual(proposal_rating({"market_rating": call}), call)

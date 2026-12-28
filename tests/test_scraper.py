import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).parents[1]))
import scraper

PAGE = """<title>Aluminium</title><h1>Aluminium (MAL3)</h1>
<div data-test="currency-in-label">Currency in <span>USD</span></div>
<div data-test="instrument-price-last">2,602.90</div>
<span data-test="instrument-price-change">-38.00</span>
<span data-test="instrument-price-change-percent">(<!-- -->-1.44<!-- -->%)</span>
<time data-test="trading-time-label" datetime="2026-12-24T18:26:50.000Z">24/12</time>"""


class ScraperTest(unittest.TestCase):
    def test_parse(self):
        self.assertEqual(scraper.parse_page(PAGE, "MAL3"), {
            "price": 2602.9, "change": -38.0, "change_percent": -1.44,
            "currency": "USD", "market_time": "2026-12-24T18:26:50.000Z"})

    def test_positive_change(self):
        page = PAGE.replace("-38.00", "+10.00").replace("-1.44", "+0.21")
        quote = scraper.parse_page(page, "MAL3")
        self.assertEqual((quote["change"], quote["change_percent"]), (10.0, 0.21))

    def test_wrong_or_blocked_page_is_rejected(self):
        for page in (PAGE, "<title>Just a moment...</title>"):
            with self.assertRaises(ValueError):
                scraper.parse_page(page, "DPVc1")

    def test_history_and_excel(self):
        quote = scraper.parse_page(PAGE, "MAL3")
        data = scraper.update({"history": []}, {"aluminium": quote}, {}, "2026-12-28T10:00:00Z")
        scraper.update(data, {"aluminium": {**quote, "price": 2700.0}}, {}, "2026-12-28T20:00:00Z")
        self.assertEqual([r["price"] for r in data["history"]], [2700.0])
        scraper.update(data, {}, {"aluminium": "blocked"}, "2026-12-29T20:00:00Z")
        self.assertEqual(len(data["history"]), 1)
        self.assertEqual(data["errors"], {"aluminium": "blocked"})
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "prices.xlsx"
            scraper.write_excel(data, path)
            sheet = load_workbook(path).active
            self.assertEqual((sheet["B2"].value, sheet["D2"].value), ("Aluminium", 2700))


if __name__ == "__main__":
    unittest.main()

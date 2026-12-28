"""Fetch aluminium and PVC prices from Investing.com and build the site data.

python scraper.py               fetch prices, update prices.json and prices.xlsx
python scraper.py --build-only  rebuild prices.xlsx from prices.json, no fetching
"""
import json
import sys
from datetime import datetime, timezone
from pathlib import Path

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

SITE = Path(__file__).parent / "site"
DATA_FILE = SITE / "prices.json"
EXCEL_FILE = SITE / "prices.xlsx"

MATERIALS = {
    "aluminium": {
        "name": "Aluminium",
        "symbol": "MAL3",
        "url": "https://www.investing.com/commodities/aluminum",
    },
    "pvc": {
        "name": "Polyvinyl Chloride Futures",
        "symbol": "DPVc1",
        "url": "https://www.investing.com/commodities/pvc-com-futures",
    },
}


def now_utc():
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def to_number(text):
    return float(text.strip("()% \n").replace(",", "").replace("+", ""))


def parse_page(html, symbol):
    """Extract the quote from an Investing.com instrument page."""
    soup = BeautifulSoup(html, "html.parser")

    def text(name):
        node = soup.select_one(f'[data-test="{name}"]')
        if node is None:
            title = soup.title.get_text(strip=True) if soup.title else "no title"
            raise ValueError(f"'{name}' not found on page (title: {title})")
        return node.get_text(" ", strip=True)

    heading = soup.h1.get_text(strip=True) if soup.h1 else ""
    if symbol not in heading:
        title = soup.title.get_text(strip=True) if soup.title else "no title"
        raise ValueError(f"expected {symbol}, got heading '{heading}' (title: {title})")

    price = to_number(text("instrument-price-last"))
    if price <= 0:
        raise ValueError(f"invalid price {price}")
    market_time = soup.select_one('time[data-test="trading-time-label"]')
    return {
        "price": price,
        "change": to_number(text("instrument-price-change")),
        "change_percent": to_number(text("instrument-price-change-percent")),
        "currency": text("currency-in-label").split()[-1],
        "market_time": market_time.get("datetime") if market_time else None,
    }


def fetch_all():
    """Open each page with Selenium. Returns (quotes, errors) keyed by material."""
    from selenium import webdriver
    from selenium.common.exceptions import TimeoutException
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.support.ui import WebDriverWait

    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    options.add_argument("--window-size=1400,1000")
    options.page_load_strategy = "eager"

    quotes, errors = {}, {}
    driver = webdriver.Chrome(options=options)
    try:
        driver.set_page_load_timeout(60)
        for key, material in MATERIALS.items():
            try:
                driver.get(material["url"])
                try:
                    WebDriverWait(driver, 30).until(
                        EC.presence_of_element_located(
                            (By.CSS_SELECTOR, '[data-test="instrument-price-last"]')
                        )
                    )
                except TimeoutException:
                    pass  # parse_page reports what the page showed instead
                status = driver.execute_script(
                    "return performance.getEntriesByType('navigation')[0]?.responseStatus"
                )
                if status and status >= 400:
                    raise RuntimeError(f"Investing.com refused the request (HTTP {status}).")
                if not driver.title:
                    raise RuntimeError(f"Investing.com returned an empty page (HTTP {status}).")
                quotes[key] = parse_page(driver.page_source, material["symbol"])
            except Exception as error:
                errors[key] = (str(error).splitlines() or [repr(error)])[0][:300]
    finally:
        driver.quit()
    return quotes, errors


def update(data, quotes, errors, fetched_at):
    """Merge new quotes: one row per material per UTC day, the latest fetch wins."""
    day = fetched_at[:10]
    for key, quote in quotes.items():
        data["history"] = [
            row for row in data["history"]
            if not (row["material"] == key and row["date"] == day)
        ]
        data["history"].append(
            {"date": day, "material": key, "fetched_at": fetched_at, **quote}
        )
    data["history"].sort(key=lambda row: (row["date"], row["material"]))
    data["materials"] = MATERIALS
    data["last_attempt"] = fetched_at
    data["errors"] = errors
    return data


def write_excel(data, path=EXCEL_FILE):
    book = Workbook()
    sheet = book.active
    sheet.title = "Prices"
    sheet.append(["Date", "Material", "Symbol", "Price", "Currency", "Change",
                  "Change %", "Market time (UTC)", "Fetched at (UTC)", "Source"])

    def as_datetime(value):
        if not value:
            return None
        parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
        return parsed.replace(tzinfo=None, microsecond=0)

    for row in reversed(data["history"]):
        material = MATERIALS[row["material"]]
        sheet.append([
            datetime.fromisoformat(row["date"]), material["name"], material["symbol"],
            row["price"], row["currency"], row["change"], row["change_percent"] / 100,
            as_datetime(row["market_time"]), as_datetime(row["fetched_at"]), material["url"],
        ])
    formats = {1: "yyyy-mm-dd", 4: "#,##0.00", 6: "+#,##0.00;-#,##0.00;0.00",
               7: "+0.00%;-0.00%;0.00%", 8: "yyyy-mm-dd hh:mm", 9: "yyyy-mm-dd hh:mm"}
    for column, number_format in formats.items():
        for (cell,) in sheet.iter_rows(min_row=2, min_col=column, max_col=column):
            cell.number_format = number_format
    for index, width in enumerate([12, 28, 10, 12, 10, 11, 11, 19, 19, 56], 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    book.save(path)


def main():
    data = {"history": []}
    if DATA_FILE.exists():
        data = json.loads(DATA_FILE.read_text(encoding="utf-8"))

    errors = {}
    if "--build-only" not in sys.argv:
        try:
            quotes, errors = fetch_all()
        except Exception as error:  # the browser itself did not start
            message = (str(error).splitlines() or [repr(error)])[0][:300]
            quotes, errors = {}, {key: message for key in MATERIALS}
        update(data, quotes, errors, now_utc())
        DATA_FILE.write_text(json.dumps(data, indent=2) + "\n", encoding="utf-8")
        for key, quote in quotes.items():
            print(f"{key}: {quote['price']} {quote['currency']}")
        for key, message in errors.items():
            print(f"{key}: FAILED - {message}", file=sys.stderr)
    write_excel(data)
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())

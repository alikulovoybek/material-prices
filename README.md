# Material prices

A single web page that tracks the daily prices of two materials from Investing.com:

- [Aluminium (MAL3)](https://www.investing.com/commodities/aluminum)
- [Polyvinyl Chloride Futures (DPVc1)](https://www.investing.com/commodities/pvc-com-futures)

It shows the current price, the last fetch time and the daily history. **Download as Excel** saves the full history as an `.xlsx` file.

## How it works

1. GitHub Actions runs `scraper.py` every day at 20:17 UTC.
2. Selenium opens both pages in headless Chrome and reads the quotes.
3. The result is saved to `site/prices.json`, one row per material per day, and `site/prices.xlsx` is built from it.
4. The `site` folder is deployed to GitHub Pages.

If a fetch fails, the last saved price stays on the page with the error next to it, and the workflow run is marked as failed.

## Deploy

1. Push this repository to GitHub, with `main` as the default branch.
2. In **Settings > Pages**, set **Source** to **GitHub Actions**.
3. In **Actions**, open **Update prices and deploy** and select **Run workflow**.

## Run locally

Requires Python 3.10+ and Google Chrome.

```
pip install -r requirements.txt
python scraper.py
python -m http.server 8000 --directory site
```

Open http://localhost:8000. Run the tests with `python tests/test_scraper.py`.

## Known limits

- Investing.com has not updated DPVc1 since 7 March 2025. The page shows the market time and a warning for prices older than 10 days.
- Investing.com may refuse requests from cloud servers. The scraper does not try to get around this. If it happens, run `python scraper.py` on your own computer on a schedule, then commit and push `site/prices.json`; the push redeploys the site.
- The first row in `site/prices.json` was read from the two pages in a browser when the project was created. Later rows come from the scraper.

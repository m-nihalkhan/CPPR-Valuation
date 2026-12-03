# ETF Valuation Model – CPPR (ETFS Global Pure Play Copper Miners ETF)

This is a simplified multiples model covering all 50 CPPR holdings. It refreshes every weekday from Yahoo Finance and feeds a Lovable dashboard.

```
Yahoo Finance ──(yfinance, daily via GitHub Actions after the US close)──► refresh.py
                                                         ├─► CPPR_Valuation_Model.xlsx  (Data sheet → formulas → Dashboard)
                                                         └─► data/valuation.json        (read live by the Lovable website)
                                                                    │
                                              send_report.py ◄──────┘  emails summary + workbook at 8:00 Sydney (≈8:25 in summer)
```

## What's in the repo

| File | Purpose |
|---|---|
| `CPPR_Valuation_Model.xlsx` | The model. Sheets: Cover, Dashboard, Holdings, Data, Valuation, Copper Sensitivity, Copper Scenarios, Copper Beta, Copper History, Copper Returns (Lists is hidden) |
| `refresh.py` | Pulls Yahoo data, fills the Data sheet, and writes `data/valuation.json` |
| `copper.py` | Copper price from Google Finance; copper beta: weekly history, regression statistics and the Copper History / Returns sheets (called by `refresh.py`) |
| `send_report.py` | Builds the 8am HTML email (ETF summary, top 10, new results, upcoming reports) and attaches the workbook |
| `.github/workflows/daily-refresh.yml` | Runs `refresh.py` Mon–Fri at 8:20am Sydney in summer / 7:20am in winter (always after the US close), publishes the data, then sends the email. Monday's email = Friday's closes, Tuesday's = Monday's, … Friday's = Thursday's |
| `requirements.txt` | Python packages |

## Outputs per holding

Trailing / current / forward P/E, equity value, enterprise value, EV/EBITDA and A$ values (NAV has been removed). You also get ETF-level weighted (harmonic) multiples.

## Setup (about 10 minutes)

1. **Create a public GitHub repo**, e.g. `cppr-valuation`, and upload everything in this folder. That includes the `.github` folder; in the GitHub web uploader, drag the whole folder in.
2. **Run it once by hand.** Go to the **Actions** tab, click **Daily valuation refresh**, then **Run workflow**. After about 3–5 minutes the workbook and `data/valuation.json` are committed back with live data.
3. **Check the result.** Download the workbook and open **Dashboard**. Pick the ETF, then a company. Look at the **Data** sheet: the Status column flags any ticker that returned no data.
4. **Set up the 8am email** (optional – the refresh works without it). In the repo go to **Settings → Secrets and variables → Actions**:
   - *Secrets* tab → add `SMTP_USER` (your Gmail address), `SMTP_PASSWORD` (a Gmail **app password**: Google Account → Security → 2-Step Verification → App passwords) and `REPORT_TO` (recipients, comma-separated).
   - *Variables* tab → add `DASHBOARD_URL` (your published Lovable link) so the email links to it.
   - Test it: **Actions → Daily valuation refresh → Run workflow**, tick *Also send the email*. It sends immediately.
5. **Copy the JSON link** for Lovable:
   `https://raw.githubusercontent.com/<your-username>/cppr-valuation/main/data/valuation.json`

To run it on your own computer instead: `pip install -r requirements.txt`, then `python refresh.py`.

## How the automatic updates work

- **Closing prices.** Each price is the official close of the latest *completed* session on that stock's home exchange: the ASX for BHP, the TSX for Hudbay, the LSE for Anglo American, NYSE for Freeport, and so on. `refresh.py` reads Yahoo's daily price history and drops today's bar if that exchange is still trading, so a mid-session price is never used. The close date and exchange are saved for every holding (Data sheet, Dashboard, JSON and email).
- **Timing.** The US and Canadian markets close at 8:00am Sydney time from November to early March (6–7am the rest of the year). So GitHub runs the refresh at 21:20 UTC: 7:20am Sydney in winter and 8:20am in summer. The dashboard updates as soon as it finishes.
- **Email.** It goes out at 8:00am in winter (Apr–Oct). In summer (Nov–Mar) it goes out straight after the refresh, at about 8:25am. Sending at 8:00 sharp in summer would mean the US and Canadian holdings showed the close from a day earlier. GitHub's scheduler can occasionally start a few minutes late.
- **New financial statements.** Every run re-downloads each company's latest balance sheet, income statement and consensus estimates, so new results flow into the multiples the morning after Yahoo publishes them. You don't need a separate trigger. The script records each company's latest statement period end. When it moves forward, the company is flagged as **new results** in the JSON, the dashboard and the email. The email also lists companies due to report in the next 14 days. To pick up a big result immediately, use **Run workflow**.
- **Weekends and holidays.** Monday's run picks up Friday's closes; there is no Saturday email. On market holidays the prices simply don't change.
- **Keep-alive.** GitHub pauses scheduled workflows in repos with no activity for 60 days. The daily commit normally counts as activity, but if you see a "scheduled workflow disabled" banner, re-enable it in the Actions tab.

## Copper price sensitivity (what-if analysis)

- **Copper beta.** The **current copper price** comes from **Google Finance (COMEX: HGW00)**, read from the quote page each morning (Google has no data feed, so this is page-reading: Google's terms don't permit automated scraping and the page can change or be blocked). The code works out which trading day each Google figure ("Settlement price", "Previous close") refers to and uses the one for the **same trading day as the stock closes**, e.g. Friday's settlement in Monday's email. If only an older figure is available it is used and labelled with its real date. Exchange holidays are not modelled. If Google fails, the last good Google price is reused and flagged **stale** in the email. The betas are measured against **LME copper** (the global benchmark): Bloomberg LMCADY weekly closes from `Weekly_Copper_prices.xlsx` in the repo (re-export from Bloomberg and re-upload whenever you like), extended automatically with LME cash-settlement prices from Westmetall for any weeks after the file ends. If neither is available, COMEX futures (Yahoo `HG=F`) are used and the email says so. Each morning `copper.py` takes three years of weekly (Friday) closes for every holding and for LME copper (US$/t), and regresses each stock's weekly return on copper's weekly return (156 weeks, ordinary least squares). **Horizon:** the beta is the estimated share-price move in the same week as a copper move. Stock returns are in each stock's own currency and dividend-adjusted, so exchange-rate moves don't distort the copper beta. A beta needs at least 52 paired weeks. R² below 0.10 is flagged as weak.
- **Copper Beta sheet.** Beta, R², correlation, observations, standard error and 95% confidence interval for every holding, all as live Excel formulas (`SLOPE`, `RSQ`, `CORREL`, `TINV`) on the Copper Returns sheet. The Python calculation gives identical results (tested to 1e-11).
- **ETF copper beta.** The weight-averaged beta of holdings that have one. The rest are re-weighted, and the coverage is shown.
- **Copper Sensitivity sheet (what-if).** Type a copper price in the yellow cell. Each holding's estimated share-price move = beta × copper % change, and the sheet shows what-if price, market cap, EV, trailing / current / forward P/E, EV/EBITDA next to the actual figures, plus bear / base / bull cases for the ETF. The refresh never overwrites the yellow inputs. A 0% copper move reproduces the actual figures exactly.
- **Copper Charts sheet.** Rebuilt every morning: a copper price chart, copper vs a weighted index of the holdings (both rebased to 100), a bar chart of copper beta by holding, and a table with a 3-year **sparkline** of each holding's price plus 1-year and 3-year change. The raw weekly numbers stay on Copper History, because the beta formulas use them. (openpyxl can't write sparklines, so `copper.add_sparklines` adds them to the saved file after each refresh.)
- **Copper Scenarios sheet.** Estimated move for every holding and the ETF at copper moves from −30% to +30% (editable), colour-coded.
- **Email.** A copper section with the copper price and weekly change, ETF copper beta, bear / base / bull ETF scenarios (copper −20%, −10%, +10%, +20% from that morning's close) and the five most copper-sensitive holdings, plus a Cu β column in the holdings table for all holdings.
- **Limitations.** This is a market-price sensitivity based on historical co-movement, not a fundamental earnings model: EPS, EBITDA, net debt, FX and shares are this morning's figures (refreshed daily from the latest statements and Yahoo Finance) and the scenario changes only the copper price, so a higher what-if share price also raises the P/E. Betas change over time, and diversified or downstream companies (e.g. BHP, Aurubis) and explorers tend to have low R².

## Maintaining it

- **Holdings change** when the index rebalances. Update the Holdings sheet from the ETF Shares CPPR page using the "Full Holdings" table. Weights recalculate from the market values.
- **Adding another ETF:** add rows on Holdings with the new ETF code in column A. It appears in both dropdowns and in the JSON automatically.
- **Negative multiples:** a loss-making company's P/E (or EV/EBITDA) is shown as a red dash in the email and the model, and left out of the fund averages. It is re-checked every morning and comes back automatically once positive. In Excel the number is still in the cell (only the display changes).
- **Forward P/E workflow:** (1) calculate in the model (A$ price ÷ next-year consensus EPS in A$); (2) check against Yahoo's published forward P/E; (3) always use the simple mean of the two, however far apart (Yahoo's figure is itself averaged over 3 requests, because Yahoo can return different figures from one request to the next). If only one exists, that one is used (* = model only). All values are in A$; multiples are ratios, so currency doesn't change them.
- **Yahoo first:** trailing P/E and EV/EBITDA use the figure Yahoo Finance publishes on the stock's Statistics page whenever it exists; otherwise the model calculates it (marked * in the email). Exception: Yahoo's EV/EBITDA is only used when a company reports in the currency it trades in, because for cross-currency companies (e.g. US$ reporters listed in Canada, Australia or Hong Kong) Yahoo divides an EV in one currency by EBITDA in another. Current P/E is always calculated (Yahoo doesn't publish it).
- **Data checks (`validate` in refresh.py):** every morning Yahoo's published multiples are compared with the model's own calculation and flagged if more than 30% apart. Also flagged: single-analyst consensus, P/E above 100x, earnings forecast to change more than 4x, prices older than 7 days, statements older than 9 months. If Yahoo's share count covers only one listing (e.g. Hong Kong H shares), the company total is used for market cap and EV. Results: Data sheet (last column), Dashboard and a 'Data checks' section in the email.
- **Analyst counts:** the number of analysts behind current and next-year consensus EPS is on the Data sheet and the Dashboard.
- **Tickers marked "Check"** on Holdings column K are the ones most likely to need correcting if Yahoo returns nothing.

## Lovable prompt (paste this into Lovable)

> Build an internal "ETF Valuation Dashboard" web app. No login and no backend needed.
>
> **Data:** on load, fetch JSON from `https://raw.githubusercontent.com/<your-username>/cppr-valuation/main/data/valuation.json` and add a "Refresh" button that re-fetches. Shape:
> `{ updated: string, etfs: { [etfCode]: { summary: {...}, holdings: [ {...} ] } } }`.
> Summary fields: `holdings, with_data, loss_making, market_value_aud, pe_trailing_weighted, pe_trailing_coverage, pe_current_weighted, pe_current_coverage, pe_forward_weighted, pe_forward_coverage, ev_ebitda_weighted, ev_ebitda_coverage, p_nav_weighted, p_nav_coverage`.
> Holding fields: `company, ticker, country, weight, price, currency, equity_value_m, equity_value_aud_m, net_debt_m, minority_m, enterprise_value_m, enterprise_value_aud_m, ebitda_ttm_m, ev_ebitda, pe_trailing, pe_current, pe_forward, nav_per_share, p_nav, broker_nav, broker_nav_source, p_broker_nav, yahoo_pe, yahoo_forward_pe, yahoo_ev_ebitda, status, last_updated, statement_date, next_earnings_date, new_results, close_date, exchange`.
> Summary also has `new_results` (array of company names) and `upcoming_earnings` (array of `{company, date}`).
> Any metric can be a number (negative multiples mean the company is loss-making – show them in red, e.g. "-12.3x"), the string "NM" (zero denominator, rare), or null (no data). Show null as "n/a" in grey. The bar chart should skip negative, NM and null values.
>
> **Layout:**
> 1. Header: title, "Data as at {updated}", Refresh button. If `updated` is more than 30 hours old, show an amber "data may be stale" badge.
> 1b. An alert strip under the header when the selected ETF's `summary.new_results` is non-empty ("New results: …"), and a small "Reporting soon" list from `summary.upcoming_earnings`.
> 2. Two dropdowns side by side: **ETF** (keys of `etfs`), then **Company** (holdings of the selected ETF, sorted by weight, descending). Changing the ETF resets the company to the largest holding.
> 3. **Company panel** (cards): Price + currency, Weight, Equity value (local m and A$m), Enterprise value (local m and A$m), Trailing P/E, Current P/E, Forward P/E, EV/EBITDA, Book NAV/share, P/NAV, Broker NAV and P/Broker NAV (only if `broker_nav` is set, with the source as a tooltip). Below that, a small "Yahoo cross-check" row with Yahoo's own P/E, forward P/E and EV/EBITDA, plus the data status, closing price date and exchange (`close_date`, `exchange`), last-updated time, latest statement date and next earnings date. Show a "New results" badge when `new_results` is true.
> 4. **ETF summary** strip: number of holdings, holdings with data, loss-making count, fund value (A$), and weighted Trailing P/E, Current P/E, Forward P/E, EV/EBITDA and P/NAV, each with its coverage %.
> 5. **Holdings table** for the selected ETF: Company, Ticker, Country, Weight, Price (A$), Trailing P/E, Current P/E, Forward P/E, EV/EBITDA, P/NAV, Equity value (A$m). Sortable columns, a search box, and clicking a row selects that company in the dropdown.
> 6. A bar chart of Forward P/E by company (skip negative, NM and n/a values) for the selected ETF.
>
> **Currency:** show every price and value in Australian dollars (`price_aud`, `equity_value_aud_m`, `enterprise_value_aud_m`), prefixed `A$`. Show the local price only as small grey secondary text.
>
> **Formatting:** multiples as `12.3x`, money in millions with 1 decimal, weights as `%` with 1 decimal. Clean, professional finance styling, dark navy accents, responsive.

## Limitations (worth stating in the write-up)

- yfinance is an unofficial Yahoo wrapper for personal and educational use. It can rate-limit or return gaps, so failed tickers keep their last good data and are marked "Stale".
- Copper betas are historical estimates (3-year weekly regression); treat low-R² holdings with caution.
- Consensus estimates (current and forward P/E) are often missing for junior explorers, which is common in an equal-weight copper index.
- EV uses the latest balance sheet and trailing-12-month EBITDA.

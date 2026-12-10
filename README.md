# NSE three-statement model builder

Type an NSE ticker on the web page. Download a single-sheet Excel model of the
last five years, with the profit and loss, balance sheet and cash flow linked by
live formulas.

Live site: _add your Vercel URL here after the first deploy_

## What it does

- Pulls five annual years of income statement, balance sheet and cash flow.
- Writes all three statements onto one sheet, years running left to right, oldest first.
- Makes every total, subtotal, margin and ratio a live Excel formula. Values are never pasted in.
- Links profit after tax and depreciation on the cash flow back to the profit and loss by cell reference.
- Adds six check rows that turn green at zero and red otherwise.
- Formats in rupees crore, no decimals on accounting numbers, percentages to one decimal in italics.
- Calculates 50 ratios across growth, profitability, returns, DuPont, liquidity, leverage,
  working capital, cash flow quality and per share.

## Colour convention

The standard one used in financial models.

| Colour | Meaning |
|---|---|
| Blue | A figure taken straight from the data source. An input. |
| Black | Calculated inside this sheet by formula. |
| Blue-grey | A residual plug, derived from a source-reported subtotal. |
| Navy band | Statement heading. Light blue band is a subsection. |

## How the model is made to reconcile

Each statement is anchored to the subtotals the source states for itself. Those anchors sit
in their own block at the top of the sheet. Every "other" line is then a residual against
its anchor, written as a formula:

    Other current assets = reported Current Assets - cash - investments - receivables - inventory

This matters because a data feed reports more line items than any fixed list can name. If the
model summed only a named list, anything outside that list would vanish and the balance sheet
would never balance. Plugging against the source's own subtotal means nothing can go missing.

The check rows therefore test the source's internal consistency rather than the model's
arithmetic. They read zero whenever the source is coherent.

A large negative residual is a signal in itself. It usually means two of the source's labels
overlap, for example long term investments already counted inside another total. Inspect the
line before trusting the year.

## Stack

| Part | Choice | Why |
|---|---|---|
| Data | yfinance | Free, no key, returns 5 annual years for `.NS` tickers |
| Backend | Python serverless function on Vercel | Free tier, HTTPS, no server to run |
| Excel | openpyxl | Writes real Excel formulas into the cells |
| Front end | One HTML page, no framework | Loads fast, nothing to build |
| Cache | 24 hours per ticker in `/tmp` | Cuts upstream calls by over 90% |
| Abuse control | 10 requests per IP per hour, ticker regex | Cost control and input validation |

## Deploy

1. Create a GitHub repository and push this folder.

   ```bash
   git init
   git add .
   git commit -m "NSE three-statement model builder"
   git branch -M main
   git remote add origin https://github.com/YOURNAME/nse-model.git
   git push -u origin main
   ```

2. Go to vercel.com, sign in with GitHub, choose **Add New Project**, pick the repo.
3. Leave every build setting at its default. Vercel detects `index.html` as the site
   and `api/model.py` as a Python function. Press **Deploy**.
4. The first build takes 2 to 4 minutes, mostly installing pandas.
5. Open the URL and try `RELIANCE`.

### Link it from your personal site

```html
<a href="https://YOUR-PROJECT.vercel.app">NSE three-statement model builder</a>
```

To use your own domain, add it in Vercel under Project, Settings, Domains.

## Run it locally

```bash
pip install -r requirements.txt
python3 scripts/dev_server.py            # real data
python3 scripts/dev_server.py --mock     # invented data, no network needed
```

Then open http://localhost:8000

## Refresh the ticker list

`data/nse_symbols.json` ships with 338 large and mid cap symbols as a starter set.
The input box accepts any valid ticker, so an unlisted symbol still works. The list
only drives autocomplete.

To load the full NSE equity list of roughly 2,000 symbols, run this on your own
machine. NSE blocks datacenter IP ranges, so it will not work from CI.

```bash
python3 scripts/refresh_symbols.py
```

## Read the checks first

The six check rows sit below the cash flow. Every one should read zero, shown in green.

| Check | What a non-zero figure means |
|---|---|
| Balance sheet balances | Source assets do not equal source liabilities plus equity |
| Model total assets ties to source | A plug failed, which should never happen |
| Model total equity ties to source | A plug failed, which should never happen |
| Operating cash flow ties to source | The operating plug failed |
| Closing cash ties to source closing cash | The source's own cash flow does not add up |
| Closing cash ties to balance sheet cash | The source's cash flow and balance sheet disagree |

Checks two, three and four are structural. They cannot be non-zero unless there is a bug.
Checks one, five and six test the data feed. A non-zero figure there is the feed's problem,
and the model shows the size of the gap.

A non-zero figure is shown rather than hidden. Check the company filing before
relying on any number in the sheet.

## Known limits

- **Five annual years only.** The feed returns no more. Quarterly data is not wired up.
- **No standalone against consolidated switch.** The feed does not label which basis it
  returned. Building that toggle needs either a paid Indian API that exposes both, or an
  NSE iXBRL parser. See the roadmap.
- **Banks, insurers and NBFCs map poorly.** Those report on a different format. Treat
  those outputs with suspicion.
- **Ratios on banks and insurers are meaningless.** Inventory days, creditor days and
  capital employed do not apply to a lender. Ignore those rows for financials.
- **Cache and rate limit live in `/tmp`.** They reset when the serverless instance goes
  cold, so the rate limit is per instance rather than global. Move both to Vercel KV if
  the site gets real traffic.
- **Data licence.** Yahoo's terms do not clearly cover redistribution through a public
  service. For a free personal tool the risk is low. Switch to a paid Indian API before
  charging for this or putting it behind a brand.

## Roadmap

1. Standalone against consolidated, with a fallback to whichever the source has. Needs a
   new data source. This is the main reason to move off yfinance.
2. Quarterly statements alongside annual.
3. A second sheet with a simple forecast driven by growth and margin assumptions.
4. Vercel KV for a shared cache and a global rate limit.
5. Cloudflare Turnstile, if the rate limit alone stops holding.

## Security notes

- No database, no accounts, no file uploads, no cookies. Nothing to breach.
- Tickers are validated against `^[A-Z0-9&-]{1,20}$` before anything downstream sees them.
- A strict content security policy is set in `vercel.json`. The page carries no inline
  script and no inline style, and loads nothing from a third-party domain.
- No captcha. With a ticker regex and a rate limit in place, a captcha would add friction
  for every honest visitor and block little. Turnstile is the lighter option if one is
  needed later.

## Licence

MIT. See `LICENSE`.

## Disclaimer

This tool produces a working file from third-party data. It is not investment advice and
it is not a substitute for reading the company's own filing.

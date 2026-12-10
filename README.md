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
- Adds ten check rows that turn green at zero and red otherwise.
- Formats in rupees crore, no decimals on accounting numbers, percentages to one decimal in italics.
- Calculates 50 ratios across growth, profitability, returns, DuPont, liquidity, leverage,
  working capital, cash flow quality and per share.

## Colour convention

The standard one used in financial models.

Taken from the reference model pack.

| Element | Style |
|---|---|
| Section band | Fill `002060`, white bold text, carrying the period headers |
| Source input | Font `0000FF` |
| Calculated here | Font `000000` |
| Derived by difference | Fill `FCE4D6` |
| Commentary | Font `595959` |
| Accounting figures | `#,##0;(#,##0);-` so zero prints as a dash |
| Percentages | `0.0%`, italic |
| Multiples | `0.00"x"` |
| Periods | Real dates, 31 March, chained with `EOMONTH(prev,12)`, shown as `mmm-yy"A"` |

Column A is 6 wide, column B is 56, period columns are 10.63.

## How the model is made to reconcile

All three statements are anchored to the subtotals the source states for itself. Those anchors sit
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

`data/nse_symbols.json` holds all 2,429 symbols on the NSE EQ series, taken from the
exchange's own `EQUITY_L.csv` on 10 December 2026. The BE and BZ series are excluded.
The input box accepts any valid ticker regardless, so the list only drives autocomplete.

Symbols change. Tata Motors, for one, is now TMCV and TMPV after the demerger. Refresh
the list by running this on your own machine. NSE blocks datacenter IP ranges, so it
will not work from CI.

```bash
python3 scripts/refresh_symbols.py
```

## Read the checks first

The six check rows sit below the cash flow. Every one should read zero, shown in green.

| Check | What a non-zero figure means |
|---|---|
| EBITDA ties to source | Structural. A plug failed. |
| EBIT ties to source operating profit | The source's own EBITDA less depreciation misses its operating profit |
| Profit before tax ties to source | Structural |
| Profit after tax ties to source | Structural |
| Balance sheet balances | Source assets do not equal source liabilities plus equity |
| Model total assets ties to source | Structural |
| Model total equity ties to source | Structural |
| Operating cash flow ties to source | Structural |
| Closing cash ties to source closing cash | Structural |
| Closing cash ties to balance sheet cash | The source's cash flow and balance sheet disagree on what cash is |

Structural checks cannot be non-zero unless there is a bug in this repository. The rest
test the data feed, and a non-zero figure there is the feed's problem shown at full size.

### Why the profit and loss is anchored too

An earlier version derived the profit and loss by subtracting named line items instead of
anchoring to reported subtotals. On Indian Hotels it produced a profit after tax of 934
crore against the 1,908 crore the company reported, because the source's named cost lines
do not sum to its own operating profit. Tax expense matched to the rupee, which is what
gave the bug away. Every subtotal is now anchored, and four checks prove it.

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

## Is the output trustworthy

Trust it at the level it is built for, which is a reconciled first pass, not a
filing-grade diligence model.

**What is proven inside the file.** Every subtotal on all three statements ties to
the subtotal the source reports, and eleven check rows prove it. The cash flow is
also rebuilt from balance sheet movements alone, and that derived version must equal
the movement in cash, because the balance sheet balances. Check k7 is that identity.

**What is approximate.** The individual line items are Yahoo's normalisation of Ind AS
into a US-shaped template. Cost splits are indicative. Revenue can sit several percent
below the figure in the company's own release: on Indian Hotels FY25 the source says
8,041 crore against a reported headline of 8,565 crore. Residual lines are buckets,
not line items.

**What the derived cash flow adds.** Where the derived split differs from the reported
split, the sheet shows the gap by section instead of hiding it. Those differences are
currency translation, acquisitions, lease recognition and disposals netted inside
capex. A large gap is a signal that the section totals are not comparable with a peer.

**What would make it filing-grade.** Reading the company's own filings rather than a
normalised feed. That needs a licensed data source.

## The sector lens

The analysis reads the company's sector and industry from the data source and picks
a profile. The profile sets three things.

- **Which Altman variant to read.** The original Z is calibrated on listed
  manufacturers. Z double prime drops the sales term and suits services, hotels,
  utilities and emerging markets. For a lender neither applies and the sheet says so.
- **The flag thresholds.** Five times EBITDA is ordinary leverage for a utility and
  alarming for an IT services company. Thresholds sit in the sheet as blue input
  cells, so any of them can be overridden and every flag recalculates.
- **Which ratios carry meaning.** Inventory days are suppressed for a hotel group and
  for a bank. Capital employed, EV/EBITDA, inventory, creditor days and the current
  ratio are all marked not meaningful for a lender rather than printed as a number.

Profiles: lender, IT services, consumer and services, manufacturer, pharmaceutical,
utility and infrastructure, real estate developer, and a general fallback.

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

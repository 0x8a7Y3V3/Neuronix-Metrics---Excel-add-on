# Development

## Requirements

- Node.js 22 or newer
- Excel on the web, or Excel for Microsoft 365 on Windows or Mac, to try the add-in. The
  pane and the cell formulas share one runtime (the SharedRuntime 1.1 requirement), which
  older perpetual versions of Excel may not offer.

## Setup

```sh
npm ci
cp config/config.example.json config/config.local.json
```

Edit `config/config.local.json` with your own values. This file is gitignored and must
never be committed. A host that builds from environment variables can instead pass the
whole JSON in `NEURONIX_CONFIG_JSON`, or a file path in `NEURONIX_CONFIG`.

| Key | Meaning |
| --- | --- |
| `apiOrigin` | Origin of the REST API, for example `https://api.example.com` |
| `apiBasePath` | Path prefix of the API, default `/api/v1` |
| `authHeader` | Header that carries the key, default `Authorization` |
| `authScheme` | Word before the key, default `Bearer`; an empty string sends the bare key |
| `addinHost` | HTTPS origin the task pane is served from; use one no other site shares |
| `addinId` | A GUID that identifies the add-in; make one with `crypto.randomUUID()` |
| `supportUrl` | HTTPS page shown as the add-in's support link |
| `holdingsAnalysis` | `false` until Neuronix Metrics has a holdings endpoint; see Holdings below |
| `forbiddenStrings` | Extra strings the leak check must never find in tracked files, commits or builds |

## Commands

| Command | What it does |
| --- | --- |
| `npm run typecheck` | Type-check the code |
| `npm test` | Run the unit tests |
| `npm run build` | Build `dist/` from your local config, then leak-check it |
| `npm run build:example` | Build `dist/` from the example config |
| `npm run validate:manifest` | Check `dist/manifest.xml` with Microsoft's online validator |
| `npm run test:e2e` | Run the pane in Chromium against the fake Excel and a made-up API (build first) |
| `npm start` | Build for the dev server and serve it over HTTPS on this machine |
| `npm run check:leaks` | Run the leak check on the working tree |
| `npm run verify` | Typecheck, unit tests, leak check, example build and pane tests |

`npm ci` also points git at `.githooks`, so the leak check runs before each commit and
on each commit message.

## Trying it in Excel

`npm start` serves the pane from this machine with Microsoft's development certificate
(the first run asks to install it). Then sideload `dist/manifest.xml`:

- Excel on the web: Home, Add-ins, More Settings, Upload My Add-in.
- Excel on Windows: a shared folder catalog.
- Excel on Mac: copy the file into Excel's `wef` folder.

A hosted build works the same way with `npm run build`, serving `dist/` from `addinHost`.

## The API key

The pane keeps the key in Office's add-in storage on the device, or in the browser
storage of `addinHost` where Excel has no add-in storage. It is never written to the
workbook, a cell, a URL or a log. The storage is not encrypted and is shared by
everything served from the same origin, which is why `addinHost` must not be shared
with other sites. Disconnect deletes it.

The pane calls the API straight from the browser, so the API must allow `addinHost`
through CORS, allow the key header, and expose its units headers. `e2e/stub-api.ts`
shows the headers the tests expect.

## Cell formulas

The formulas match the Google Sheets add-on's:

| Formula | Gives |
| --- | --- |
| `=NEURONIX.GET(ticker, field, [dataset])` | One value. `ticker` may be a range of up to 50 tickers, giving one value each; a cell that fails shows `#N/A: reason`. Without a dataset, price fields (`price`, `currency`, `observed_at`...) come from the quote and others from ratios. Only one-row datasets work here. |
| `=NEURONIX.TABLE(ticker, dataset, [option1..4])` | A whole dataset for one ticker, header first, as a dynamic array. The options follow the order the pane shows them, for example `"quarterly"` for financials. |
| `=NEURONIX.HISTORY(ticker, [start], [end])` | Daily prices, both days included; dates may be text or date cells. A year back by default. |

A field matches a header exactly, then ignoring case, then by the last part of a dotted
name when only one column ends that way, so `score` finds `company.current.score`.

The formulas run in the same page as the pane (Excel's shared runtime), so they read the
same stored key. Each ticker, dataset and set of options sent to the API is fetched once
and reused for the dataset's cache time (five minutes for quotes, an hour for history,
news and sentiment, six hours for the rest), and all requests share the pane's pacing. A
sheet of formulas still costs units for every distinct ticker and dataset it asks for.

## Shared with the Google Sheets add-on

`src/core/datasets.ts`, `shapes.ts`, `flatten.ts`, `options.ts`, `tickers.ts`,
`holdings.ts`, `types.ts` and the helpers in `fields.ts` are copies of the Sheets
add-on's core, and `test/shared` holds copies of its tests. Change both repositories
together so the two add-ons keep the same paths, unit costs, tables and field names.

## Holdings (coming soon)

The pane's Holdings section reads a selected range whose first row is a header and turns
it into the payload a future Neuronix holdings endpoint will take. The Google Sheets
add-on reads the same format, so both send the same thing.

- Columns, matched ignoring case, spaces, dashes and underscores: `Ticker` (or `Symbol`);
  `Quantity` (`Shares`, `Qty`) or `Weight` (`Weight %`, `Allocation`, `Pct`); optional
  `Cost basis` (`Cost`, `Avg cost`), `Currency` and `Account` (`Portfolio`). "Insert
  headers" writes them at the selected cell.
- Weights are fractions, 0 to 1. A whole weight column is read as percents when its
  header has `%` or any value in it is over 1.
- Blank rows are skipped quietly. Other skipped rows, short positions, rows added
  together (the same ticker twice in an account, cost basis averaged by quantity) and
  weights that do not add up to 100% give a note with the row number in the selection,
  the header being row 1. A selection with no ticker column, no quantity or weight
  column, no holdings or over 2,000 rows is refused with a message.

```json
{
  "schema_version": 1,
  "source": "excel",
  "as_of": "2026-12-03T12:00:00.000Z",
  "holdings": [{ "ticker": "AAPL", "quantity": 10, "cost_basis": 150.5, "currency": "USD", "account": "IRA" }],
  "warnings": [{ "row": 4, "message": "\"BAD TICKER\" is not a ticker; row skipped." }]
}
```

Reading holdings makes no API call. To connect analysis later, implement
`PaneHoldingsAnalyzer` (`src/core/holdings-pane.ts`) against the new endpoint, use it in
place of `comingSoonAnalyzer` in `src/taskpane/main.ts`, and build with `"holdingsAnalysis": true`.
Analyze turns on only when the flag is on, the analyzer is available, a key is connected
and at least one holding was read.

## The leak check

`scripts/check-leaks.mjs` fails on private IP addresses, host names that look internal,
mentions of non-production environments, secret-looking values, personal email
addresses, machine paths, and anything on your local `forbiddenStrings` list. It prints
the rule and line, never the matched text. In CI it also checks the commit messages and
commit identities in a pull request. After every build it scans `dist/` too.

The local development address may appear only in `scripts/lib/dev-host.mjs`.

Commits use a GitHub no-reply identity. Commit messages, branch names, pull request
text and issues are public too, so keep them free of internal details.

## How the code is organised

- `src/core` plans imports, estimates cost, calls the API with pacing and retries, and
  shapes answers into tables. It has no Excel or DOM calls, so it is tested in Node.
- `src/excel/workbook.ts` writes tables, refreshes them in place and stores import
  records in the workbook settings, using ExcelApi 1.4 calls only.
- `test/fakes/fake-excel.ts` mimics those Excel calls in memory, including the rule that
  a property must be loaded and synced before it is read.
- Text from the API is written so Excel never reads it as a formula.

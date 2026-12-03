# Neuronix Metrics for Excel

An Excel add-in that brings Neuronix Metrics data into a workbook as real Excel tables,
with the cost of an import shown before it runs.

**Status:** work in progress. Version 1 targets stock data through the public
Neuronix Metrics REST API, using each analyst's own API key.

## What it does

- Opens as a task pane from a Neuronix button on the Home tab.
- Imports a dataset for a list of tickers, typed or taken from selected cells, into an
  Excel table at the selected cell: quotes, price history, company overview, ratios,
  financials (annual or quarterly), valuation and valuation v2 models, score, price and
  fundamental forecasts, news, sentiment and research. Each dataset shows its own
  options, such as dates, periods or which part of the answer to show.
- Has cell formulas: `=NEURONIX.GET("AAPL","pe_ratio")` for one value (or a range of
  tickers for one value each), `=NEURONIX.TABLE("AAPL","financials","quarterly")` for a
  whole dataset and `=NEURONIX.HISTORY("AAPL","2026-01-01","2026-06-30")` for prices.
- Shows an estimate of the API units an import will use before you run it.
- Gives every ticker its own status (ok, not found, error), so one bad ticker does not
  fail an import. Tables start with the same `ticker` and `status` columns as the Sheets
  add-on; a data field with either name is written as `data.ticker` or `data.status`.
- Refreshes an imported table in place, keeping its name so formulas that use it keep
  working, and asks before it overwrites any cell.
- Keeps your API key on your own device, never in the workbook.
- Uses the same datasets, tables and formulas as the Google Sheets add-on, so a sheet and
  a workbook show the same numbers under the same headers.
- Holdings (coming soon): reads a selected range of holdings, checks it and shows exactly
  what would be sent for analysis. Neuronix Metrics has no holdings analysis yet, so
  nothing is sent and the Analyze button stays off.

## Repository layout

| Path | Purpose |
| --- | --- |
| `src/core` | Logic with no Excel or browser calls: planning, cost, API client, table shaping |
| `src/excel` | The thin layer that talks to Excel through Office.js, and the key store |
| `src/functions` | The `=NEURONIX.GET` cell formula and its shared cache |
| `src/taskpane` | The task pane's script and styles |
| `src/taskpane.html` | The task pane page, which also hosts the cell formulas |
| `public/functions.json` | The cell formula's description for Excel |
| `manifest.template.xml` | The add-in manifest, with placeholders filled at build time |
| `test` | Unit tests, including an in-memory fake of the Excel calls the add-in uses |
| `e2e` | Browser tests of the built pane against the fake Excel and a made-up API |
| `scripts` | Build, dev server and the leak check |
| `config` | An example config; your real config stays local and is gitignored |

## Getting started

See [docs/DEVELOPMENT.md](docs/DEVELOPMENT.md).

## Safety

This repository is public. It contains code only: no host names, addresses, keys,
real API responses or internal details. Anything specific to a deployment is read at
build time from a local, gitignored config. A leak check runs before every commit, in
CI, and on every built bundle.

## License

[MIT](LICENSE).

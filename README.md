# Neuronix Metrics for Excel

An Excel add-in that brings Neuronix Metrics data into a workbook as real Excel tables,
with the cost of an import shown before it runs.

**Status:** work in progress. Version 1 targets stock data through the public
Neuronix Metrics REST API, using each analyst's own API key.

## What it does

- Opens as a task pane from a Neuronix button on the Home tab.
- Imports a dataset for a list of tickers, typed or taken from selected cells, into an
  Excel table at the selected cell.
- Shows an estimate of the API units an import will use before you run it.
- Gives every ticker its own Status, so one bad ticker does not fail an import.
- Refreshes an imported table in place, keeping its name so formulas that use it keep
  working, and asks before it overwrites any cell.
- Keeps your API key on your own device, never in the workbook.

## Repository layout

| Path | Purpose |
| --- | --- |
| `src/core` | Logic with no Excel or browser calls: planning, cost, API client, table shaping |
| `src/excel` | The thin layer that talks to Excel through Office.js, and the key store |
| `src/taskpane` | The task pane's script and styles |
| `src/*.html` | The task pane page and the ribbon command page |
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

No license has been chosen yet.

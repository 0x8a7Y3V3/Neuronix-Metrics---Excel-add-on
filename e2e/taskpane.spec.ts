/**
 * Drives the real built task pane in Chromium. Excel is the in-memory fake,
 * the API is a made-up stub, and nothing reaches the network.
 */
import { build } from "esbuild";
import { existsSync, readFileSync } from "node:fs";
import { extname, join, normalize } from "node:path";
import { expect, test, type Page } from "@playwright/test";
import { API_ORIGIN, createStubApi, PANE_ORIGIN, TEST_KEY } from "./stub-api";

const DIST = "dist";
const TYPES: Record<string, string> = {
  ".html": "text/html",
  ".js": "text/javascript",
  ".css": "text/css",
  ".png": "image/png",
  ".xml": "application/xml",
};

let fakeOffice = "";

test.beforeAll(async () => {
  if (!existsSync(join(DIST, "taskpane.html"))) {
    throw new Error("Build first: npm run build:example");
  }
  const out = await build({ entryPoints: ["e2e/fake-office.ts"], bundle: true, write: false, format: "iife", target: "es2020" });
  fakeOffice = out.outputFiles[0]!.text;
});

async function openPane(page: Page) {
  const api = createStubApi();
  // Hermetic: anything not routed below is refused.
  await page.context().route("**/*", (route) => route.abort());
  await page.context().route("https://appsforoffice.microsoft.com/**", (route) =>
    route.fulfill({ status: 200, contentType: "text/javascript", body: fakeOffice }),
  );
  await page.context().route(`${PANE_ORIGIN}/**`, (route) => {
    const path = normalize(new URL(route.request().url()).pathname).replace(/^\/+/, "");
    const file = join(DIST, path);
    if (!file.startsWith(DIST) || !existsSync(file)) return route.fulfill({ status: 404 });
    return route.fulfill({ status: 200, contentType: TYPES[extname(file)] ?? "application/octet-stream", body: readFileSync(file) });
  });
  await page.context().route(`${API_ORIGIN}/**`, api.handler);
  await page.goto(`${PANE_ORIGIN}/taskpane.html`);
  await expect(page.locator("body")).toHaveAttribute("data-ready", "true");
  return api;
}

const fake = <T>(page: Page, fn: string) => page.evaluate(fn) as Promise<T>;

test("connect, see the cost, import, confirm, refresh and disconnect", async ({ page }) => {
  const api = await openPane(page);
  const status = page.locator("#status");

  // Connect: the key is tested, then kept in add-in storage only.
  await page.fill("#api-key", TEST_KEY);
  await page.click("#connect-btn");
  await expect(status).toHaveText("Connected. The key is saved on this device.");
  await expect(page.locator("#key-mask")).toHaveText("••••-key");
  expect(await fake<string>(page, `__storage.get("neuronix.apiKey")`)).toBe(TEST_KEY);

  // The cost shows before anything runs.
  await page.fill("#tickers", "aapl, ZZZZ, msft, aapl");
  await expect(page.locator("#estimate")).toHaveText("3 tickers: up to 6 units, 9,999 left.");

  // Import at B2: note in B2, table below it, the bad ticker on its own row.
  await page.evaluate(`__fake.selection = "B2"`);
  await page.click("#import-btn");
  await expect(status).toContainText("Imported into NX_Ratios_1: 2 ok, 1 with errors");
  await expect(status).toContainText("Used 4 units. 9,995 left.");
  const table = await fake<{ address: string; headers: string[]; rows: unknown[][] }>(page, `__fake.dumpTable("NX_Ratios_1")`);
  expect(table.address).toBe("B3:G6");
  // The same headers as the Google Sheets add-on; the answer's own ticker field is data.ticker.
  expect(table.headers).toEqual(["ticker", "status", "data.ticker", "currency", "pe_ratio", "gross_margin"]);
  expect(table.rows.map((r) => r.slice(0, 5))).toEqual([
    ["AAPL", "ok", "AAPL", "USD", 28.1],
    ["ZZZZ", "not found: Unknown ticker.", "", "", ""],
    ["MSFT", "ok", "MSFT", "USD", 33.4],
  ]);
  expect(await fake<string>(page, `__fake.cell("B2").value`)).toMatch(/^Neuronix Metrics · Ratios · fetched /);
  expect(await fake<string>(page, `String(__fake.settings.get("neuronix.imports"))`)).not.toContain(TEST_KEY);
  await expect(page.locator("#import-list li")).toHaveCount(1);
  await page.screenshot({ path: "test-results/taskpane-after-import.png", fullPage: true });

  // A second import over data asks first; Cancel leaves the cell alone.
  await page.evaluate(`__fake.setCell("H3", "keep me"); __fake.selection = "H1"`);
  await page.click("#import-btn");
  await expect(page.locator("#confirm")).toBeVisible();
  await expect(page.locator("#confirm-text")).toContainText("H1:M5");
  await page.screenshot({ path: "test-results/taskpane-confirm.png", fullPage: true });
  await page.click("#confirm-no");
  await expect(status).toHaveText("Nothing was changed.");
  expect(await fake<string>(page, `__fake.cell("H3").value`)).toBe("keep me");

  // Refresh re-runs the saved import into the same table.
  await page.click("button[aria-label='Refresh NX_Ratios_1']");
  await expect(status).toContainText("Refreshed NX_Ratios_1: 2 ok, 1 with errors");
  expect((await fake<{ address: string }>(page, `__fake.dumpTable("NX_Ratios_1")`)).address).toBe("B3:G6");

  // Every API call carried the key in the header, never in the URL.
  expect(api.seen.every((c) => c.auth === `Bearer ${TEST_KEY}` && !c.path.includes(TEST_KEY))).toBe(true);
  expect(await fake<string[]>(page, `__fake.formulas()`)).toEqual([]);

  await page.click("#disconnect");
  await expect(status).toHaveText("Disconnected. The key was removed from this device.");
  expect(await fake<string | null>(page, `__storage.get("neuronix.apiKey") ?? null`)).toBeNull();
  await expect(page.locator("#connect-form")).toBeVisible();
});

test("price history over a date range, and cell formulas", async ({ page }) => {
  const api = await openPane(page);
  const status = page.locator("#status");
  await page.fill("#api-key", TEST_KEY);
  await page.click("#connect-btn");
  await expect(status).toHaveText("Connected. The key is saved on this device.");
  await expect(page.locator("#formulas")).toBeVisible();

  // Price history shows date fields; a backwards range is refused before any call.
  await page.selectOption("#dataset", "history");
  await expect(page.locator("#options")).toBeVisible();
  await page.fill("#tickers", "AAPL MSFT");
  await page.fill("#opt-start", "2026-02-01");
  await page.fill("#opt-end", "2026-01-01");
  await expect(page.locator("#estimate")).toHaveText("Price history: the start date must be before the end date.");
  await expect(page.locator("#import-btn")).toBeDisabled();

  await page.fill("#opt-start", "2026-01-01");
  await page.fill("#opt-end", "2026-01-05");
  await page.click("#import-btn");
  await expect(status).toContainText("Imported into NX_Pricehistory_1: 2 ok.");
  const t = await fake<{ headers: string[]; rows: unknown[][] }>(page, `__fake.dumpTable("NX_Pricehistory_1")`);
  expect(t.headers.slice(0, 4)).toEqual(["ticker", "status", "date", "open"]);
  expect(t.rows).toHaveLength(10); // 5 days, end day included, for 2 tickers
  expect(await fake<string>(page, `__fake.cell("A1").value`)).toContain("Price history · from 2026-01-01, to 2026-01-05");
  expect(api.seen.find((c) => c.path === "/api/v1/market/history/")?.query).toBe("?ticker=AAPL&start=2026-01-01&end=2026-01-06");
  await expect(page.locator("#import-list .meta")).toContainText("from 2026-01-01, to 2026-01-05");
  await page.screenshot({ path: "test-results/taskpane-history.png", fullPage: true });

  // Financials take a period view: quarterly gives one row per quarter.
  await page.selectOption("#dataset", "financials");
  await expect(page.locator("#opt-period")).toHaveValue("annual");
  await page.selectOption("#opt-period", "quarterly");
  await page.fill("#tickers", "AAPL");
  await expect(page.locator("#estimate")).toHaveText(/^1 ticker: up to 3 units/);
  await page.evaluate(`__fake.selection = "K1"`);
  await page.click("#import-btn");
  await expect(status).toContainText("Imported into NX_Financials_1: 1 ok.");
  const fin = await fake<{ headers: string[]; rows: unknown[][] }>(page, `__fake.dumpTable("NX_Financials_1")`);
  expect(fin.headers).toEqual(["ticker", "status", "period_end", "fiscal_year", "fiscal_period", "revenue"]);
  expect(fin.rows.map((r) => r[5])).toEqual([120, 100]);
  await page.screenshot({ path: "test-results/taskpane-financials.png", fullPage: true });

  // The formulas read the saved key and share answers between cells.
  const call = (fn: string, args: string) =>
    fake<unknown>(page, `__functions.get("${fn}")(${args}).catch((e) => "error " + e.code + " " + e.message)`);
  expect(await call("GET", `"AAPL", "pe_ratio"`)).toEqual([[28.1]]);
  expect(await call("GET", `[["aapl"], ["MSFT"], ["ZZZZ"]], "gross_margin"`)).toEqual([[0.5], [0.5], ["#N/A: not found: Unknown ticker."]]);
  expect(await call("GET", `"AAPL", "price"`)).toEqual([[231.5]]);
  expect(await call("GET", `"ZZZZ", "pe_ratio"`)).toBe("error #N/A not found: Unknown ticker.");
  expect(api.seen.filter((c) => c.path === "/api/v1/companies/AAPL/ratios/")).toHaveLength(1);
  expect(await call("TABLE", `"AAPL", "financials", "quarterly"`)).toEqual([
    ["period_end", "fiscal_year", "fiscal_period", "revenue"],
    ["2025-12-27", 2026, "Q1", 120],
    ["2025-09-27", 2025, "Q4", 100],
  ]);
  expect(await call("HISTORY", `"AAPL", "2026-01-01", "2026-01-02"`)).toEqual([
    ["date", "open", "high", "low", "close", "adjusted_close", "volume"],
    ["2026-01-01", 10, 11, 9, 10.5, 10.5, 1000],
    ["2026-01-02", 10, 11, 9, 10.5, 10.5, 1000],
  ]);

  await page.click("#disconnect");
  expect(await call("GET", `"AAPL", "pe_ratio"`)).toBe("error #N/A Connect your API key in the Neuronix Metrics pane.");
});

test("a rejected key is not saved", async ({ page }) => {
  await openPane(page);
  await page.fill("#api-key", "wrong-key");
  await page.click("#connect-btn");
  await expect(page.locator("#status")).toHaveText("The API key was not accepted.");
  expect(await fake<number>(page, `__storage.size`)).toBe(0);
  await expect(page.locator("#import")).toBeHidden();
});

test("holdings are read and checked, but analysis is coming soon", async ({ page }) => {
  const api = await openPane(page);
  await expect(page.locator("#holdings .badge")).toHaveText("Coming soon");
  await expect(page.locator("#holdings-analyze")).toBeDisabled();

  // Insert headers at A1, then fill rows the way a person would.
  await page.click("#holdings-template");
  await expect(page.locator("#status")).toContainText("Headers inserted.");
  expect(await fake<string>(page, `__fake.cell("C1").value`)).toBe("Weight %");
  await page.evaluate(`
    __fake.setCell("A2", "aapl"); __fake.setCell("C2", 60);
    __fake.setCell("A3", "MSFT"); __fake.setCell("C3", 30);
    __fake.setCell("A4", "bad ticker!"); __fake.setCell("C4", 10);
    __fake.selection = "A1:F4";
  `);
  await page.click("#holdings-read");
  await expect(page.locator("#holdings-summary")).toHaveText("2 holdings, 2 tickers.");
  await expect(page.locator("#holdings-warnings li")).toHaveText([
    'Row 4: "bad ticker!" is not a ticker; row skipped.',
    "Weights add up to 90.0%, not 100%.",
  ]);
  const payload = JSON.parse((await page.locator("#holdings-json").textContent()) ?? "{}");
  expect(payload).toMatchObject({ schema_version: 1, source: "excel", holdings: [{ ticker: "AAPL", weight: 0.6 }, { ticker: "MSFT", weight: 0.3 }] });
  await page.locator("#holdings details summary").click();
  await page.screenshot({ path: "test-results/taskpane-holdings.png", fullPage: true });

  // Reading holdings stays in Excel: no API call, and Analyze stays off.
  await expect(page.locator("#holdings-analyze")).toBeDisabled();
  expect(api.seen).toHaveLength(0);
});

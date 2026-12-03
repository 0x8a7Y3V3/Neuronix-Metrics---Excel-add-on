import "./taskpane.css";
import { ApiError, NeuronixClient, type FetchLike } from "../core/client";
import { buildConfig } from "../core/config";
import { DATASETS, getDataset, type DatasetDef, type OptionDef, type Options } from "../core/datasets";
import { runImport, type ImportOutcome } from "../core/importer";
import { parseHoldings, summarizeHoldings, type HoldingsPayload } from "../core/holdings";
import { comingSoonAnalyzer, HOLDINGS_HEADERS, type PaneHoldingsAnalyzer } from "../core/holdings-pane";
import { describeOptions, initialOptions, normalizeOptions } from "../core/options";
import type { Cell } from "../core/types";
import { noRowsText, wantsAnnualFinancials } from "../core/messages";
import { CONNECTION_CHECK_PATH, describeCost, planImport, type ImportPlan } from "../core/plan";
import { shapeTable, sourceNote } from "../core/shape";
import { createKeyStore, maskKey, type KeyStore } from "../excel/keystore";
import type { ImportRecord } from "../excel/records";
import { Workbook, type WriteOutcome } from "../excel/workbook";
import { registerFunctions } from "../functions/register";
import { FormulaService } from "../functions/service";

const config = buildConfig();
const browserFetch: FetchLike = (url, init) => fetch(url, { ...init, credentials: "omit", cache: "no-store" });
const keyStore: KeyStore = createKeyStore();

// Cell formulas run in this same page (Excel's shared runtime), so they are
// registered at once, before the pane is shown, and read the same stored key.
const formulas = new FormulaService({
  getKey: () => keyStore.get(),
  makeClient: (key) => new NeuronixClient(config, key, { fetch: browserFetch }),
});
registerFunctions(formulas);

const $ = <T extends HTMLElement>(id: string) => {
  const el = document.getElementById(id);
  if (!el) throw new Error(`Missing #${id}`);
  return el as T;
};

const ui = {
  app: $("app"),
  connected: $("connected"),
  keyMask: $("key-mask"),
  disconnect: $<HTMLButtonElement>("disconnect"),
  connectForm: $<HTMLFormElement>("connect-form"),
  apiKey: $<HTMLInputElement>("api-key"),
  connectBtn: $<HTMLButtonElement>("connect-btn"),
  importSection: $("import"),
  dataset: $<HTMLSelectElement>("dataset"),
  tickers: $<HTMLTextAreaElement>("tickers"),
  options: $("options"),
  formulasSection: $("formulas"),
  useSelection: $<HTMLButtonElement>("use-selection"),
  estimate: $("estimate"),
  importBtn: $<HTMLButtonElement>("import-btn"),
  progress: $("progress"),
  progressBar: $<HTMLProgressElement>("progress-bar"),
  progressText: $("progress-text"),
  cancel: $<HTMLButtonElement>("cancel"),
  confirm: $("confirm"),
  confirmText: $("confirm-text"),
  confirmYes: $<HTMLButtonElement>("confirm-yes"),
  confirmNo: $<HTMLButtonElement>("confirm-no"),
  status: $("status"),
  importsSection: $("imports"),
  importList: $<HTMLUListElement>("import-list"),
  refreshAll: $<HTMLButtonElement>("refresh-all"),
  holdingsTemplate: $<HTMLButtonElement>("holdings-template"),
  holdingsRead: $<HTMLButtonElement>("holdings-read"),
  holdingsResult: $("holdings-result"),
  holdingsSummary: $("holdings-summary"),
  holdingsWarnings: $<HTMLUListElement>("holdings-warnings"),
  holdingsJson: $("holdings-json"),
  holdingsAnalyze: $<HTMLButtonElement>("holdings-analyze"),
  holdingsHint: $("holdings-hint"),
};

/**
 * The holdings analyzer. Until Neuronix Metrics has a holdings endpoint this
 * is the coming-soon one; a build with "holdingsAnalysis": true will plug the
 * real one in here.
 */
const holdingsAnalyzer: PaneHoldingsAnalyzer = comingSoonAnalyzer;
let holdings: HoldingsPayload | undefined;

let workbook: Workbook;
let apiKey: string | null = null;
/** Last units-left figure the API reported in this session. */
let unitsLeft: number | undefined;
let busy = false;
let controller: AbortController | undefined;
/** Set by Cancel, so Refresh all stops after the current table. */
let cancelRequested = false;

function setStatus(text: string, kind: "ok" | "error" | "" = ""): void {
  ui.status.textContent = text;
  ui.status.className = kind;
}

function setBusy(on: boolean): void {
  busy = on;
  for (const b of [ui.importBtn, ui.useSelection, ui.refreshAll, ui.disconnect, ui.connectBtn, ui.holdingsTemplate, ui.holdingsRead]) {
    b.disabled = on;
  }
  ui.holdingsAnalyze.disabled = on || !canAnalyze();
  ui.importList.querySelectorAll("button").forEach((b) => (b.disabled = on));
  ui.app.setAttribute("aria-busy", String(on));
}

function client(): NeuronixClient {
  if (!apiKey) throw new Error("Connect an API key first.");
  return new NeuronixClient(config, apiKey, { fetch: browserFetch });
}

/** Shows an inline question; Office add-ins may not use window.confirm. */
function confirmInPane(message: string): Promise<boolean> {
  ui.confirmText.textContent = message;
  ui.confirm.hidden = false;
  ui.confirmYes.focus();
  return new Promise((resolve) => {
    const done = (answer: boolean) => {
      ui.confirm.hidden = true;
      ui.confirmYes.onclick = null;
      ui.confirmNo.onclick = null;
      resolve(answer);
    };
    ui.confirmYes.onclick = () => done(true);
    ui.confirmNo.onclick = () => done(false);
  });
}

function showConnected(): void {
  const connected = apiKey !== null;
  ui.connected.hidden = !connected;
  ui.connectForm.hidden = connected;
  ui.importSection.hidden = !connected;
  ui.formulasSection.hidden = !connected;
  if (apiKey) ui.keyMask.textContent = maskKey(apiKey);
  ui.holdingsAnalyze.disabled = busy || !canAnalyze();
  updateEstimate();
}

function currentDataset(): DatasetDef {
  return getDataset(ui.dataset.value || "ratios");
}

function optionInput(opt: OptionDef, value: string): HTMLInputElement | HTMLSelectElement {
  if (opt.kind === "choice") {
    const select = document.createElement("select");
    for (const c of opt.choices ?? []) select.add(new Option(c.label, c.value));
    select.value = value;
    return select;
  }
  const input = document.createElement("input");
  input.type = opt.kind === "date" ? "date" : "number";
  if (opt.kind === "int") {
    input.step = "1";
    if (opt.min !== undefined) input.min = String(opt.min);
    if (opt.max !== undefined) input.max = String(opt.max);
  }
  input.value = value;
  return input;
}

/** Shows the chosen dataset's options (dates, periods, views...) with their defaults. */
function renderOptions(): void {
  const ds = currentDataset();
  const initial = initialOptions(ds, Date.now());
  ui.options.hidden = ds.options.length === 0;
  ui.options.replaceChildren(
    ...ds.options.flatMap((opt) => {
      const label = document.createElement("label");
      label.htmlFor = `opt-${opt.id}`;
      label.textContent = opt.label;
      const input = optionInput(opt, initial[opt.id] ?? "");
      input.id = `opt-${opt.id}`;
      input.dataset.option = opt.id;
      input.addEventListener("input", updateEstimate);
      const nodes: HTMLElement[] = [label, input];
      if (opt.help) {
        const help = document.createElement("p");
        help.className = "hint";
        help.textContent = opt.help;
        nodes.push(help);
      }
      return nodes;
    }),
  );
}

function onDatasetChange(): void {
  renderOptions();
  updateEstimate();
}

/** The options as typed, checked; or the reason they cannot be used. */
function currentOptions(): { options: Options } | { problem: string } {
  const given: Record<string, string> = {};
  ui.options.querySelectorAll<HTMLInputElement | HTMLSelectElement>("[data-option]").forEach((el) => {
    given[el.dataset.option!] = el.value;
  });
  try {
    return { options: normalizeOptions(currentDataset(), given, Date.now()) };
  } catch (err) {
    return { problem: err instanceof Error ? err.message : String(err) };
  }
}

function currentPlan(): ImportPlan {
  const opts = currentOptions();
  return planImport(currentDataset(), ui.tickers.value, "options" in opts ? opts.options : {});
}

function updateEstimate(): void {
  const plan = currentPlan();
  const opts = currentOptions();
  const problem = "problem" in opts ? opts.problem : undefined;
  const notes: string[] = [problem ?? describeCost(plan, unitsLeft)];
  if (plan.invalid.length) notes.push(`Skipped as not tickers: ${plan.invalid.slice(0, 5).join(", ")}.`);
  if (plan.truncated) notes.push(`Only the first ${plan.tickers.length} are imported.`);
  ui.estimate.textContent = notes.join(" ");
  ui.importBtn.disabled = busy || plan.requests === 0 || problem !== undefined;
}

function errorText(err: unknown): string {
  if (err instanceof ApiError && err.kind === "network") {
    return "Could not reach Neuronix Metrics. Check your connection; if it persists, the service may not yet allow this add-in.";
  }
  return err instanceof Error ? err.message : "Something went wrong.";
}

async function connect(event: SubmitEvent): Promise<void> {
  event.preventDefault();
  const key = ui.apiKey.value.trim();
  if (!key) return;
  setBusy(true);
  setStatus("Testing the key…");
  try {
    const probe = new NeuronixClient(config, key, { fetch: browserFetch, maxRetries: 1 });
    const res = await probe.get(probe.url(CONNECTION_CHECK_PATH));
    await keyStore.set(key);
    formulas.reset();
    apiKey = key;
    ui.apiKey.value = "";
    if (res.usage.quotaRemaining !== undefined) unitsLeft = res.usage.quotaRemaining;
    setStatus("Connected. The key is saved on this device.", "ok");
    showConnected();
  } catch (err) {
    setStatus(errorText(err), "error");
  } finally {
    setBusy(false);
    updateEstimate();
  }
}

async function disconnect(): Promise<void> {
  await keyStore.clear();
  formulas.reset();
  apiKey = null;
  unitsLeft = undefined;
  setStatus("Disconnected. The key was removed from this device.");
  showConnected();
}

async function useSelection(): Promise<void> {
  try {
    const values = await workbook.readSelection();
    const plan = planImport(currentDataset(), values, {});
    ui.tickers.value = plan.tickers.join(", ");
    updateEstimate();
  } catch (err) {
    setStatus(errorText(err), "error");
  }
}

function canAnalyze(): boolean {
  return config.holdingsAnalysis && holdingsAnalyzer.available && apiKey !== null && (holdings?.holdings.length ?? 0) > 0;
}

async function insertHoldingsHeaders(): Promise<void> {
  try {
    const result = await workbook.writeHeaderRow([...HOLDINGS_HEADERS], confirmInPane);
    if (result === "written") setStatus("Headers inserted. Fill in a row per holding, then select the range.", "ok");
  } catch (err) {
    setStatus(errorText(err), "error");
  }
}

async function readSelectedHoldings(): Promise<void> {
  holdings = undefined;
  ui.holdingsAnalyze.disabled = true;
  try {
    holdings = parseHoldings((await workbook.readSelection()) as Cell[][], Date.now(), "excel");
  } catch (err) {
    ui.holdingsResult.hidden = true;
    setStatus(errorText(err), "error");
    return;
  }
  setStatus("");
  ui.holdingsSummary.textContent = summarizeHoldings(holdings);
  ui.holdingsWarnings.replaceChildren(
    ...holdings.warnings.map((w) => {
      const li = document.createElement("li");
      li.textContent = w.row > 1 ? `Row ${w.row}: ${w.message}` : w.message;
      return li;
    }),
  );
  ui.holdingsJson.textContent = JSON.stringify(holdings, null, 2);
  ui.holdingsResult.hidden = false;
  ui.holdingsAnalyze.disabled = !canAnalyze();
}

async function analyzeHoldings(): Promise<void> {
  if (!holdings || !canAnalyze()) return;
  try {
    await holdingsAnalyzer.analyze(holdings);
  } catch (err) {
    setStatus(errorText(err), "error");
  }
}

/** Runs the API calls with the progress bar and Cancel button showing. */
async function fetchWithProgress(plan: ImportPlan): Promise<ImportOutcome> {
  controller = new AbortController();
  ui.progress.hidden = false;
  ui.progressBar.max = Math.max(1, plan.requests);
  ui.progressBar.value = 0;
  ui.progressText.textContent = `0 of ${plan.requests}`;
  try {
    const outcome = await runImport(plan, client(), {
      signal: controller.signal,
      onProgress: (done, total) => {
        ui.progressBar.value = done;
        ui.progressText.textContent = `${done} of ${total}`;
      },
    });
    if (outcome.usage.quotaRemaining !== undefined) unitsLeft = outcome.usage.quotaRemaining;
    return outcome;
  } finally {
    ui.progress.hidden = true;
    controller = undefined;
  }
}

function summary(outcome: ImportOutcome, tableName: string, plan: ImportPlan): string {
  const okCount = outcome.results.filter((r) => r.ok).length;
  const bad = outcome.results.length - okCount;
  const parts = [`${tableName}: ${okCount} ok${bad ? `, ${bad} with errors (see the status column)` : ""}.`];
  if (wantsAnnualFinancials(plan.dataset, plan.options)) {
    const quarterlyOnly = outcome.results.filter(
      (r) => r.ok && noRowsText(plan.dataset, r.data, plan.options) === "no annual statements; try Quarterly" &&
        plan.dataset.shape(r.data, plan.options).rows.length === 0,
    );
    if (quarterlyOnly.length) {
      const who = quarterlyOnly.map((r) => r.ticker).slice(0, 5).join(", ");
      parts.push(`No annual statements for ${who}; choose Quarterly under Periods to import their quarters.`);
    }
  }
  if (outcome.unitsCharged) parts.push(`Used ${outcome.unitsCharged.toLocaleString("en-US")} units.`);
  if (unitsLeft !== undefined) parts.push(`${unitsLeft.toLocaleString("en-US")} left.`);
  return parts.join(" ");
}

/** True when nothing useful came back, so no table should be written. */
function shouldNotWrite(outcome: ImportOutcome): string | undefined {
  if (outcome.cancelled) return "Cancelled. Nothing was written.";
  if (outcome.stoppedBy && !outcome.results.some((r) => r.ok)) return `${outcome.stoppedBy.message} Nothing was written.`;
  return undefined;
}

async function importNow(): Promise<void> {
  const plan = currentPlan();
  if (plan.requests === 0 || "problem" in currentOptions()) return;
  setBusy(true);
  setStatus("");
  try {
    const outcome = await fetchWithProgress(plan);
    const stop = shouldNotWrite(outcome);
    if (stop) return setStatus(stop, "error");
    const fetchedAt = new Date();
    const result = await workbook.writeNew(
      {
        table: shapeTable(plan.dataset, outcome.results, plan.options),
        note: sourceNote(plan.dataset, fetchedAt, plan.options),
        label: plan.dataset.label,
      },
      confirmInPane,
    );
    if (result.status !== "written") return reportWrite(result);
    const iso = fetchedAt.toISOString();
    await workbook.saveRecord({
      tableName: result.tableName,
      datasetId: plan.dataset.id,
      tickers: plan.tickers,
      options: plan.options,
      createdAt: iso,
      refreshedAt: iso,
    });
    setStatus(`Imported into ${summary(outcome, result.tableName, plan)}`, outcome.stoppedBy ? "error" : "ok");
    await renderRecords();
  } catch (err) {
    setStatus(errorText(err), "error");
  } finally {
    setBusy(false);
    updateEstimate();
  }
}

function reportWrite(result: Exclude<WriteOutcome, { status: "written" }>): void {
  if (result.status === "blocked") setStatus(result.reason, "error");
  else setStatus("Nothing was changed.");
}

/** Re-runs one saved import; returns a line for the status area. */
async function refreshOne(record: ImportRecord): Promise<string> {
  const dataset = DATASETS.find((d) => d.id === record.datasetId);
  if (!dataset) return `${record.tableName}: unknown dataset ${record.datasetId}.`;
  let options: Options;
  try {
    options = normalizeOptions(dataset, record.options, Date.now());
  } catch (err) {
    return `${record.tableName}: ${errorText(err)}`;
  }
  const plan = planImport(dataset, record.tickers, options);
  const outcome = await fetchWithProgress(plan);
  const stop = shouldNotWrite(outcome);
  if (stop) return `${record.tableName}: ${stop}`;
  const fetchedAt = new Date();
  const result = await workbook.refresh(
    record.tableName,
    { table: shapeTable(dataset, outcome.results, options), note: sourceNote(dataset, fetchedAt, options), label: dataset.label },
    confirmInPane,
  );
  if (result.status === "missing") return `${record.tableName} is no longer in this workbook; use Remove to forget it.`;
  if (result.status === "declined") return `${record.tableName}: nothing was changed.`;
  if (result.status === "blocked") return `${record.tableName}: ${result.reason}`;
  await workbook.saveRecord({ ...record, refreshedAt: fetchedAt.toISOString() });
  return `Refreshed ${summary(outcome, record.tableName, plan)}`;
}

async function refresh(records: ImportRecord[]): Promise<void> {
  if (records.length === 0) return;
  setBusy(true);
  setStatus("");
  cancelRequested = false;
  const lines: string[] = [];
  try {
    for (const record of records) {
      lines.push(await refreshOne(record));
      setStatus(lines.join(" "));
      if (cancelRequested) break;
    }
    const failed = lines.some((l) => !l.startsWith("Refreshed"));
    setStatus(lines.join(" "), failed ? "error" : "ok");
    await renderRecords();
  } catch (err) {
    setStatus(errorText(err), "error");
  } finally {
    setBusy(false);
    updateEstimate();
  }
}

async function renderRecords(): Promise<void> {
  const records = await workbook.loadRecords();
  ui.importsSection.hidden = records.length === 0;
  ui.importList.replaceChildren(
    ...records.map((record) => {
      const li = document.createElement("li");
      const name = document.createElement("strong");
      name.textContent = record.tableName;
      const meta = document.createElement("span");
      meta.className = "meta";
      const dataset = DATASETS.find((d) => d.id === record.datasetId);
      const described = dataset ? describeOptions(dataset, record.options) : "";
      const label = `${dataset?.label ?? record.datasetId}${described ? ` · ${described}` : ""}`;
      meta.textContent = `${label} · ${record.tickers.length} tickers · refreshed ${record.refreshedAt.slice(0, 16).replace("T", " ")} UTC`;
      const refreshBtn = document.createElement("button");
      refreshBtn.type = "button";
      refreshBtn.className = "secondary";
      refreshBtn.textContent = "Refresh";
      refreshBtn.setAttribute("aria-label", `Refresh ${record.tableName}`);
      refreshBtn.onclick = () => void refresh([record]);
      const removeBtn = document.createElement("button");
      removeBtn.type = "button";
      removeBtn.className = "secondary";
      removeBtn.textContent = "Remove";
      removeBtn.setAttribute("aria-label", `Remove ${record.tableName} from this list`);
      removeBtn.onclick = async () => {
        await workbook.forgetRecord(record.tableName);
        await renderRecords();
      };
      li.append(name, meta, refreshBtn, " ", removeBtn);
      return li;
    }),
  );
}

async function start(): Promise<void> {
  workbook = new Workbook();
  // Grouped like the Sheets add-on, each with its unit cost per ticker.
  for (const group of [...new Set(DATASETS.map((d) => d.group))]) {
    const og = document.createElement("optgroup");
    og.label = group;
    for (const d of DATASETS.filter((x) => x.group === group)) {
      og.append(new Option(`${d.label} (${d.unitsPerTicker} ${d.unitsPerTicker === 1 ? "unit" : "units"})`, d.id));
    }
    ui.dataset.append(og);
  }
  ui.dataset.value = "ratios";
  ui.connectForm.addEventListener("submit", (e) => void connect(e));
  ui.disconnect.onclick = () => void disconnect();
  ui.useSelection.onclick = () => void useSelection();
  ui.importBtn.onclick = () => void importNow();
  ui.cancel.onclick = () => {
    cancelRequested = true;
    controller?.abort();
  };
  ui.refreshAll.onclick = async () => refresh(await workbook.loadRecords());
  ui.dataset.onchange = onDatasetChange;
  ui.holdingsTemplate.onclick = () => void insertHoldingsHeaders();
  ui.holdingsRead.onclick = () => void readSelectedHoldings();
  ui.holdingsAnalyze.onclick = () => void analyzeHoldings();
  ui.tickers.oninput = updateEstimate;

  apiKey = await keyStore.get();
  onDatasetChange();
  showConnected();
  await renderRecords().catch((err) => setStatus(errorText(err), "error"));
  ui.app.setAttribute("aria-busy", "false");
  document.body.dataset.ready = "true";
}

Office.onReady(() => {
  void start();
});

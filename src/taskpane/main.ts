import "./taskpane.css";
import { ApiError, NeuronixClient, type FetchLike } from "../core/client";
import { buildConfig } from "../core/config";
import {
  checkDateRange,
  CONNECTION_CHECK_PATH,
  DATASETS,
  defaultRange,
  findDataset,
  type DatasetSpec,
  type DateRange,
} from "../core/datasets";
import { runImport, type ImportOutcome } from "../core/importer";
import {
  comingSoonAnalyzer,
  describeHoldings,
  HOLDINGS_HEADERS,
  readHoldings,
  type HoldingsAnalyzer,
  type HoldingsPayload,
} from "../core/holdings";
import { describeCost, planImport, type ImportPlan } from "../core/plan";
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
  dateRange: $("date-range"),
  startDate: $<HTMLInputElement>("start-date"),
  endDate: $<HTMLInputElement>("end-date"),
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
const holdingsAnalyzer: HoldingsAnalyzer = comingSoonAnalyzer;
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

function currentDataset(): DatasetSpec {
  return findDataset(ui.dataset.value) ?? DATASETS[0]!;
}

function currentRange(): DateRange | undefined {
  return currentDataset().dateRange ? { start: ui.startDate.value, end: ui.endDate.value } : undefined;
}

function currentPlan(): ImportPlan {
  return planImport(currentDataset(), ui.tickers.value, currentRange());
}

/** Shows the date fields for datasets that take a range, with that dataset's default. */
function onDatasetChange(): void {
  const rule = currentDataset().dateRange;
  ui.dateRange.hidden = !rule;
  if (rule) {
    const range = defaultRange(rule, new Date());
    ui.startDate.value = range.start;
    ui.endDate.value = range.end;
  }
  updateEstimate();
}

function rangeProblem(): string | undefined {
  return currentDataset().dateRange ? checkDateRange(currentRange()) : undefined;
}

function updateEstimate(): void {
  const plan = currentPlan();
  const problem = rangeProblem();
  const notes: string[] = [problem ?? describeCost(plan, unitsLeft)];
  if (plan.invalid.length) notes.push(`Skipped as not tickers: ${plan.invalid.slice(0, 5).join(", ")}.`);
  if (plan.overCap) notes.push(`Only the first ${plan.tickers.length} are imported; ${plan.overCap} more were left out.`);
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
    const plan = planImport(currentDataset(), values);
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
  try {
    holdings = readHoldings(await workbook.readSelection(), "excel", new Date());
    ui.holdingsSummary.textContent = describeHoldings(holdings);
    ui.holdingsWarnings.replaceChildren(
      ...holdings.warnings.map((w) => {
        const li = document.createElement("li");
        li.textContent = w.row > 0 ? `Row ${w.row}: ${w.message}` : w.message;
        return li;
      }),
    );
    ui.holdingsJson.textContent = JSON.stringify(holdings, null, 2);
    ui.holdingsResult.hidden = false;
    ui.holdingsAnalyze.disabled = !canAnalyze();
  } catch (err) {
    setStatus(errorText(err), "error");
  }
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

function summary(outcome: ImportOutcome, tableName: string): string {
  const okCount = outcome.results.filter((r) => r.ok).length;
  const bad = outcome.results.length - okCount;
  const parts = [`${tableName}: ${okCount} OK${bad ? `, ${bad} with errors (see Status column)` : ""}.`];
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
  if (plan.requests === 0 || rangeProblem()) return;
  setBusy(true);
  setStatus("");
  try {
    const outcome = await fetchWithProgress(plan);
    const stop = shouldNotWrite(outcome);
    if (stop) return setStatus(stop, "error");
    const fetchedAt = new Date();
    const result = await workbook.writeNew(
      {
        table: shapeTable(plan.dataset, outcome.results, plan.range),
        note: sourceNote(plan.dataset, fetchedAt, plan.range),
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
      ...(plan.range ? { range: plan.range } : {}),
      createdAt: iso,
      refreshedAt: iso,
    });
    setStatus(`Imported into ${summary(outcome, result.tableName)}`, outcome.stoppedBy ? "error" : "ok");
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
  const dataset = findDataset(record.datasetId);
  if (!dataset) return `${record.tableName}: unknown dataset ${record.datasetId}.`;
  const plan = planImport(dataset, record.tickers, record.range);
  const outcome = await fetchWithProgress(plan);
  const stop = shouldNotWrite(outcome);
  if (stop) return `${record.tableName}: ${stop}`;
  const fetchedAt = new Date();
  const result = await workbook.refresh(
    record.tableName,
    { table: shapeTable(dataset, outcome.results, plan.range), note: sourceNote(dataset, fetchedAt, plan.range), label: dataset.label },
    confirmInPane,
  );
  if (result.status === "missing") return `${record.tableName} is no longer in this workbook; use Remove to forget it.`;
  if (result.status === "declined") return `${record.tableName}: nothing was changed.`;
  if (result.status === "blocked") return `${record.tableName}: ${result.reason}`;
  await workbook.saveRecord({ ...record, refreshedAt: fetchedAt.toISOString() });
  return `Refreshed ${summary(outcome, record.tableName)}`;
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
      const label = findDataset(record.datasetId)?.label ?? record.datasetId;
      const range = record.range ? ` · ${record.range.start} to ${record.range.end}` : "";
      meta.textContent = `${label}${range} · ${record.tickers.length} tickers · refreshed ${record.refreshedAt.slice(0, 16).replace("T", " ")} UTC`;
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
  for (const d of DATASETS) ui.dataset.add(new Option(d.label, d.id));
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
  ui.startDate.oninput = updateEstimate;
  ui.endDate.oninput = updateEstimate;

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

import { ApiError, type NeuronixClient, type Usage } from "./client";
import { notFoundText } from "./messages";
import { Pacer, type Clock } from "./pacer";
import { REQUESTS_PER_MINUTE as REQUESTS_PER_MINUTE_DEFAULT } from "./plan";
import type { ImportPlan } from "./plan";

export type TickerResult =
  | { ticker: string; ok: true; data: unknown }
  | { ticker: string; ok: false; error: string; reason: "not-found" | "not-fetched" | "error" };

export interface ImportOutcome {
  results: TickerResult[];
  usage: Usage;
  unitsCharged: number;
  /** Set when an error stopped the import early, such as a rejected key. */
  stoppedBy?: ApiError;
  cancelled: boolean;
}

export interface ImportOptions {
  signal?: AbortSignal;
  onProgress?: (done: number, total: number) => void;
  clock?: Clock;
  perMinute?: number;
  concurrency?: number;
}

/** Fetches every ticker in the plan, paced, and never throws for one bad ticker. */
export async function runImport(
  plan: ImportPlan,
  client: NeuronixClient,
  options: ImportOptions = {},
): Promise<ImportOutcome> {
  const pacer = new Pacer(options.perMinute ?? REQUESTS_PER_MINUTE_DEFAULT, options.clock);
  const total = plan.tickers.length;
  const results: TickerResult[] = new Array(total);
  const usage: Usage = {};
  let unitsCharged = 0;
  let stoppedBy: ApiError | undefined;
  let done = 0;
  let nextIndex = 0;

  const worker = async () => {
    while (!stoppedBy && !options.signal?.aborted) {
      const i = nextIndex++;
      if (i >= total) return;
      const ticker = plan.tickers[i]!;
      await pacer.wait();
      if (stoppedBy || options.signal?.aborted) {
        nextIndex = Math.min(nextIndex, i);
        return;
      }
      try {
        const res = await client.fetchPath(plan.dataset.path(ticker, plan.options), options.signal);
        results[i] = { ticker, ok: true, data: res.data };
        unitsCharged += res.usage.unitsCharged ?? 0;
        if (res.usage.quotaRemaining !== undefined) usage.quotaRemaining = res.usage.quotaRemaining;
        if (res.usage.quotaReset !== undefined) usage.quotaReset = res.usage.quotaReset;
      } catch (err) {
        const e = err instanceof ApiError ? err : new ApiError("network", "Could not reach Neuronix Metrics.");
        if (e.fatal) stoppedBy ??= e;
        results[i] =
          e.kind === "not-found"
            ? { ticker, ok: false, error: notFoundText(ticker, e), reason: "not-found" }
            : { ticker, ok: false, error: e.message, reason: "error" };
      }
      done++;
      options.onProgress?.(done, total);
    }
  };

  const workers = Math.max(1, Math.min(options.concurrency ?? 4, total));
  await Promise.all(Array.from({ length: workers }, worker));

  const cancelled = !stoppedBy && !!options.signal?.aborted;
  const why = stoppedBy ? stoppedBy.message : "cancelled";
  for (let i = 0; i < total; i++) {
    results[i] ??= { ticker: plan.tickers[i]!, ok: false, error: why, reason: "not-fetched" };
  }
  if (unitsCharged > 0) usage.unitsCharged = unitsCharged;
  return { results, usage, unitsCharged, stoppedBy, cancelled };
}

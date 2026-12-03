import type { RuntimeConfig } from "./config";
import { realClock, type Clock } from "./pacer";

/** The slice of the Fetch API the client uses, so tests can pass a fake. */
export type FetchLike = (
  url: string,
  init: { method: string; headers: Record<string, string>; signal?: AbortSignal },
) => Promise<{
  status: number;
  headers: { get(name: string): string | null };
  text(): Promise<string>;
}>;

export type ApiErrorKind =
  | "auth"
  | "subscription"
  | "quota"
  | "rate-limit"
  | "not-found"
  | "bad-request"
  | "server"
  | "network"
  | "timeout"
  | "invalid-response";

/** Errors that stop the whole import rather than one row. */
const FATAL: ReadonlySet<ApiErrorKind> = new Set(["auth", "subscription", "quota"]);

export class ApiError extends Error {
  readonly fatal: boolean;
  /** The API's own error message, kept for "not found" answers. */
  apiMessage?: string;
  constructor(
    readonly kind: ApiErrorKind,
    message: string,
    readonly status?: number,
    readonly code?: string,
    readonly retryable = false,
    readonly retryAfterMs?: number,
  ) {
    super(message);
    this.name = "ApiError";
    this.fatal = FATAL.has(kind);
  }
}

/** Units information the API returns in response headers. */
export interface Usage {
  unitsCharged?: number;
  quotaRemaining?: number;
  quotaReset?: string;
}

export interface ApiResult {
  data: unknown;
  usage: Usage;
}

export interface ClientOptions {
  fetch: FetchLike;
  clock?: Clock;
  timeoutMs?: number;
  maxRetries?: number;
  baseBackoffMs?: number;
}

const MAX_RETRY_WAIT_MS = 60_000;
/**
 * How long one request may take. The API's own deadline is 170 seconds and a
 * first financials request can take over 30, so this waits longer than that.
 */
export const DEFAULT_TIMEOUT_MS = 180_000;

export class NeuronixClient {
  private readonly clock: Clock;
  private readonly timeoutMs: number;
  private readonly maxRetries: number;
  private readonly baseBackoffMs: number;

  constructor(
    private readonly config: RuntimeConfig,
    private readonly apiKey: string,
    private readonly options: ClientOptions,
  ) {
    if (!apiKey.trim()) throw new Error("An API key is required.");
    this.clock = options.clock ?? realClock;
    this.timeoutMs = options.timeoutMs ?? DEFAULT_TIMEOUT_MS;
    this.maxRetries = options.maxRetries ?? 3;
    this.baseBackoffMs = options.baseBackoffMs ?? 1_000;
  }

  url(path: string): string {
    return `${this.config.apiOrigin}${this.config.apiBasePath}${path}`;
  }

  headers(): Record<string, string> {
    const key = this.apiKey.trim();
    const value = this.config.authScheme ? `${this.config.authScheme} ${key}` : key;
    return { Accept: "application/json", [this.config.authHeader]: value };
  }

  /** GETs a path from a dataset's path(), such as "/companies/AAPL/ratios/". */
  fetchPath(path: string, signal?: AbortSignal): Promise<ApiResult> {
    return this.get(this.url(path), signal);
  }

  /** GET with retries on rate limits, server errors and network failures. */
  async get(url: string, signal?: AbortSignal): Promise<ApiResult> {
    for (let attempt = 0; ; attempt++) {
      try {
        return await this.once(url, signal);
      } catch (err) {
        const e = toApiError(err);
        // A request with no answer (timed out or a dropped connection) may
        // still have run and been charged on the server, so it is never sent
        // again: that could charge its units twice. The Sheets add-on does the same.
        const canRetry =
          !e.fatal &&
          e.kind !== "timeout" &&
          e.kind !== "network" &&
          attempt < this.maxRetries &&
          !signal?.aborted &&
          (e.retryable || e.kind === "rate-limit" || e.kind === "server");
        if (!canRetry) throw e;
        const backoff = this.baseBackoffMs * 2 ** attempt;
        await this.clock.sleep(Math.min(e.retryAfterMs ?? backoff, MAX_RETRY_WAIT_MS));
      }
    }
  }

  private async once(url: string, outer?: AbortSignal): Promise<ApiResult> {
    const controller = new AbortController();
    const onAbort = () => controller.abort();
    outer?.addEventListener("abort", onAbort);
    let timedOut = false;
    const timer = setTimeout(() => {
      timedOut = true;
      controller.abort();
    }, this.timeoutMs);
    let res: Awaited<ReturnType<FetchLike>>;
    let text: string;
    try {
      res = await this.options.fetch(url, { method: "GET", headers: this.headers(), signal: controller.signal });
      text = await res.text();
    } catch {
      if (outer?.aborted) throw new ApiError("network", "Cancelled.");
      if (timedOut) throw new ApiError("timeout", "Neuronix Metrics took too long to answer. It was not retried, so units are not charged twice.");
      // Includes requests the browser blocks, such as a missing CORS permission.
      throw new ApiError("network", "Could not reach Neuronix Metrics.");
    } finally {
      clearTimeout(timer);
      outer?.removeEventListener("abort", onAbort);
    }

    const body = parseJson(text);
    if (res.status >= 200 && res.status < 300) {
      if (body === undefined) throw new ApiError("invalid-response", "The response was not valid JSON.", res.status);
      return { data: unwrap(body), usage: readUsage(res.headers) };
    }
    throw errorFromResponse(res.status, res.headers, body);
  }
}

function parseJson(text: string): unknown {
  if (!text) return undefined;
  try {
    return JSON.parse(text);
  } catch {
    return undefined;
  }
}

/** Success bodies wrap the payload as {schema_version, data, meta}. */
function unwrap(body: unknown): unknown {
  if (body && typeof body === "object" && !Array.isArray(body) && "data" in body) {
    return (body as { data: unknown }).data;
  }
  return body;
}

function num(value: string | null): number | undefined {
  if (value === null || value.trim() === "") return undefined;
  const n = Number(value);
  return Number.isFinite(n) ? n : undefined;
}

export function readUsage(headers: { get(name: string): string | null }): Usage {
  const usage: Usage = {};
  const charged = num(headers.get("X-Neuronix-Units-Charged"));
  const remaining = num(headers.get("X-Neuronix-Quota-Remaining"));
  const reset = headers.get("X-Neuronix-Quota-Reset");
  if (charged !== undefined) usage.unitsCharged = charged;
  if (remaining !== undefined) usage.quotaRemaining = remaining;
  if (reset) usage.quotaReset = reset;
  return usage;
}

interface ErrorBody {
  error?: { code?: unknown; message?: unknown; retryable?: unknown; retry_after_seconds?: unknown };
}

export function errorFromResponse(
  status: number,
  headers: { get(name: string): string | null },
  body: unknown,
): ApiError {
  const err = (body && typeof body === "object" ? (body as ErrorBody).error : undefined) ?? {};
  const code = typeof err.code === "string" ? err.code : undefined;
  const retryable = err.retryable === true;
  const afterHeader = num(headers.get("Retry-After"));
  const afterBody = typeof err.retry_after_seconds === "number" ? err.retry_after_seconds : undefined;
  const after = afterHeader ?? afterBody;
  const retryAfterMs = after === undefined ? undefined : Math.max(0, after) * 1000;

  if (status === 401) return new ApiError("auth", "The API key was not accepted.", status, code);
  if (status === 403 && code === "SUBSCRIPTION_REQUIRED") {
    return new ApiError("subscription", "This API key's account needs a plan with API access.", status, code);
  }
  if (status === 403) return new ApiError("auth", "This API key may not use this data.", status, code);
  if (status === 429 && code === "API_QUOTA_EXHAUSTED") {
    const reset = headers.get("X-Neuronix-Quota-Reset");
    const when = reset ? ` They reset at ${reset}.` : "";
    return new ApiError("quota", `This month's API units are used up.${when}`, status, code);
  }
  if (status === 429) {
    return new ApiError("rate-limit", "Too many requests; slowing down.", status, code, true, retryAfterMs);
  }
  if (status === 404) {
    const e = new ApiError("not-found", code === "HISTORY_UNAVAILABLE" ? "No prices in this date range." : "Not found.", status, code);
    if (typeof err.message === "string" && err.message.trim()) e.apiMessage = err.message.trim();
    return e;
  }
  if (status >= 500) return new ApiError("server", "Neuronix Metrics had a problem.", status, code, true, retryAfterMs);
  return new ApiError("bad-request", `Request refused (${code ?? status}).`, status, code, retryable, retryAfterMs);
}

function toApiError(err: unknown): ApiError {
  if (err instanceof ApiError) return err;
  return new ApiError("network", "Could not reach Neuronix Metrics.");
}

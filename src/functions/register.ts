/**
 * Connects the formula service to Excel's custom functions. Runs in the
 * shared runtime, so it reads the same stored key as the pane.
 */
import { FormulaError, FormulaService, type FormulaGrid } from "./service";

function excelError(err: unknown): CustomFunctions.Error {
  const message = err instanceof Error ? err.message : "Something went wrong.";
  const code =
    err instanceof FormulaError && err.kind === "invalid"
      ? CustomFunctions.ErrorCode.invalidValue
      : CustomFunctions.ErrorCode.notAvailable;
  return new CustomFunctions.Error(code, message);
}

const guard =
  <A extends unknown[]>(fn: (...args: A) => Promise<FormulaGrid>) =>
  async (...args: A): Promise<FormulaGrid> => {
    try {
      return await fn(...args);
    } catch (err) {
      throw excelError(err);
    }
  };

export function registerFunctions(service: FormulaService): void {
  if (typeof CustomFunctions === "undefined") return; // an Excel without custom functions
  CustomFunctions.associate(
    "GET",
    guard((ticker: unknown, field: unknown, dataset?: unknown) => service.get(ticker, field, dataset)),
  );
  CustomFunctions.associate(
    "TABLE",
    guard((ticker: unknown, dataset: unknown, o1?: unknown, o2?: unknown, o3?: unknown, o4?: unknown) =>
      service.table(ticker, dataset, o1, o2, o3, o4),
    ),
  );
  CustomFunctions.associate(
    "HISTORY",
    guard((ticker: unknown, start?: unknown, end?: unknown) => service.history(ticker, start, end)),
  );
}

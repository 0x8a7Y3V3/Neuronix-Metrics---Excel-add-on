/**
 * Connects the formula service to Excel's custom functions. Runs in the
 * shared runtime, so it reads the same stored key as the pane.
 */
import { FormulaError, FormulaService, type FormulaValue } from "./service";

export function registerFunctions(service: FormulaService): void {
  if (typeof CustomFunctions === "undefined") return; // an Excel without custom functions
  CustomFunctions.associate("GET", async (ticker: unknown, field: unknown, dataset?: unknown): Promise<FormulaValue> => {
    try {
      return await service.get(ticker, field, dataset);
    } catch (err) {
      const message = err instanceof Error ? err.message : "Something went wrong.";
      const code =
        err instanceof FormulaError && err.kind === "invalid"
          ? CustomFunctions.ErrorCode.invalidValue
          : CustomFunctions.ErrorCode.notAvailable;
      throw new CustomFunctions.Error(code, message);
    }
  });
}

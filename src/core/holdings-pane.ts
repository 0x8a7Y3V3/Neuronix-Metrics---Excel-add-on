// Excel-only pieces of the holdings feature, around the shared holdings.ts.
import type { HoldingsAnalyzer, HoldingsPayload } from "./holdings";

/** An analyzer the pane can offer, or say is not there yet. */
export interface PaneHoldingsAnalyzer extends HoldingsAnalyzer {
  readonly available: boolean;
  analyze(payload: HoldingsPayload): Promise<unknown>;
}

/** The analyzer until Neuronix Metrics has a holdings endpoint: it says so and calls nothing. */
export const comingSoonAnalyzer: PaneHoldingsAnalyzer = {
  available: false,
  analyze: async () => {
    throw new Error("Holdings analysis is coming soon to Neuronix Metrics.");
  },
};

/** The headers "Insert headers" writes; each one is a column holdings.ts reads. */
export const HOLDINGS_HEADERS = ["Ticker", "Quantity", "Weight %", "Cost basis", "Currency", "Account"] as const;

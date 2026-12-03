// Finds the local config: $NEURONIX_CONFIG_JSON (the whole JSON, for hosts that
// build from environment variables), then the file in $NEURONIX_CONFIG, then
// config/config.local.json. Returns null when there is none.
import { existsSync, readFileSync } from "node:fs";

export const LOCAL_CONFIG = "config/config.local.json";
export const EXAMPLE_CONFIG = "config/config.example.json";

/** @returns {{raw: unknown, source: string} | null} */
export function loadLocalConfig() {
  if (process.env.NEURONIX_CONFIG_JSON) {
    return { raw: JSON.parse(process.env.NEURONIX_CONFIG_JSON), source: "NEURONIX_CONFIG_JSON" };
  }
  const path = process.env.NEURONIX_CONFIG || LOCAL_CONFIG;
  if (!existsSync(path)) return null;
  return { raw: JSON.parse(readFileSync(path, "utf8")), source: path };
}

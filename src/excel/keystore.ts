/**
 * Keeps the analyst's API key on this device only: in Office's add-in storage
 * where Excel offers it, otherwise in the browser storage of the add-in's own
 * web address. Never in the workbook. The storage is not encrypted, so the
 * add-in must be served from an address no other site shares.
 */

export interface KeyStore {
  get(): Promise<string | null>;
  set(key: string): Promise<void>;
  clear(): Promise<void>;
}

const KEY_NAME = "neuronix.apiKey";

interface StringStorage {
  getItem(key: string): Promise<string | null> | string | null;
  setItem(key: string, value: string): Promise<void> | void;
  removeItem(key: string): Promise<void> | void;
}

/** Storage is looked up on each use, because Office may finish loading after this module. */
export function createKeyStore(storage?: StringStorage): KeyStore {
  const s = () => storage ?? pickStorage();
  return {
    async get() {
      const v = await s().getItem(KEY_NAME);
      return v && v.trim() ? v : null;
    },
    async set(key) {
      await s().setItem(KEY_NAME, key.trim());
    },
    async clear() {
      await s().removeItem(KEY_NAME);
    },
  };
}

function pickStorage(): StringStorage {
  const g = globalThis as { OfficeRuntime?: { storage?: StringStorage }; localStorage?: StringStorage };
  if (g.OfficeRuntime?.storage) return g.OfficeRuntime.storage;
  if (g.localStorage) return g.localStorage;
  throw new Error("No storage is available for the API key.");
}

/** Shows the end of a key so the analyst can tell which one is saved. */
export function maskKey(key: string): string {
  const k = key.trim();
  return k.length <= 4 ? "••••" : `••••${k.slice(-4)}`;
}

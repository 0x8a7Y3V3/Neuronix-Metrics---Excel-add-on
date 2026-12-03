/**
 * Stands in for office.js in the browser tests: Excel.run backed by the
 * in-memory fake workbook, Office.onReady, and add-in storage kept in memory.
 */
import { FakeWorkbook } from "../test/fakes/fake-excel";

const workbook = new FakeWorkbook();
const storage = new Map<string, string>();

Object.assign(globalThis, {
  __fake: workbook,
  __storage: storage,
  Excel: { run: workbook.run },
  Office: {
    onReady(callback?: (info: { host: string; platform: string }) => void) {
      const info = { host: "Excel", platform: "OfficeOnline" };
      return Promise.resolve(info).then((i) => {
        callback?.(i);
        return i;
      });
    },
  },
  OfficeRuntime: {
    storage: {
      getItem: async (k: string) => storage.get(k) ?? null,
      setItem: async (k: string, v: string) => void storage.set(k, v),
      removeItem: async (k: string) => void storage.delete(k),
    },
  },
});

// Copied from the Google Sheets add-on's test/core/flatten-table.test.ts (flattenResponse part).
import { describe, expect, it } from "vitest";
import { flattenResponse } from "../../src/core/flatten";

describe("flattenResponse", () => {
  it("turns a flat object into one row and nests with dots", () => {
    const r = flattenResponse({ pe: 21.5, margins: { gross: 0.4, net: 0.2 }, tags: ["a", "b"] });
    expect(r.columns).toEqual(["pe", "margins.gross", "margins.net", "tags"]);
    expect(r.rows).toEqual([{ pe: 21.5, "margins.gross": 0.4, "margins.net": 0.2, tags: "a, b" }]);
  });

  it("expands one array of objects and repeats plain context fields", () => {
    const r = flattenResponse({ currency: "USD", years: [{ year: 2024, revenue: 10 }, { year: 2025, revenue: 12 }] });
    expect(r.rows).toEqual([
      { currency: "USD", year: 2024, revenue: 10 },
      { currency: "USD", year: 2025, revenue: 12 },
    ]);
  });

  it("labels rows by section when there are several arrays", () => {
    const r = flattenResponse({ annual: [{ y: 1 }], quarterly: [{ q: 2 }] });
    expect(r.columns).toEqual(["section", "y", "q"]);
    expect(r.rows).toEqual([{ section: "annual", y: 1 }, { section: "quarterly", q: 2 }]);
  });

  it("unwraps a data envelope", () => {
    const r = flattenResponse({ ticker: "ZZZ", data: { score: 7 } });
    expect(r.rows).toEqual([{ ticker: "ZZZ", score: 7 }]);
  });

  it("handles arrays, scalars and odd values", () => {
    expect(flattenResponse([{ a: 1 }, { b: 2 }]).columns).toEqual(["a", "b"]);
    expect(flattenResponse([1, 2]).rows).toEqual([{ value: 1 }, { value: 2 }]);
    expect(flattenResponse(5).rows).toEqual([{ value: 5 }]);
    expect(flattenResponse({ x: Number.NaN }).rows).toEqual([{ x: null }]);
  });
});

// Copied from the Google Sheets add-on's test/core/formulas.test.ts (formula helpers part).
import { describe, expect, it } from "vitest";
import { defaultDatasetFor, formulaCell, pickField } from "../../src/core/fields";

describe("formula helpers", () => {
  it("pick a field by name, ignoring case, or by its last part", () => {
    const t = { columns: ["pe_ratio", "company.current.score"], rows: [{ pe_ratio: 9, "company.current.score": 0.5 }] };
    expect(pickField(t, "pe_ratio")).toEqual({ found: true, value: 9 });
    expect(pickField(t, "PE_Ratio")).toEqual({ found: true, value: 9 });
    expect(pickField(t, "score")).toEqual({ found: true, value: 0.5 });
    expect(pickField(t, "nope")).toEqual({ found: false, suggestions: ["pe_ratio", "company.current.score"] });
  });

  it("choose quote for price fields and ratios otherwise", () => {
    expect(defaultDatasetFor("Price").id).toBe("quote");
    expect(defaultDatasetFor("pe_ratio").id).toBe("ratios");
  });

  it("strip control characters from text", () => {
    expect(formulaCell("a\u0007b")).toBe("ab");
    expect(formulaCell(3)).toBe(3);
  });
});

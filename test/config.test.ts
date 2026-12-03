import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { normalizeConfig, renderManifest, runtimeConfig } from "../scripts/lib/config.mjs";
import { createKeyStore, maskKey } from "../src/excel/keystore";

const example = JSON.parse(readFileSync("config/config.example.json", "utf8"));
const template = readFileSync("manifest.template.xml", "utf8");

describe("normalizeConfig", () => {
  it("accepts the example config", () => {
    expect(normalizeConfig(example)).toMatchObject({
      apiOrigin: "https://api.example.com",
      apiBasePath: "/api/v1",
      authHeader: "Authorization",
      authScheme: "Bearer",
      addinHost: "https://addin.example.com",
    });
  });

  it.each([
    [{ apiOrigin: "http://api.example.com" }, "apiOrigin"],
    [{ addinHost: "https://addin.example.com/pane" }, "addinHost"],
    [{ apiOrigin: "https://user:pw@api.example.com" }, "credentials"],
    [{ apiBasePath: "/api/v1/" }, "apiBasePath"],
    [{ authHeader: "Bad Header" }, "authHeader"],
    [{ addinId: "not-a-guid" }, "addinId"],
    [{ holdingsAnalysis: "yes" }, "holdingsAnalysis"],
  ])("rejects %o", (patch, message) => {
    expect(() => normalizeConfig({ ...example, ...patch })).toThrow(message);
  });

  it("compiles only API settings into the pane", () => {
    expect(Object.keys(runtimeConfig(normalizeConfig(example))).sort()).toEqual([
      "apiBasePath",
      "apiOrigin",
      "authHeader",
      "authScheme",
      "holdingsAnalysis",
    ]);
  });
});

describe("renderManifest", () => {
  const config = normalizeConfig(example);

  it("fills every placeholder and keeps the XML well formed", () => {
    const xml = renderManifest(template, config, { version: "0.1.0.0", displayName: "Neuronix Metrics" });
    expect(xml).not.toMatch(/__[A-Z_]+__/);
    expect(xml).toContain("<SourceLocation DefaultValue=\"https://addin.example.com/taskpane.html\"/>");
    expect(xml).toContain(`<Id>${config.addinId}</Id>`);
    expect(xml).not.toContain("api.example.com");
    expect(xml.startsWith("<?xml")).toBe(true);
  });

  it("escapes values and refuses a bad version or unknown placeholder", () => {
    expect(renderManifest(template, config, { version: "0.1.0.0", displayName: "A & B" })).toContain("A &amp; B");
    expect(() => renderManifest(template, config, { version: "0.1.0", displayName: "x" })).toThrow("four parts");
    expect(() => renderManifest(`${template}__NEW_THING__`, config, { version: "0.1.0.0", displayName: "x" })).toThrow(
      "__NEW_THING__",
    );
  });
});

describe("key store", () => {
  it("keeps, trims and removes the key", async () => {
    const mem = new Map<string, string>();
    const store = createKeyStore({
      getItem: (k) => mem.get(k) ?? null,
      setItem: (k, v) => void mem.set(k, v),
      removeItem: (k) => void mem.delete(k),
    });
    expect(await store.get()).toBeNull();
    await store.set("  abc123  ");
    expect(await store.get()).toBe("abc123");
    await store.clear();
    expect(await store.get()).toBeNull();
  });

  it("shows only the last four characters", () => {
    expect(maskKey("nmx_0123456789ab_secretWXYZ")).toBe("••••WXYZ");
    expect(maskKey("abc")).toBe("••••");
  });
});

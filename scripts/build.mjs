#!/usr/bin/env node
// Builds the task pane and the add-in manifest into dist/.
//
//   npm run build            uses your local config (see scripts/lib/load-config.mjs)
//   npm run build:example    uses the example config; for CI and quick checks
//   npm run build:dev        local config, but served from the local dev server
//
// dist/ contains your API and add-in addresses, so it is gitignored. After every
// build the leak check scans dist/, so a forbidden address can never ship.

import { execFileSync } from "node:child_process";
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { build } from "vite";
import { normalizeConfig, renderManifest, runtimeConfig } from "./lib/config.mjs";
import { DEV_HOST } from "./lib/dev-host.mjs";
import { EXAMPLE_CONFIG, loadLocalConfig } from "./lib/load-config.mjs";

const example = process.argv.includes("--example");
const dev = process.argv.includes("--dev");

let loaded;
try {
  loaded = example
    ? { raw: JSON.parse(readFileSync(EXAMPLE_CONFIG, "utf8")), source: EXAMPLE_CONFIG }
    : loadLocalConfig();
} catch (err) {
  console.error(`Could not read the config: ${err.message}`);
  process.exit(1);
}
if (!loaded) {
  console.error(
    "No local config found.\nCopy config/config.example.json to config/config.local.json " +
      "and fill in your values. That file is gitignored.",
  );
  process.exit(1);
}

let config;
try {
  config = normalizeConfig(loaded.raw);
} catch (err) {
  console.error(`Invalid config from ${loaded.source}: ${err.message}`);
  process.exit(1);
}
if (dev) config = { ...config, addinHost: DEV_HOST, supportUrl: DEV_HOST };

const pkg = JSON.parse(readFileSync("package.json", "utf8"));
const version = `${pkg.version}.0`;

rmSync("dist", { recursive: true, force: true });
await build({
  configFile: false,
  root: "src",
  base: "./",
  publicDir: "../public",
  logLevel: "warn",
  define: { __NEURONIX_CONFIG__: JSON.stringify(runtimeConfig(config)) },
  build: {
    outDir: "../dist",
    emptyOutDir: true,
    target: "es2020",
    sourcemap: false,
    rollupOptions: {
      input: { taskpane: resolve("src/taskpane.html") },
      // The manifest names the pane script for Excel's custom functions, so its name is stable.
      output: { entryFileNames: "assets/[name].js" },
    },
  },
});

const manifest = renderManifest(readFileSync("manifest.template.xml", "utf8"), config, {
  version,
  displayName: dev ? "Neuronix Metrics (dev)" : "Neuronix Metrics",
});
writeFileSync("dist/manifest.xml", manifest);

const scan = ["scripts/check-leaks.mjs", "--dist", "dist"];
if (dev) scan.push("--allow-dev-host");
try {
  execFileSync(process.execPath, scan, { stdio: "inherit" });
} catch {
  rmSync("dist", { recursive: true, force: true });
  console.error("The built files failed the leak check, so dist/ was removed.");
  process.exit(1);
}

console.log(`Built dist/ (taskpane, functions, manifest ${version}) from ${loaded.source}${dev ? " for the dev server" : ""}.`);
if (!example) console.log("dist/ contains your addresses. Do not commit it.");

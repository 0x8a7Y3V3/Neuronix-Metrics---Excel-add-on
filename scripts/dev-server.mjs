#!/usr/bin/env node
// Serves a dev build over HTTPS on your own machine, with Microsoft's
// development certificates, so you can sideload dist/manifest.xml into Excel.
//
//   npm start
//
// The first run asks to install a development certificate on this machine.

import { execFileSync } from "node:child_process";
import { createReadStream, existsSync, statSync } from "node:fs";
import { createServer } from "node:https";
import { extname, join, normalize } from "node:path";
import { getHttpsServerOptions } from "office-addin-dev-certs";
import { DEV_HOST, DEV_PORT } from "./lib/dev-host.mjs";

execFileSync(process.execPath, ["scripts/build.mjs", "--dev"], { stdio: "inherit" });

const TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".png": "image/png",
  ".xml": "application/xml; charset=utf-8",
};

const options = await getHttpsServerOptions();
createServer(options, (req, res) => {
  const path = normalize(decodeURIComponent(new URL(req.url ?? "/", DEV_HOST).pathname)).replace(/^[/\\]+/, "");
  const file = join("dist", path || "taskpane.html");
  if (!file.startsWith("dist") || !existsSync(file) || !statSync(file).isFile()) {
    res.writeHead(404).end("Not found");
    return;
  }
  res.writeHead(200, { "Content-Type": TYPES[extname(file)] ?? "application/octet-stream", "Cache-Control": "no-store" });
  createReadStream(file).pipe(res);
}).listen(DEV_PORT, () => {
  console.log(`Serving dist/ at ${DEV_HOST}`);
  console.log("Sideload dist/manifest.xml in Excel (Home, Add-ins, More Settings, Upload My Add-in).");
});

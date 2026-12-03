#!/usr/bin/env node
// Fails when a file, a commit message or a commit identity contains something
// that must not reach a public repository.
//
//   node scripts/check-leaks.mjs                    scan the working tree
//   node scripts/check-leaks.mjs --staged           scan what is staged
//   node scripts/check-leaks.mjs --message-file f   scan one commit message
//   node scripts/check-leaks.mjs --range a..b       also scan commits in a range
//   node scripts/check-leaks.mjs --dist dist         scan a built bundle before it ships
//
// Only generic rules live in the repository. Project-specific strings come from
// the gitignored local config (see scripts/lib/load-config.mjs).

import { execFileSync } from "node:child_process";
import { existsSync, readdirSync, readFileSync, statSync } from "node:fs";
import { join, relative } from "node:path";
import {
  checkAuthorEmail,
  formatFinding,
  localRules,
  scanText,
  shouldSkipFile,
} from "./lib/leaks.mjs";
import { loadLocalConfig } from "./lib/load-config.mjs";

const args = process.argv.slice(2);
const flag = (name) => args.includes(name);
const value = (name) => {
  const i = args.indexOf(name);
  return i >= 0 ? args[i + 1] : undefined;
};

function git(...gitArgs) {
  return execFileSync("git", gitArgs, { encoding: "utf8", maxBuffer: 64 * 1024 * 1024 });
}

function readConfig() {
  try {
    return loadLocalConfig()?.raw ?? null;
  } catch {
    console.error("Could not read the local config; the local forbidden-strings check is skipped.");
    return null;
  }
}

function listFiles(dir) {
  const out = [];
  for (const name of readdirSync(dir)) {
    const full = join(dir, name);
    if (statSync(full).isDirectory()) out.push(...listFiles(full));
    else out.push(full);
  }
  return out;
}

const config = readConfig();
const distDir = value("--dist");
const extraRules = localRules(config, { includeHosts: !distDir });
const findings = [];

const messageFile = value("--message-file");
if (distDir) {
  // A built bundle holds the configured API and add-in hosts by design. A dev
  // build also holds the local development address.
  const skip = flag("--allow-dev-host") ? ["local-host"] : [];
  if (!existsSync(distDir)) {
    console.error(`${distDir} does not exist; build first.`);
    process.exit(1);
  }
  for (const full of listFiles(distDir)) {
    const name = relative(".", full);
    if (/\.(?:png|jpe?g|gif|ico|webp|woff2?|ttf|map)$/i.test(name)) continue;
    findings.push(...scanText(readFileSync(full, "utf8"), name, extraRules, skip));
  }
} else if (messageFile) {
  findings.push(...scanText(readFileSync(messageFile, "utf8"), "commit message", extraRules));
} else if (flag("--staged")) {
  const names = git("diff", "--cached", "--name-only", "-z", "--diff-filter=ACMR")
    .split("\0")
    .filter(Boolean);
  for (const name of names) {
    if (shouldSkipFile(name)) continue;
    findings.push(...scanText(git("show", `:${name}`), name, extraRules));
  }
} else {
  const names = git("ls-files", "-z", "--cached", "--others", "--exclude-standard")
    .split("\0")
    .filter(Boolean);
  for (const name of names) {
    if (shouldSkipFile(name) || !existsSync(name)) continue;
    findings.push(...scanText(readFileSync(name, "utf8"), name, extraRules));
  }
}

const range = value("--range");
if (range) {
  const log = git("log", "--format=%H%x1f%ae%x1f%ce%x1f%B%x1e", range).split("\x1e");
  for (const entry of log) {
    if (!entry.trim()) continue;
    const [hash, authorEmail, committerEmail, body] = entry.trim().split("\x1f");
    const short = (hash ?? "").slice(0, 7);
    findings.push(...checkAuthorEmail(authorEmail ?? "", `commit ${short} author`));
    findings.push(...checkAuthorEmail(committerEmail ?? "", `commit ${short} committer`));
    findings.push(...scanText(body ?? "", `commit ${short} message`, extraRules));
  }
}

if (findings.length > 0) {
  console.error("Leak check failed. Remove or replace the flagged content:\n");
  for (const f of findings) console.error("  " + formatFinding(f));
  console.error(
    `\n${findings.length} finding(s). Matched text is not printed on purpose. ` +
      "Project-specific values belong in config/config.local.json, which is gitignored.",
  );
  process.exit(1);
}
console.log("Leak check passed.");

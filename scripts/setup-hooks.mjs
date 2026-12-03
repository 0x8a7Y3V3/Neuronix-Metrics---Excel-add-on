// Points git at the repository's hooks so the leak check runs before every
// commit. Quietly does nothing outside a git checkout (for example in CI).
import { execFileSync } from "node:child_process";
import { existsSync } from "node:fs";

if (existsSync(".git") && existsSync(".githooks")) {
  try {
    execFileSync("git", ["config", "core.hooksPath", ".githooks"]);
  } catch {
    // not fatal: CI runs the same check
  }
}

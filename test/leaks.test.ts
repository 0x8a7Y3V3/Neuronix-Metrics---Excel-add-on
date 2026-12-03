import { describe, expect, it } from "vitest";
import { checkAuthorEmail, formatFinding, localRules, scanText } from "../scripts/lib/leaks.mjs";

// Samples are assembled at run time so this file never contains the very
// strings the leak check exists to catch.
const privateIp = ["10", "77", "0", "21"].join(".");
const homeNet = ["192", "168", "1", "5"].join(".");
const internalHost = ["db", "internal"].join(".");
const stagingWord = "stag" + "ing";
const personalEmail = "someone" + "@" + "gmail.com";
const bearer = "Bear" + "er " + "x".repeat(30);
const assignment = "api_" + "key = '" + "a".repeat(20) + "'";
const serverPath = "/var" + "/www/app";
const loopback = "local" + "host:8000";

const rules = (text: string) => scanText(text, "sample.txt").map((f) => f.rule);

describe("scanText", () => {
  it("passes ordinary code and prose", () => {
    const text = [
      "const origin = 'https://api.example.com';",
      "Contact: 175985846+someone@users.noreply.github.com",
      "Co-Authored-By: Claude <noreply@anthropic.com>",
      "Version 1.2.3 and config.local.json are fine.",
    ].join("\n");
    expect(scanText(text, "sample.txt")).toEqual([]);
  });

  it("flags private addresses and internal hosts", () => {
    expect(rules(`http://${privateIp}:8766/`)).toContain("private-ip");
    expect(rules(homeNet)).toContain("private-ip");
    expect(rules(`host ${internalHost}`)).toContain("internal-hostname");
    expect(rules(loopback)).toContain("local-host");
  });

  it("flags non-production environment names", () => {
    expect(rules(`the ${stagingWord} site`)).toContain("environment-name");
  });

  it("flags secrets and tokens", () => {
    expect(rules(bearer)).toContain("bearer-token");
    expect(rules(assignment)).toContain("secret-assignment");
    expect(rules("-----BEGIN RSA PRIVATE" + " KEY-----")).toContain("private-key");
  });

  it("flags personal email addresses but not no-reply ones", () => {
    expect(rules(personalEmail)).toContain("email-address");
    expect(rules("a@users.noreply.github.com")).not.toContain("email-address");
    expect(rules("noreply@anthropic.com")).not.toContain("email-address");
    expect(rules("someone@example.com")).not.toContain("email-address");
    expect(rules("pw@api.example.com")).not.toContain("email-address");
  });

  it("allows the development address only in its own file", () => {
    expect(scanText(loopback, "scripts/lib/dev-host.mjs")).toEqual([]);
    expect(scanText(loopback, "src/anything.ts").map((f) => f.rule)).toContain("local-host");
    expect(scanText(loopback, "dist/a.js", [], ["local-host"])).toEqual([]);
  });

  it("flags machine paths", () => {
    expect(rules(serverPath)).toContain("local-path");
  });

  it("does not flag private-looking versions in the lockfile", () => {
    const lockLine = '"version": "' + ["10", "1", "2", "3"].join(".") + '"';
    expect(scanText(lockLine, "package-lock.json")).toEqual([]);
  });

  it("reports rule and line but never the matched text", () => {
    const [finding] = scanText(`ok\n${privateIp}\n`, "a.txt");
    expect(finding).toMatchObject({ file: "a.txt", line: 2, rule: "private-ip" });
    expect(JSON.stringify(finding)).not.toContain(privateIp);
    expect(formatFinding(finding!)).toBe("a.txt:2  [private-ip] private or link-local IPv4 address");
  });
});

describe("local rules", () => {
  it("flags strings from the local list, case-insensitively", () => {
    const extra = localRules({ forbiddenStrings: ["Secret-Prefix"] });
    expect(scanText("uses secret-prefix here", "a.txt", extra).map((f) => f.rule)).toContain(
      "forbidden-string",
    );
  });

  it("flags the hosts of the configured API and add-in but not the example hosts", () => {
    const real = localRules({ apiOrigin: "https://data.internal-example.test", addinHost: "https://pane.other-example.test" });
    expect(scanText("calls data.internal-example.test", "a.txt", real)).toHaveLength(1);
    expect(scanText("loads pane.other-example.test", "a.txt", real)).toHaveLength(1);
    expect(localRules({ apiOrigin: "https://api.example.com", addinHost: "https://addin.example.com" })).toHaveLength(0);
  });

  it("leaves the configured hosts out of the dist scan, but keeps forbidden strings", () => {
    const rules = localRules(
      { apiOrigin: "https://data.internal-example.test", forbiddenStrings: ["secret-prefix"] },
      { includeHosts: false },
    );
    expect(rules).toHaveLength(1);
    expect(scanText("calls data.internal-example.test", "dist/a.js", rules)).toEqual([]);
  });

  it("ignores very short strings and bad input", () => {
    expect(localRules({ forbiddenStrings: ["ab", 5, ""] })).toHaveLength(0);
    expect(localRules(null)).toHaveLength(0);
  });
});

describe("checkAuthorEmail", () => {
  it("accepts GitHub no-reply identities", () => {
    expect(checkAuthorEmail("175985846+someone@users.noreply.github.com", "commit abc")).toEqual([]);
    expect(checkAuthorEmail("noreply@anthropic.com", "commit abc")).toEqual([]);
  });

  it("rejects any other email", () => {
    const out = checkAuthorEmail(personalEmail, "commit abc author");
    expect(out).toHaveLength(1);
    expect(out[0]?.rule).toBe("author-email");
  });
});

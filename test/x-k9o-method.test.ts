import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";

const FORBIDDEN = ["then", "constructor", "prototype", "toString", "valueOf", "hasOwnProperty", "__proto__", "toJSON"];
const NAME = /^[a-z][A-Za-z0-9]*\.[a-z][A-Za-z0-9]*$/;
const HTTP = new Set(["get", "put", "post", "delete", "options", "head", "patch", "trace"]);

// Minimal line reader: path keys sit at two spaces of indent, methods at four, method fields at six.
function operations(): { route: string; operationId: string; method: string | undefined }[] {
  const lines = readFileSync(new URL("../openapi.yaml", import.meta.url), "utf8").split("\n");
  const ops: { route: string; operationId: string; method: string | undefined }[] = [];
  let inPaths = false;
  let path = "";
  let verb = "";
  let current: { route: string; operationId: string; method: string | undefined } | undefined;
  for (const line of lines) {
    if (/^\S/.test(line)) inPaths = line.startsWith("paths:");
    if (!inPaths) continue;
    let m = line.match(/^ {2}(\/\S*):\s*$/);
    if (m) { path = m[1] ?? ""; current = undefined; continue; }
    m = line.match(/^ {4}([a-z]+):\s*$/);
    if (m && HTTP.has(m[1] ?? "")) {
      verb = m[1] ?? "";
      current = { route: `${verb.toUpperCase()} ${path}`, operationId: "", method: undefined };
      ops.push(current);
      continue;
    }
    if (!current) continue;
    m = line.match(/^ {6}operationId:\s*(\S+)\s*$/);
    if (m) current.operationId = m[1] ?? "";
    m = line.match(/^ {6}x-k9o-method:\s*"?([^"\s]+)"?\s*$/);
    if (m) current.method = m[1];
  }
  return ops;
}

describe("every operation declares a handle method", () => {
  const ops = operations();

  test("the spec has operations", () => {
    expect(ops.length).toBeGreaterThan(0);
  });

  for (const op of ops) {
    test(`${op.route}: x-k9o-method is declared, well formed and not reserved`, () => {
      expect(op.method).toBeDefined();
      expect(op.method).toMatch(NAME);
      const [group, verb] = (op.method ?? ".").split(".");
      expect(FORBIDDEN).not.toContain(group);
      expect(FORBIDDEN).not.toContain(verb);
    });
  }

  test("no two operations share a name", () => {
    const names = ops.map((o) => o.method);
    expect(new Set(names).size).toBe(names.length);
  });
});

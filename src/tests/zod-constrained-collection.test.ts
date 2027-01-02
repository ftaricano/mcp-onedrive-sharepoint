import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createRequire } from "node:module";
import { CompleteResultSchema } from "@modelcontextprotocol/sdk/types.js";

const require = createRequire(import.meta.url);

interface SafeParseFailure {
  success: false;
  error: { issues: Array<{ code: string }> };
}
interface SafeParseSuccess {
  success: true;
  data: unknown;
}
type SafeParseResult = SafeParseSuccess | SafeParseFailure;

interface ZodV4Module {
  array: (el: unknown) => { max: (n: number) => { safeParse: (v: unknown) => SafeParseResult } };
  string: () => { refine: (fn: (s: string) => boolean) => unknown };
}

/**
 * Regression tests for GHSA-mrhx-c7xc-m3w5 (Zod < 4.6.6: memory exhaustion
 * while validating oversized constrained collections).
 *
 * Before zod@4.6.6 (e.g. zod@3.25.76 on base), z.array(...).max(N) iterated
 * over every element of an oversized input array before checking the max
 * length constraint, allocating one issue per invalid element (5001 issues on
 * a 5000-item input) and running element validators 5000 times.
 *
 * From zod@4.6.6 onward, the collection size check short-circuits before
 * validating elements, emitting a single `too_big` issue and 0 element checks.
 */
test("GHSA-mrhx-c7xc-m3w5: SDK CompleteResultSchema short-circuits oversized constrained arrays before validating elements", () => {
  const oversizedInvalid = Array.from({ length: 5000 }, (_, i) => i);
  const start = performance.now();
  const result = CompleteResultSchema.safeParse({
    completion: { values: oversizedInvalid },
  });
  const elapsedMs = performance.now() - start;

  assert.equal(result.success, false);
  assert.equal(
    result.error.issues.length,
    1,
    `Expected single too_big issue (short-circuit before element validation), got ${result.error.issues.length} issues`,
  );
  assert.equal(result.error.issues[0]?.code, "too_big");
  assert.ok(elapsedMs < 1000, `Expected fast rejection (< 1000ms), took ${elapsedMs.toFixed(2)}ms`);
});

test("GHSA-mrhx-c7xc-m3w5: zod/v4 constrained array rejects oversized input with 0 element checks and bounded memory/time", () => {
  const z4 = require("zod/v4") as ZodV4Module;
  const oversizedInvalid = Array.from({ length: 5000 }, (_, i) => i);

  const rInvalid = z4.array(z4.string()).max(10).safeParse(oversizedInvalid);
  assert.equal(rInvalid.success, false);
  assert.equal(
    rInvalid.error.issues.length,
    1,
    `Expected 1 too_big issue on oversized invalid array, got ${rInvalid.error.issues.length}`,
  );
  assert.equal(rInvalid.error.issues[0]?.code, "too_big");

  const oversizedValid = Array.from({ length: 5000 }, (_, i) => `item-${i}`);
  let elementChecks = 0;
  const countedSchema = z4
    .array(
      z4.string().refine(() => {
        elementChecks++;
        return true;
      }),
    )
    .max(10);

  const rValid = countedSchema.safeParse(oversizedValid);
  assert.equal(rValid.success, false);
  assert.equal(rValid.error.issues.length, 1);
  assert.equal(rValid.error.issues[0]?.code, "too_big");
  assert.equal(
    elementChecks,
    0,
    `Expected 0 element validations on oversized constrained array, got ${elementChecks}`,
  );

  // Bounded-memory (128 MiB) & bounded-time (5s) subprocess verification
  const probeScript = `
    import * as z4 from "zod/v4";
    const data = Array.from({ length: 20000 }, (_, i) => i);
    const t0 = performance.now();
    const res = z4.array(z4.string()).max(10).safeParse(data);
    const dt = performance.now() - t0;
    console.log(JSON.stringify({
      ok: !res.success && res.error.issues.length === 1 && res.error.issues[0]?.code === "too_big",
      issues: res.success ? 0 : res.error.issues.length,
      code: res.success ? null : res.error.issues[0]?.code,
      ms: Math.round(dt * 100) / 100,
    }));
  `;
  const raw = execFileSync(
    process.execPath,
    ["--max-old-space-size=128", "--input-type=module", "-e", probeScript],
    { encoding: "utf8", timeout: 5000 },
  ).trim();
  const parsed = JSON.parse(raw) as {
    ok: boolean;
    issues: number;
    code: string | null;
    ms: number;
  };
  assert.equal(parsed.ok, true, `Expected bounded subprocess probe to short-circuit, got ${raw}`);
  assert.equal(parsed.issues, 1);
  assert.equal(parsed.code, "too_big");
  assert.ok(parsed.ms < 1000, `Expected bounded probe < 1000ms, got ${parsed.ms}ms`);
});

/*
 * Cross-implementation round-trip check.
 *
 * For each fixture .inc file, run it through a read->write round-trip in each
 * available implementation (JavaScript inccsv, Python inccsv, Julia IncCSV.jl),
 * then re-parse every output with the JS parser and assert the parsed result is
 * equivalent to the original. CSV cell values are compared numeric-tolerantly
 * (CSV does not define numeric formatting, so "22" == "22.0").
 *
 * External tools are located via env vars so this file stays committable:
 *   INTEROP_FIXTURES, INTEROP_OUT, PY_BIN, PY_SCRIPT, JULIA_BIN, JL_SCRIPT
 *
 * Run via test/interop/run.sh.
 */

import { readFileSync, writeFileSync, readdirSync } from "node:fs";
import { execFileSync } from "node:child_process";
import { join, basename } from "node:path";
import { parseInc, writeInc } from "inccsv";

const env = process.env;
const FIXTURES = env.INTEROP_FIXTURES;
const OUT = env.INTEROP_OUT;

const looksNumeric = (v) =>
  typeof v === "number" || (typeof v === "string" && /^[-+]?\d+(\.\d+)?$/.test(v.trim()));
const leafEqual = (a, b) =>
  looksNumeric(a) && looksNumeric(b) ? Number(a) === Number(b) : String(a) === String(b);

function deepEqual(a, b, path = "") {
  const isObj = (x) => x !== null && typeof x === "object" && !Array.isArray(x);
  if (isObj(a) && isObj(b)) {
    const ka = Object.keys(a).sort();
    const kb = Object.keys(b).sort();
    if (ka.length !== kb.length || ka.some((k, i) => k !== kb[i])) {
      return `keys differ at ${path || "<root>"}: [${ka}] vs [${kb}]`;
    }
    for (const k of ka) {
      const r = deepEqual(a[k], b[k], `${path}.${k}`);
      if (r !== true) return r;
    }
    return true;
  }
  if (Array.isArray(a) && Array.isArray(b)) {
    if (a.length !== b.length) return `length differs at ${path}: ${a.length} vs ${b.length}`;
    for (let i = 0; i < a.length; i++) {
      const r = deepEqual(a[i], b[i], `${path}[${i}]`);
      if (r !== true) return r;
    }
    return true;
  }
  return leafEqual(a, b)
    ? true
    : `value differs at ${path}: ${JSON.stringify(a)} vs ${JSON.stringify(b)}`;
}

/** Compare two parsed INC files (metadata + columns + rows). */
function sameFile(base, other) {
  for (const key of ["metadata", "columns", "rows"]) {
    const r = deepEqual(base[key], other[key], key);
    if (r !== true) return r;
  }
  return true;
}

const impls = [
  {
    name: "JavaScript",
    run: (inp, out) => writeFileSync(out, writeInc(parseInc(readFileSync(inp, "utf8")))),
    available: true,
  },
  {
    name: "Python",
    run: (inp, out) => execFileSync(env.PY_BIN, [env.PY_SCRIPT, inp, out], { stdio: "pipe" }),
    available: !!env.PY_BIN && !!env.PY_SCRIPT,
  },
  {
    name: "Julia",
    run: (inp, out) => execFileSync(env.JULIA_BIN, [env.JL_SCRIPT, inp, out], { stdio: "pipe" }),
    available: !!env.JULIA_BIN && !!env.JL_SCRIPT,
  },
];

const fixtures = readdirSync(FIXTURES).filter((f) => f.endsWith(".inc"));
let failures = 0;

for (const fixture of fixtures) {
  const inp = join(FIXTURES, fixture);
  const base = parseInc(readFileSync(inp, "utf8"));
  console.log(`\n=== ${fixture} ===`);

  for (const impl of impls) {
    if (!impl.available) {
      console.log(`  ${impl.name.padEnd(11)} SKIP (tool not configured)`);
      continue;
    }
    const out = join(OUT, `${basename(fixture, ".inc")}.${impl.name.toLowerCase()}.inc`);
    try {
      impl.run(inp, out);
      const result = sameFile(base, parseInc(readFileSync(out, "utf8")));
      if (result === true) {
        console.log(`  ${impl.name.padEnd(11)} OK   round-trip preserved metadata + table`);
      } else {
        console.log(`  ${impl.name.padEnd(11)} FAIL ${result}`);
        failures++;
      }
    } catch (e) {
      console.log(
        `  ${impl.name.padEnd(11)} ERROR ${e.stderr ? e.stderr.toString().trim() : e.message}`
      );
      failures++;
    }
  }
}

console.log(`\n${failures === 0 ? "ALL ROUND-TRIPS CONSISTENT" : `${failures} failure(s)`}`);
process.exit(failures === 0 ? 0 : 1);

// Baseline: recompute the untouched template and compare every formula cell
// with the values Excel stored in the workbook.
// Usage: node tests/baseline.mjs <model.json> <cached.json>
import fs from 'node:fs';
import zlib from 'node:zlib';
const readJson = (f) => JSON.parse(f.endsWith('.gz') ? zlib.gunzipSync(fs.readFileSync(f)).toString('utf8') : fs.readFileSync(f, 'utf8'));
import { Workbook } from '../app/js/engine.js';
import { norm, normRef, same, relDiff } from './compare-lib.mjs';

const model = readJson(process.argv[2]);
const cached = readJson(process.argv[3]);
const t0 = Date.now();
const wb = new Workbook(model);
const t1 = Date.now();
wb.recalc();
const t2 = Date.now();
console.log(`build ${t1 - t0}ms, recalc ${t2 - t1}ms, formula cells ${wb.plan.length}, cycles ${wb.cyclic.length}`);

const colName = (c) => { let s = ''; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
let total = 0, bad = 0, maxRel = 0;
const fails = [];
wb.sheetNames.forEach((name, si) => {
  const ref = cached[name] || {};
  for (const [pos] of wb.formulaAt[si]) {
    const nc = wb.ncols[si];
    const r = Math.floor(pos / nc), c = pos % nc;
    const addr = colName(c) + r;
    total++;
    const a = norm(wb.vals[si][pos]), b = normRef(ref[addr]);
    maxRel = Math.max(maxRel, relDiff(a, b));
    if (!same(a, b)) { bad++; if (fails.length < 60) fails.push(`${name}!${addr}  engine=${JSON.stringify(a)} excel=${JSON.stringify(b)}  f=${wb.formulaText(si, r, c)}`); }
  }
});
console.log(`checked ${total}, mismatches ${bad}, max relative diff ${maxRel}`);
fails.forEach(f => console.log('  ' + f));
process.exit(bad ? 1 : 0);

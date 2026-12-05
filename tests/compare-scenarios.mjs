// Compare the engine against LibreOffice-recalculated scenario references.
// Usage: node tests/compare-scenarios.mjs <model.json> <scenario.json>...
import fs from 'node:fs';
import zlib from 'node:zlib';
const readJson = (f) => JSON.parse(f.endsWith('.gz') ? zlib.gunzipSync(fs.readFileSync(f)).toString('utf8') : fs.readFileSync(f, 'utf8'));
import { Workbook, errFromCode } from '../app/js/engine.js';
import { norm, normRef, same, relDiff } from './compare-lib.mjs';

const model = readJson(process.argv[2]);
const wb = new Workbook(model);
const colIdx = (s) => [...s].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
const parseAddr = (a) => { const m = /^([A-Z]+)(\d+)$/.exec(a); return [parseInt(m[2], 10), colIdx(m[1])]; };
const colName = (c) => { let s = ''; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };

// largest |number| among the cells a formula reads (current values)
function operandMag(si, pos) {
  const nc = wb.ncols[si];
  let m = 0;
  wb._resolveRefs(si, Math.floor(pos / nc), pos % nc, wb.fns[wb.formulaAt[si].get(pos)].refs, (s2, r1, c1, r2, c2) => {
    const vv = wb.vals[s2], snc = wb.ncols[s2];
    for (let rr = r1; rr <= r2; rr++) for (let cc = c1; cc <= c2; cc++) { const x = vv[rr * snc + cc]; if (typeof x === 'number' && Math.abs(x) > m) m = Math.abs(x); }
  });
  return m;
}
let exact = 0, relTol = 0, noiseTol = 0;
const sameX = (a, b, si, pos) => {
  if (a.t === b.t && a.v === b.v) { exact++; return true; }
  if (same(a, b)) { relTol++; return true; }
  if (a.t === 'n' && b.t === 'n' && same(a, b, 1e-9, operandMag(si, pos))) { noiseTol++; return true; }
  return false;
};
const toEngine = (v) => { const n = normRef(v); return n.t === 'e' ? errFromCode(n.v) : n.t === 's' && n.v === '' && v === null ? '' : n.v; };

// Documented places where LibreOffice (the reference) differs from Excel and the
// engine follows Excel. Anything else is a real mismatch.
function knownDeviation(a, b, f) {
  // Excel returns a real boolean (FALSE); LibreOffice has no boolean type and returns 0
  if (a.t === 'b' && b.t === 'n' && (a.v ? 1 : 0) === b.v) return 'boolean-type';
  // error op error: Excel propagates the left operand's error, LibreOffice the right one
  if (a.t === 'e' && b.t === 'e' && /^\{[^}]+\}[-+*/]\{[^}]+\}$/.test(f)) return 'error-precedence';
  // x/(base)^n where the power underflows to 0: Excel #DIV/0!, LibreOffice #NUM!
  if (a.t === 'e' && a.v === '#DIV/0!' && b.t === 'e' && b.v === '#NUM!' && /\)\^/.test(f)) return 'power-underflow';
  return null;
}

let allBad = 0;
const summary = [];
for (const file of process.argv.slice(3)) {
  const sc = readJson(file);
  const inputs = wb.sheetNames.map(() => new Map());
  for (const [sheet, cells] of Object.entries(sc.inputs)) {
    const si = wb.sheetIndex(sheet);
    for (const [addr, v] of Object.entries(cells)) { const [r, c] = parseAddr(addr); inputs[si].set(wb.pos(si, r, c), v === null ? undefined : v); }
  }
  wb.setInputs(inputs);
  wb.recalc();
  exact = 0; relTol = 0; noiseTol = 0;
  let total = 0, bad = 0, maxRel = 0, nonzero = 0, errs = 0;
  const fails = [];
  wb.sheetNames.forEach((name, si) => {
    const ref = sc.ref[name];
    const nc = wb.ncols[si];
    for (const [pos] of wb.formulaAt[si]) {
      const r = Math.floor(pos / nc), c = pos % nc;
      const addr = colName(c) + r;
      total++;
      const a = norm(wb.vals[si][pos]), b = normRef(ref[addr]);
      if (b.t === 'n' && b.v !== 0) nonzero++;
      if (b.t === 'e') errs++;
      maxRel = Math.max(maxRel, relDiff(a, b));
      if (!sameX(a, b, si, pos)) { bad++; if (fails.length < 25) fails.push(`${name}!${addr} engine=${JSON.stringify(a)} ref=${JSON.stringify(b)} f=${wb.formulaText(si, r, c)}`); }
    }
  });
  // Per-formula check: load LibreOffice's values into every formula cell, then
  // evaluate each formula once against them and compare with LibreOffice's result.
  wb.sheetNames.forEach((name, si) => {
    const ref = sc.ref[name], nc = wb.ncols[si];
    for (const [pos] of wb.formulaAt[si]) { const addr = colName(pos % nc) + Math.floor(pos / nc); wb.vals[si][pos] = toEngine(ref[addr]); }
  });
  let lbad = 0, lknown = 0;
  const lfails = [];
  const rt = wb._rt;
  const V = (s2, r, c) => wb.vals[s2][r * wb.ncols[s2] + c];
  const G = (s2, r1, c1, r2, c2) => ({ __range: true, s: s2, r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) });
  for (const [si, pos, r, c, f] of wb.plan) {
    let v = f(rt.R, rt.F, rt.E, rt.B, rt.X, rt.D, wb, si, r, c, V, G);
    if (typeof v === 'number' && !isFinite(v)) v = errFromCode('#NUM!');
    const a = norm(v), b = normRef(sc.ref[wb.sheetNames[si]][colName(c) + r]);
    if (!sameX(a, b, si, pos)) {
      const why = knownDeviation(a, b, wb.formulaText(si, r, c));
      if (why) { lknown++; if (lfails.length < 25) lfails.push(`KNOWN(${why}) ${wb.sheetNames[si]}!${colName(c)}${r}`); continue; }
      lbad++; if (lfails.length < 25) lfails.push(`${wb.sheetNames[si]}!${colName(c)}${r} engine=${JSON.stringify(a)} ref=${JSON.stringify(b)} f=${wb.formulaText(si, r, c)}`);
    }
  }
  allBad += lbad;
  const line = `${file.split('/').pop()} [${sc.kind}] exact=${exact} within1e-9=${relTol} within-operand-noise=${noiseTol} cells=${total} nonzero=${nonzero} errors=${errs} per-formula mismatches=${lbad} known-LibreOffice-deviations=${lknown} end-to-end mismatches=${bad} maxRel=${maxRel.toExponential(2)}`;
  lfails.forEach(f => console.log('   LOCAL ' + f));
  summary.push(line);
  console.log(line);
  fails.forEach(f => console.log('   ' + f));
}
console.log(allBad ? `FAILED: ${allBad} mismatches` : 'ALL SCENARIOS MATCH');
process.exit(allBad ? 1 : 0);

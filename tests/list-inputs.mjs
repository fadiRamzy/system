// List every non-formula cell that any formula reads (directly or through a range).
// Usage: node tests/list-inputs.mjs <model.json> <out.json>
import fs from 'node:fs';
import { Workbook } from '../app/js/engine.js';

const model = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
const wb = new Workbook(model);
const colName = (c) => { let s = ''; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
const inputs = wb.sheetNames.map(() => new Map());
wb.formulaAt.forEach((fmap, si) => {
  const nc = wb.ncols[si];
  for (const [pos, tid] of fmap) {
    const r = Math.floor(pos / nc), c = pos % nc;
    wb._resolveRefs(si, r, c, wb.fns[tid].refs, (s, r1, c1, r2, c2) => {
      const snc = wb.ncols[s];
      for (let rr = r1; rr <= r2; rr++) for (let cc = c1; cc <= c2; cc++) {
        if (rr < 1 || cc < 1) continue;
        const p = rr * snc + cc;
        if (!wb.formulaAt[s].has(p)) inputs[s].set(colName(cc) + rr, wb.base[s][p] ?? null);
      }
    });
  }
});
const out = {};
let n = 0;
wb.sheetNames.forEach((name, si) => { out[name] = Object.fromEntries(inputs[si]); n += inputs[si].size; });
fs.writeFileSync(process.argv[3], JSON.stringify(out));
const kinds = {};
for (const sh of Object.values(out)) for (const v of Object.values(sh)) { const k = v === null ? 'blank' : typeof v; kinds[k] = (kinds[k] || 0) + 1; }
console.log('referenced non-formula cells', n, kinds);
wb.sheetNames.forEach((name) => console.log('  ', name, Object.keys(out[name]).length));

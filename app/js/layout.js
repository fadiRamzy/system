// Sheet geometry and style translation shared by the screen grid and printing.
import { formatValue } from './format.js';
import { isErr } from './engine.js';

export const colName = (c) => { let s = ''; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
export const colIndex = (s) => [...s].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
export function parseAddr(a) { const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(a); return m ? { r: parseInt(m[2], 10), c: colIndex(m[1]) } : null; }
export function parseRange(ref) {
  const [a, b] = ref.replace(/\$/g, '').split(':');
  const p = parseAddr(a), q = parseAddr(b || a);
  return { r1: Math.min(p.r, q.r), c1: Math.min(p.c, q.c), r2: Math.max(p.r, q.r), c2: Math.max(p.c, q.c) };
}

const MDW = 7; // maximum digit width of Calibri 11 at 96 dpi
export const widthToPx = (w) => Math.trunc(((256 * w + Math.trunc(128 / MDW)) / 256) * MDW);
export const ptToPx = (pt) => pt * 96 / 72;

export class SheetLayout {
  constructor(sheet, si) {
    this.sheet = sheet; this.si = si;
    this.rtl = sheet.rtl;
    this.nrows = sheet.dim[0]; this.ncols = sheet.dim[1];
    // columns
    const dcw = sheet.dflt.colW ? widthToPx(sheet.dflt.colW) : widthToPx(sheet.dflt.base + 0.43);
    this.colW = new Float64Array(this.ncols + 2).fill(dcw);
    this.colHidden = new Uint8Array(this.ncols + 2);
    for (const c of sheet.cols) {
      for (let k = c.min; k <= Math.min(c.max, this.ncols + 1); k++) {
        if (c.w !== null && c.w !== undefined) this.colW[k] = widthToPx(c.w);
        if (c.hidden) this.colHidden[k] = 1;
      }
    }
    // rows
    this.rowH = new Float64Array(this.nrows + 2).fill(ptToPx(sheet.dflt.rowH));
    for (const [r, h] of Object.entries(sheet.rowH)) if (+r <= this.nrows + 1) this.rowH[+r] = ptToPx(h);
    this.rowHiddenBase = new Uint8Array(this.nrows + 2);
    for (const r of sheet.hiddenRows) if (r <= this.nrows + 1) this.rowHiddenBase[r] = 1;
    this.rowFiltered = new Uint8Array(this.nrows + 2);
    // merges
    this.merges = sheet.merges.map(parseRange);
    this.mergeAt = new Map();   // anchor key -> merge
    this.coveredBy = new Map(); // covered key -> merge
    for (const m of this.merges) {
      for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) {
        const k = r * 100000 + c;
        if (r === m.r1 && c === m.c1) this.mergeAt.set(k, m); else this.coveredBy.set(k, m);
      }
    }
    this.recompute();
  }
  rowVisible(r) { return !this.rowHiddenBase[r] && !this.rowFiltered[r]; }
  colVisible(c) { return !this.colHidden[c]; }
  recompute() {
    const n = this.nrows + 1;
    this.rowTop = new Float64Array(n + 1);
    for (let r = 1; r <= n; r++) this.rowTop[r] = this.rowTop[r - 1] + (r === 1 ? 0 : (this.rowVisible(r - 1) ? this.rowH[r - 1] : 0));
    // rowTop[r] = y of row r's top edge (row 1 at 0)
    this.totalH = this.rowTop[n] + (this.rowVisible(n) ? this.rowH[n] : 0);
    const m = this.ncols + 1;
    this.colLeft = new Float64Array(m + 1);
    for (let c = 2; c <= m; c++) this.colLeft[c] = this.colLeft[c - 1] + (this.colVisible(c - 1) ? this.colW[c - 1] : 0);
    this.totalW = this.colLeft[m] + (this.colVisible(m) ? this.colW[m] : 0);
  }
  h(r) { return this.rowVisible(r) ? this.rowH[r] : 0; }
  w(c) { return this.colVisible(c) ? this.colW[c] : 0; }
  rowAt(y) { // first row whose bottom > y
    let lo = 1, hi = this.nrows + 1;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (this.rowTop[mid] + this.h(mid) <= y) lo = mid + 1; else hi = mid; }
    return lo;
  }
  colAt(x) {
    let lo = 1, hi = this.ncols + 1;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (this.colLeft[mid] + this.w(mid) <= x) lo = mid + 1; else hi = mid; }
    return lo;
  }
  merge(r, c) { return this.mergeAt.get(r * 100000 + c); }
  covered(r, c) { return this.coveredBy.get(r * 100000 + c); }
}

// ------------------------------------------------------------- styles → CSS
const BORDER = {
  hair: [1, 'dotted'], thin: [1, 'solid'], dotted: [1, 'dotted'], dashed: [1, 'dashed'], dashDot: [1, 'dashed'],
  dashDotDot: [1, 'dashed'], slantDashDot: [2, 'dashed'], medium: [2, 'solid'], mediumDashed: [2, 'dashed'],
  mediumDashDot: [2, 'dashed'], mediumDashDotDot: [2, 'dashed'], thick: [3, 'solid'], double: [3, 'double'],
};
export function borderSpec(b) {
  if (!b) return null;
  const s = BORDER[b[0]] || [1, 'solid'];
  return { w: s[0], style: s[1], color: b[1] || '#000000', rank: s[0] * 10 + (s[1] === 'solid' ? 2 : s[1] === 'double' ? 3 : 1) };
}
const FONT_FALLBACK = "'Segoe UI', Tahoma, Arial, sans-serif";
export function fontFamily(fn) {
  if (!fn) return "Calibri, Carlito, " + FONT_FALLBACK;
  if (fn === 'Calibri') return "Calibri, Carlito, " + FONT_FALLBACK;
  return `'${fn}', ${FONT_FALLBACK}`;
}

// One CSS class per workbook style: font, colour, vertical alignment. Fills and
// borders are applied per cell (they can be overridden by conditional formats).
export function buildStyleCss(styles, prefix) {
  const out = [];
  styles.forEach((st, i) => {
    const d = [];
    d.push(`font-family:${fontFamily(st.fn)}`);
    d.push(`font-size:calc(var(--z, 1) * ${ptToPx(st.sz || 11).toFixed(2)}px)`);
    if (st.b) d.push('font-weight:700');
    if (st.i) d.push('font-style:italic');
    if (st.u) d.push('text-decoration:underline');
    if (st.fc) d.push(`color:${st.fc}`);
    const v = st.v === 'center' ? 'center' : st.v === 'top' ? 'flex-start' : 'flex-end';
    d.push(`align-items:${v}`);
    out.push(`${prefix} .t${i}{${d.join(';')}}`);
  });
  return out.join('\n');
}

// Horizontal alignment of a value in a cell, as Excel does it.
// RTL sheets mirror the General alignment (text starts at the right, numbers at the left).
export function hAlign(st, v, rtl) {
  let h = st && st.h;
  if (!h || h === 'general') {
    if (typeof v === 'number' || isErr(v) || typeof v === 'boolean') h = (typeof v === 'number') ? 'right' : 'center';
    else h = 'left';
    if (rtl && h !== 'center') h = h === 'left' ? 'right' : 'left';
    return h;
  }
  if (h === 'centerContinuous' || h === 'distributed' || h === 'justify') return 'center';
  if (h === 'fill') return rtl ? 'right' : 'left';
  return h;
}

export function displayOf(v, st) {
  return formatValue(v, (st && st.nf) || 'General');
}

// Printing that follows each sheet's Excel page setup: print area, paper,
// orientation, margins, scale / fit-to-page, manual breaks, centring, footer,
// down-then-over page order. Pages are laid out explicitly (one DOM page per
// printed page) so the browser never splits a table on its own.
import { borderSpec, hAlign, parseRange } from './layout.js';
import { cellLook, esc, textWidth, centerSpanEnd } from './grid.js';
import { chartSvg, anchorBox } from './charts.js';

const PAPER = { 1: [8.5, 11], 5: [8.5, 14], 8: [297 / 25.4, 420 / 25.4], 9: [210 / 25.4, 297 / 25.4], 11: [148 / 25.4, 210 / 25.4] };
const PAPER_CSS = { 1: 'letter', 5: 'legal', 8: 'A3', 9: 'A4', 11: 'A5' };
const DPI = 96;

export function pageSetup(sheet, override) {
  const p = sheet.page || {};
  const paper = +(p.paperSize || 1);
  let [pw, ph] = PAPER[paper] || PAPER[1];
  const orient = (override && override.orientation) || p.orientation || 'portrait';
  if (orient === 'landscape') [pw, ph] = [ph, pw];
  const m = p.margins || { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };
  return {
    paper, pw, ph, orient, m, hCentered: !!p.hCentered, vCentered: !!p.vCentered,
    scale: p.scale ? +p.scale : 100, fit: !!p.fitToPage,
    fitW: p.fitToWidth !== undefined ? +p.fitToWidth : 1, fitH: p.fitToHeight !== undefined ? +p.fitToHeight : 1,
    order: p.pageOrder || 'downThenOver', footer: sheet.footer,
  };
}

// Rows that begin a table in the draft (column C "راس جدول" … "نهاية جدول").
function tableHeaders(ctx, si, area) {
  const map = new Map();
  let head = null;
  for (let r = area.r1; r <= area.r2; r++) {
    for (let c = 1; c <= Math.min(5, ctx.layouts[si].ncols); c++) {
      const v = ctx.wb.get(si, r, c);
      if (v === 'راس جدول') head = r;
      else if (v === 'نهاية جدول') { if (head !== null) map.set(r, head); head = null; break; }
    }
    if (head !== null && r > head) map.set(r, head);
  }
  return map;
}

// Compute page bands for a sheet.
export function paginate(ctx, si, opts = {}) {
  const sheet = ctx.model.sheets[si], L = ctx.layouts[si];
  const ps = pageSetup(sheet, opts);
  const area = sheet.printArea ? parseRange(sheet.printArea) : { r1: 1, c1: 1, r2: sheet.dim[0], c2: sheet.dim[1] };
  const rows = [], cols = [];
  for (let r = area.r1; r <= area.r2; r++) if (L.rowVisible(r)) rows.push(r);
  for (let c = area.c1; c <= area.c2; c++) if (L.colVisible(c)) cols.push(c);
  const ftBand = !ps.footer && ps.m.bottom < 0.3 ? 0.3 : 0; // room for the page number
  const availW = (ps.pw - ps.m.left - ps.m.right) * DPI;
  const availH = (ps.ph - ps.m.top - ps.m.bottom - ftBand) * DPI;
  const totW = cols.reduce((a, c) => a + L.colW[c], 0), totH = rows.reduce((a, r) => a + L.rowH[r], 0);
  let s;
  if (opts.fitWidth) s = Math.min(1, availW / Math.max(1, totW));
  else if (ps.fit && !opts.scale) {
    const sw = ps.fitW ? (ps.fitW * availW) / Math.max(1, totW) : Infinity;
    const sh = ps.fitH ? (ps.fitH * availH) / Math.max(1, totH) : Infinity;
    s = Math.min(1, sw, sh);
    s = Math.max(0.1, Math.floor(s * 100) / 100);
  } else s = (opts.scale || ps.scale) / 100;
  const rowBreaks = new Set(opts.fitWidth ? [] : sheet.rowBreaks), colBreaks = new Set(opts.fitWidth ? [] : sheet.colBreaks);
  const heads = sheet.name === 'مسودة التسليم' || opts.repeatTables ? tableHeaders(ctx, si, area) : new Map();
  // column bands
  const colBands = [];
  let cur = [], w = 0;
  for (const c of cols) {
    const cw = L.colW[c] * s;
    if (cur.length && (w + cw > availW + 0.01)) { colBands.push(cur); cur = []; w = 0; }
    cur.push(c); w += cw;
    if (colBreaks.has(c)) { colBands.push(cur); cur = []; w = 0; }
  }
  if (cur.length) colBands.push(cur);
  // row bands (with a repeated table header when a page starts inside a table)
  const rowBands = [];
  cur = []; let hgt = 0; let repeat = null;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const rh = L.rowH[r] * s;
    if (cur.length && hgt + rh > availH + 0.01) {
      rowBands.push({ rows: cur, repeat });
      const h = heads.get(r);
      repeat = h !== undefined && h !== r && L.rowVisible(h) ? h : null;
      cur = []; hgt = repeat ? L.rowH[repeat] * s : 0;
    }
    cur.push(r); hgt += rh;
    if (rowBreaks.has(r)) {
      rowBands.push({ rows: cur, repeat });
      const nx = rows[i + 1];
      const h = nx !== undefined ? heads.get(nx) : undefined;
      repeat = h !== undefined && h !== nx && L.rowVisible(h) ? h : null;
      cur = []; hgt = repeat ? L.rowH[repeat] * s : 0;
    }
  }
  if (cur.length) rowBands.push({ rows: cur, repeat });
  const pages = [];
  if (ps.order === 'overThenDown') { for (const rb of rowBands) for (const cb of colBands) pages.push({ rb, cb }); }
  else { for (const cb of colBands) for (const rb of rowBands) pages.push({ rb, cb }); }
  // Like Excel, pages with nothing to print (no value, fill, border or drawing) are skipped.
  const kept = pages.filter(pg => pageHasContent(ctx, si, L, sheet, pg.rb.rows, pg.cb));
  return { ps, s, pages: kept.length ? kept : pages.slice(0, 1), availW, availH, ftBand, area };
}

function footerHtml(text, page, total, sheetName) {
  if (!text) return null;
  const secs = { L: '', C: '', R: '' };
  let cur = 'C';
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '&') {
      const n = text[i + 1];
      if (n === 'L' || n === 'C' || n === 'R') { cur = n; i++; continue; }
      if (n === 'P') { secs[cur] += page; i++; continue; }
      if (n === 'N') { secs[cur] += total; i++; continue; }
      if (n === 'A') { secs[cur] += sheetName; i++; continue; }
      if (n === 'D') { secs[cur] += new Date().toLocaleDateString(); i++; continue; }
      if (n === 'T') { secs[cur] += new Date().toLocaleTimeString(); i++; continue; }
      if (n === '&') { secs[cur] += '&'; i++; continue; }
      if (n === '"') { const j = text.indexOf('"', i + 2); i = j; continue; }
      const m = /^\d+/.exec(text.slice(i + 1));
      if (m) { i += m[0].length; continue; }
      i++; continue;
    }
    secs[cur] += ch;
  }
  return secs;
}

function addSeg(map, pos, bw, spec, a, b) {
  const key = pos.toFixed(3) + '|' + bw.toFixed(3) + '|' + spec.style + '|' + spec.color;
  let l = map.get(key); if (!l) map.set(key, (l = []));
  l.push([a, b]);
}
function mergeRuns(list) {
  list.sort((p, q) => p[0] - q[0]);
  const out = [];
  for (const [a, b] of list) {
    const last = out[out.length - 1];
    if (last && a <= last[1] + 0.01) { if (b > last[1]) last[1] = b; }
    else out.push([a, b]);
  }
  return out;
}

function pageHasContent(ctx, si, L, sheet, rows, cols) {
  const r1 = rows[0], r2 = rows[rows.length - 1], c1 = cols[0], c2 = cols[cols.length - 1];
  for (const d of sheet.drawings || []) {
    const a = anchorBox(L, d);
    if (a.r2 >= r1 && a.r1 <= r2 && a.c2 >= c1 && a.c1 <= c2) return true;
  }
  for (const r of rows) for (const c of cols) {
    const cov = L.covered(r, c);
    const ar = cov ? cov.r1 : r, ac = cov ? cov.c1 : c;
    const look = cellLook(ctx, si, ar, ac);
    const v = ctx.wb.get(si, ar, ac);
    if (look.text !== '' || look.bg || (v !== undefined && v !== null && v !== '') || ctx.wb.isFormula(si, ar, ac)) return true;
    const st = look.st;
    if (st && (st.bt || st.bb || st.bl || st.br)) return true;
    if (cov) { const own = cellLook(ctx, si, r, c).st; if (own && (own.bt || own.bb || own.bl || own.br)) return true; }
  }
  return false;
}

// Render one sheet's pages as HTML strings.
export function renderSheetPages(ctx, si, opts, numbering) {
  const sheet = ctx.model.sheets[si], L = ctx.layouts[si];
  const P = paginate(ctx, si, opts);
  const { ps, s } = P;
  const rtl = L.rtl;
  const side = rtl ? 'right' : 'left';
  const out = [];
  const pageClass = 'pp-' + (PAPER_CSS[ps.paper] || 'letter') + '-' + ps.orient;
  P.pages.forEach((pg) => {
    const pageNo = numbering.next++;
    const rows = pg.rb.repeat ? [pg.rb.repeat, ...pg.rb.rows] : pg.rb.rows;
    const cols = pg.cb;
    // band coordinates (unscaled px)
    const ry = new Map(); let y = 0;
    for (const r of rows) { ry.set(r, y); y += L.rowH[r]; }
    const cx = new Map(); let x = 0;
    for (const c of cols) { cx.set(c, x); x += L.colW[c]; }
    const bandW = x, bandH = y;
    const rowSet = new Set(rows), colSet = new Set(cols);
    const html = [];
    const box = (r1, c1, r2, c2) => {
      let w = 0, h = 0;
      for (let c = c1; c <= c2; c++) if (colSet.has(c)) w += L.colW[c];
      for (let r = r1; r <= r2; r++) if (rowSet.has(r)) h += L.rowH[r];
      let fx = null, fy = null;
      for (let c = c1; c <= c2 && fx === null; c++) if (colSet.has(c)) fx = cx.get(c);
      for (let r = r1; r <= r2 && fy === null; r++) if (rowSet.has(r)) fy = ry.get(r);
      return fx === null || fy === null ? null : { x: fx, y: fy, w, h };
    };
    const doneMerges = new Set();
    const hSegs = new Map(), vSegs = new Map();
    for (const r of rows) {
      for (const c of cols) {
        const look = cellLook(ctx, si, r, c);
        const mg = L.merge(r, c) || L.covered(r, c);
        // borders
        if (look.st) {
          for (const [k, sd] of [['bt', 'top'], ['bb', 'bottom'], ['bl', 'left'], ['br', 'right']]) {
            const spec = borderSpec(look.st[k]);
            if (!spec) continue;
            if (mg) {
              if (sd === 'top' && r > mg.r1 && rowSet.has(r - 1)) continue;
              if (sd === 'bottom' && r < mg.r2) continue;
              if (sd === 'left' && c > mg.c1) continue;
              if (sd === 'right' && c < mg.c2) continue;
            }
            const b = { x: cx.get(c), y: ry.get(r), w: L.colW[c], h: L.rowH[r] };
            const bw = spec.w / s; // keep printed line weight constant after scaling
            // collect segments; collinear touching segments are merged into one line below
            if (sd === 'top' || sd === 'bottom') addSeg(hSegs, (sd === 'top' ? b.y : b.y + b.h), bw, spec, b.x, b.x + b.w);
            else addSeg(vSegs, (sd === 'left' ? b.x : b.x + b.w), bw, spec, b.y, b.y + b.h);
          }
        }
        let bx, lk = look, r2 = r, c2 = c, ar = r, ac = c;
        if (mg) {
          const key = mg.r1 + ':' + mg.c1;
          if (doneMerges.has(key)) continue;
          doneMerges.add(key);
          bx = box(mg.r1, mg.c1, mg.r2, mg.c2);
          if (!bx) continue;
          lk = cellLook(ctx, si, mg.r1, mg.c1); ar = mg.r1; ac = mg.c1; r2 = mg.r2; c2 = mg.c2;
        } else bx = { x: cx.get(c), y: ry.get(r), w: L.colW[c], h: L.rowH[r] };
        const st = lk.st || {};
        let text = lk.text;
        if (!lk.bg && text === '') continue;
        let style = `${side}:${bx.x.toFixed(2)}px;top:${bx.y.toFixed(2)}px;width:${bx.w.toFixed(2)}px;height:${bx.h.toFixed(2)}px`;
        if (lk.bg) style += `;background:${lk.bg}`;
        if (lk.color) style += `;color:${lk.color}`;
        if (lk.bold) style += ';font-weight:700';
        const align = hAlign(st, lk.v, rtl);
        let cls = 'c t' + lk.sid + (st.w ? ' w' : '');
        if (text && !st.w && !mg && st.h === 'centerContinuous') {
          let ce = centerSpanEnd(ctx, L, si, r, c, cols[cols.length - 1]);
          for (let k = c + 1; k <= ce; k++) if (!colSet.has(k)) { ce = k - 1; break; }
          if (ce > c) {
            const sb = box(r, c, r, ce);
            const over = textWidth(text, st) + 4 > sb.w;
            html.push(`<div class="${cls}" style="${style}"></div>`);
            html.push(`<div class="ov t${lk.sid}" style="${side}:${sb.x.toFixed(2)}px;top:${sb.y.toFixed(2)}px;width:${sb.w.toFixed(2)}px;height:${sb.h.toFixed(2)}px;justify-content:center${over ? ';overflow:visible' : ''}${lk.color ? ';color:' + lk.color : ''}${lk.bold ? ';font-weight:700' : ''}">${esc(text)}</div>`);
            continue;
          }
        }
        if (text && !st.w) {
          const tw = textWidth(text, st) + 4;
          if (typeof lk.v === 'number' && tw > bx.w + 0.5) text = '#'.repeat(Math.max(1, Math.floor((bx.w - 4) / (textWidth('#', st) || 7))));
          else if (typeof lk.v !== 'number' && tw > bx.w && !mg) {
            // overflow into empty neighbours inside this page band
            const ext = spill(ctx, si, L, r, c, cols, tw - bx.w, align, rtl);
            if (ext.lo || ext.hi) {
              html.push(`<div class="${cls}" style="${style}"></div>`);
              const nx = bx.x - ext.lo, nw = bx.w + ext.lo + ext.hi;
              html.push(`<div class="ov t${lk.sid}" style="${side}:${nx.toFixed(2)}px;top:${bx.y.toFixed(2)}px;width:${nw.toFixed(2)}px;height:${bx.h.toFixed(2)}px;justify-content:${fa(align)}${lk.color ? ';color:' + lk.color : ''}${lk.bold ? ';font-weight:700' : ''}">${esc(text)}</div>`);
              continue;
            }
          }
        }
        html.push(`<div class="${cls}" style="${style};justify-content:${fa(align)};text-align:${align === 'center' ? 'center' : align === 'left' ? 'left' : 'right'}"><span>${esc(text)}</span></div>`);
      }
    }
    // borders: one element per continuous run of identical line
    for (const [key, list] of hSegs) {
      const [pos, bw, st, col] = key.split('|'); const w = +bw, y0 = +pos - w / 2;
      for (const [a, b] of mergeRuns(list)) html.push(`<div class="bd" style="${side}:${(a - w / 2).toFixed(2)}px;top:${y0.toFixed(2)}px;width:${(b - a + w).toFixed(2)}px;border-top:${w.toFixed(2)}px ${st} ${col}"></div>`);
    }
    for (const [key, list] of vSegs) {
      const [pos, bw, st, col] = key.split('|'); const w = +bw, x0 = +pos - w / 2;
      for (const [a, b] of mergeRuns(list)) html.push(`<div class="bd" style="${side}:${x0.toFixed(2)}px;top:${(a - w / 2).toFixed(2)}px;height:${(b - a + w).toFixed(2)}px;border-left:${w.toFixed(2)}px ${st} ${col}"></div>`);
    }
    // drawings inside this band
    for (const d of sheet.drawings || []) {
      const a = anchorBox(L, d);
      if (!rowSet.has(a.r1) && !rows.some(r => r > a.r1 && r < a.r2)) continue;
      if (!cols.some(c => c >= a.c1 && c <= a.c2)) continue;
      const fy = ry.has(a.r1) ? ry.get(a.r1) + (d.from.ro || 0) : 0;
      const fc = cols.find(c => c >= a.c1);
      const fx = cx.get(fc) + (fc === a.c1 ? (d.from.co || 0) : 0);
      if (d.kind === 'chart') html.push(`<div class="dr" style="${side}:${fx}px;top:${fy}px;width:${a.w}px;height:${a.h}px">${chartSvg(ctx.wb, d.chart, a.w, a.h, rtl)}</div>`);
      else if (d.kind === 'image') html.push(`<img class="dr" src="assets/${d.src}" alt="" style="${side}:${fx}px;top:${fy}px;width:${a.w}px;height:${a.h}px">`);
    }
    // place band on the page
    const areaX = ps.m.left * DPI, areaY = ps.m.top * DPI;
    const sw = bandW * s, sh = bandH * s;
    let offX = ps.hCentered ? (P.availW - sw) / 2 : 0;
    let offY = ps.vCentered ? (P.availH - sh) / 2 : 0;
    offX = Math.max(0, offX); offY = Math.max(0, offY);
    const inner = rtl ? `right:${(ps.m.right * DPI + offX).toFixed(2)}px` : `left:${(areaX + offX).toFixed(2)}px`;
    const origin = rtl ? 'top right' : 'top left';
    let foot = '';
    const f = footerHtml(ps.footer, pageNo, numbering.total, sheet.name);
    if (f) {
      foot = `<div class="pfoot" style="bottom:${(ps.m.footer || 0.3) * DPI}px">` +
        `<div style="text-align:left">${esc(f.L).replace(/\n/g, '<br>')}</div><div style="text-align:center">${esc(f.C).replace(/\n/g, '<br>')}</div><div style="text-align:right">${esc(f.R).replace(/\n/g, '<br>')}</div></div>`;
    } else {
      foot = `<div class="pfoot pnum" style="bottom:${Math.max(4, Math.min(ps.m.footer || 0.3, 0.3) * DPI - 4)}px"><div></div><div style="text-align:center">${pageNo} / ${numbering.total}</div><div></div></div>`;
    }
    out.push(`<section class="ppage ${pageClass}" style="width:${(ps.pw - 0.01).toFixed(4)}in;height:${(ps.ph - 0.01).toFixed(4)}in" dir="ltr">` +
      `<div class="pband${rtl ? ' rtl' : ''}" style="${inner};top:${(areaY + offY).toFixed(2)}px;width:${bandW}px;height:${bandH}px;transform:scale(${s});transform-origin:${origin}">${html.join('')}</div>${foot}</section>`);
  });
  return out;
}

function fa(a) { return a === 'center' ? 'center' : a === 'left' ? 'flex-start' : 'flex-end'; }

function spill(ctx, si, L, r, c, cols, need, align, rtl) {
  const idx = cols.indexOf(c);
  const empty = (k) => {
    const cc = cols[k];
    if (cc === undefined) return null;
    if (L.merge(r, cc) || L.covered(r, cc)) return null;
    const v = ctx.wb.get(si, r, cc);
    return v === undefined || v === null || v === '' ? cc : null;
  };
  // in sheet-x terms "lo" extends toward lower columns, "hi" toward higher columns
  const grow = (dir, amount) => {
    let px = 0, k = idx + dir;
    while (px < amount) { const cc = empty(k); if (cc === null) break; px += L.colW[cc]; k += dir; }
    return Math.min(px, amount);
  };
  // physical alignment → which column direction the text extends to
  const towardHigh = rtl ? align === 'right' : align === 'left';
  if (align === 'center') { const a = grow(-1, need / 2), b = grow(1, need / 2); const m = Math.min(a, b); return { lo: m, hi: m }; }
  return towardHigh ? { lo: 0, hi: grow(1, need) } : { lo: grow(-1, need), hi: 0 };
}

export function countPages(ctx, sheets, opts) {
  return sheets.reduce((a, si) => a + paginate(ctx, si, opts).pages.length, 0);
}

// Build the print DOM and open the browser print dialog.
export function printSheets(ctx, sheets, opts = {}) {
  const root = document.getElementById('print-root');
  const total = countPages(ctx, sheets, opts);
  const numbering = { next: 1, total };
  const parts = [];
  for (const si of sheets) parts.push(...renderSheetPages(ctx, si, opts, numbering));
  root.innerHTML = parts.join('');
  // @page sizes for every paper/orientation used
  const used = new Set(sheets.map(si => { const ps = pageSetup(ctx.model.sheets[si], opts); return (PAPER_CSS[ps.paper] || 'letter') + '-' + ps.orient; }));
  const css = [...used].map(k => { const [p, o] = k.split('-'); return `@page ${'pp_' + p + '_' + o}{size:${p} ${o};margin:0}.ppage.pp-${p}-${o}{page:${'pp_' + p + '_' + o}}`; }).join('\n');
  let tag = document.getElementById('print-pages-css');
  if (!tag) { tag = document.createElement('style'); tag.id = 'print-pages-css'; document.head.appendChild(tag); }
  const first = pageSetup(ctx.model.sheets[sheets[0]], opts);
  tag.textContent = `@page{size:${PAPER_CSS[first.paper] || 'letter'} ${first.orient};margin:0}\n` + css;
  return total;
}

// Spreadsheet view: virtualized tiles, frozen panes, RTL, merges, borders,
// text overflow, conditional formats, editing, validation lists, AutoFilter.
import { isErr } from './engine.js';
import { SheetLayout, colName, borderSpec, fontFamily, ptToPx, hAlign, displayOf, parseRange } from './layout.js';
import { SheetRules } from './cf.js';
import { chartSvg, anchorBox } from './charts.js';

const TILE_R = 24, TILE_C = 12;
const measureCtx = document.createElement('canvas').getContext('2d');
const measureCache = new Map();
export function textWidth(text, st) {
  const key = (st ? (st.fn || '') + (st.sz || 11) + (st.b ? 'b' : '') : '') + '|' + text;
  let w = measureCache.get(key);
  if (w === undefined) {
    measureCtx.font = `${st && st.b ? '700 ' : ''}${ptToPx((st && st.sz) || 11)}px ${fontFamily(st && st.fn)}`;
    w = measureCtx.measureText(text).width;
    if (measureCache.size > 50000) measureCache.clear();
    measureCache.set(key, w);
  }
  return w;
}

// "Center across selection": the last column of the run of empty neighbouring cells
// (towards higher columns) that carry the same alignment as the cell at (r, c).
export function centerSpanEnd(ctx, L, si, r, c, maxC) {
  let e = c;
  for (let cc = c + 1; cc <= maxC; cc++) {
    if (L.merge(r, cc) || L.covered(r, cc) || !L.colVisible(cc)) break;
    const v = ctx.wb.get(si, r, cc);
    if (!(v === undefined || v === null || v === '')) break;
    const st = ctx.model.styles[ctx.wb.styleId(si, r, cc)];
    if (!st || st.h !== 'centerContinuous') break;
    e = cc;
  }
  return e;
}

export function isEditable(wb, layout, si, r, c) {
  if (wb.isFormula(si, r, c)) return false;
  if (layout.covered(r, c)) return false;
  return true;
}

// Visual description of one cell (value, text, style, CF), shared with printing.
export function cellLook(ctx, si, r, c) {
  const { wb, model, rules } = ctx;
  const sid = wb.styleId(si, r, c);
  const st = model.styles[sid];
  const v = wb.get(si, r, c);
  const cf = rules[si].format(r, c);
  const disp = displayOf(v, st);
  return { sid, st, v, text: disp.text, color: (cf && cf.fc) || disp.color || null, bg: cf && cf.bg ? cf.bg : (st && st.bg) || null, bold: cf && cf.b, cf };
}

export class Grid {
  constructor(host, app) {
    const root = document.createElement('div');
    host.appendChild(root);
    this.root = root; this.app = app;
    this.zoom = 1;
    this.si = -1;
    this.sel = { r: 1, c: 1, r2: 1, c2: 1 };
    root.classList.add('grid-root');
    root.innerHTML = `
      <div class="pane pane-main" tabindex="0"><div class="pane-inner"><div class="spacer"></div><div class="layer"></div></div></div>
      <div class="pane pane-top"><div class="pane-inner"><div class="layer"></div></div></div>
      <div class="pane pane-side"><div class="pane-inner"><div class="layer"></div></div></div>
      <div class="pane pane-corner"><div class="pane-inner"><div class="layer"></div></div></div>
      <input class="cell-editor" hidden autocomplete="off" spellcheck="false">
      <div class="dv-menu" hidden></div>
      <div class="filter-menu" hidden></div>`;
    this.main = root.querySelector('.pane-main');
    this.panes = {
      main: { el: this.main, layer: this.main.querySelector('.layer'), tiles: new Map() },
      top: { el: root.querySelector('.pane-top'), layer: root.querySelector('.pane-top .layer'), tiles: new Map() },
      side: { el: root.querySelector('.pane-side'), layer: root.querySelector('.pane-side .layer'), tiles: new Map() },
      corner: { el: root.querySelector('.pane-corner'), layer: root.querySelector('.pane-corner .layer'), tiles: new Map() },
    };
    this.spacer = root.querySelector('.spacer');
    this.editor = root.querySelector('.cell-editor');
    this.dvMenu = root.querySelector('.dv-menu');
    this.filterMenu = root.querySelector('.filter-menu');
    this.selBoxes = {};
    for (const k of Object.keys(this.panes)) {
      const b = document.createElement('div'); b.className = 'sel-box'; this.panes[k].layer.parentNode.appendChild(b); this.selBoxes[k] = b;
    }
    this._raf = 0;
    this.main.addEventListener('scroll', () => this._schedule());
    new ResizeObserver(() => this._schedule()).observe(root);
    this._bindInput();
  }

  // ---------------------------------------------------------------- sheet
  show(si) {
    this._closeMenus();
    this.commitEditor();
    this.si = si;
    const ctx = this.app.ctx;
    this.layout = ctx.layouts[si];
    this.sheet = ctx.model.sheets[si];
    this.rtl = this.layout.rtl;
    this.root.classList.toggle('rtl', this.rtl);
    this.root.classList.toggle('nogrid', !this.sheet.grid);
    const fz = this.sheet.freeze || { rows: 0, cols: 0 };
    this.fr = fz.rows || 0; this.fc = fz.cols || 0;
    this.filter = this.sheet.filter ? parseRange(this.sheet.filter.ref) : null;
    const saved = this.app.viewState(si);
    this.zoom = saved.zoom || 1;
    this.root.style.setProperty('--z', this.zoom);
    this.sel = saved.sel || { r: this.fr + 1, c: this.fc + 1, r2: this.fr + 1, c2: this.fc + 1 };
    this.invalidate();
    this._sizePanes();
    this.main.scrollTop = saved.top || 0;
    this.main.scrollLeft = saved.left || 0;
    this._render();
    this.app.onSelect(this.sel);
  }
  saveView() {
    if (this.si < 0) return;
    this.app.viewState(this.si, { zoom: this.zoom, sel: this.sel, top: this.main.scrollTop, left: this.main.scrollLeft });
  }
  setZoom(z) {
    this.saveView();
    const ry = this.main.scrollTop / this.zoom, rx = this.main.scrollLeft / this.zoom;
    this.zoom = z;
    this.root.style.setProperty('--z', z);
    this.invalidate();
    this._sizePanes();
    this.main.scrollTop = ry * z; this.main.scrollLeft = rx * z;
    this._render();
  }
  invalidate() {
    for (const p of Object.values(this.panes)) { p.tiles.clear(); p.layer.textContent = ''; p.drw = false; }
  }
  refresh() { this.invalidate(); this._render(); }

  _sizePanes() {
    const L = this.layout, z = this.zoom;
    const fw = (L.colLeft[this.fc + 1] || 0) * z, fh = (L.rowTop[this.fr + 1] || 0) * z;
    this.fw = fw; this.fh = fh;
    const side = this.rtl ? 'right' : 'left', other = this.rtl ? 'left' : 'right';
    const s = (el, o) => Object.assign(el.style, { top: '', left: '', right: '', bottom: '', width: '', height: '' }, o);
    s(this.panes.corner.el, { top: '0', [side]: '0', width: fw + 'px', height: fh + 'px' });
    s(this.panes.top.el, { top: '0', [side]: fw + 'px', [other]: '0', height: fh + 'px' });
    s(this.panes.side.el, { top: fh + 'px', [side]: '0', width: fw + 'px', bottom: '0' });
    s(this.main, { top: fh + 'px', [side]: fw + 'px', [other]: '0', bottom: '0' });
    this.spacer.style.width = Math.max(1, (L.totalW * z - fw)) + 'px';
    this.spacer.style.height = Math.max(1, (L.totalH * z - fh)) + 'px';
    for (const k of ['corner', 'top', 'side']) this.panes[k].el.hidden = (k === 'top' && !fh) || (k === 'side' && !fw) || (k === 'corner' && (!fw || !fh));
  }

  _schedule() {
    if (this._raf) return;
    this._raf = requestAnimationFrame(() => { this._raf = 0; this._render(); });
  }

  // ---------------------------------------------------------------- render
  _render() {
    if (!this.layout) return;
    const z = this.zoom, L = this.layout;
    const sx = Math.abs(this.main.scrollLeft), sy = this.main.scrollTop;
    const vw = this.main.clientWidth, vh = this.main.clientHeight;
    // sheet-coordinate offsets of the scrolled main region
    const ox = L.colLeft[this.fc + 1], oy = L.rowTop[this.fr + 1];
    const x0 = ox + sx / z, x1 = ox + (sx + vw) / z, y0 = oy + sy / z, y1 = oy + (sy + vh) / z;
    const rA = L.rowAt(y0), rB = Math.min(L.nrows + 1, L.rowAt(y1));
    const cA = L.colAt(x0), cB = Math.min(L.ncols + 1, L.colAt(x1));
    const mainRows = [Math.max(rA, this.fr + 1), rB], mainCols = [Math.max(cA, this.fc + 1), cB];
    const tr = 'translate(' + (this.rtl ? sx : -sx) + 'px,0)';
    this._paint('main', mainRows, mainCols, ox, oy);
    if (this.fh) {
      this._paint('top', [1, this.fr], mainCols, ox, 0);
      this.panes.top.layer.parentNode.style.transform = tr;
    }
    if (this.fw) {
      this._paint('side', mainRows, [1, this.fc], 0, oy);
      this.panes.side.layer.parentNode.style.transform = 'translate(0,' + (-sy) + 'px)';
    }
    if (this.fw && this.fh) this._paint('corner', [1, this.fr], [1, this.fc], 0, 0);
    this._drawSelection();
  }

  _paint(paneKey, rows, cols, ox, oy) {
    const pane = this.panes[paneKey];
    if (rows[1] < rows[0] || cols[1] < cols[0]) return;
    const tr0 = Math.floor((rows[0] - 1) / TILE_R) - 1, tr1 = Math.floor((rows[1] - 1) / TILE_R) + 1;
    const tc0 = Math.floor((cols[0] - 1) / TILE_C) - 1, tc1 = Math.floor((cols[1] - 1) / TILE_C) + 1;
    const want = new Set();
    for (let a = Math.max(0, tr0); a <= tr1; a++) for (let b = Math.max(0, tc0); b <= tc1; b++) {
      const key = a + ':' + b;
      want.add(key);
      if (!pane.tiles.has(key)) {
        const el = this._buildTile(paneKey, a, b, ox, oy);
        if (el) pane.layer.appendChild(el);
        pane.tiles.set(key, el);
      }
    }
    for (const [key, el] of pane.tiles) if (!want.has(key)) { if (el) el.remove(); pane.tiles.delete(key); }
    // merges intersecting this region
    this._paintMerges(pane, rows, cols, ox, oy, paneKey);
    if (paneKey === 'main' && !pane.drw) { pane.drw = true; this._paintCharts(pane, ox, oy); }
  }

  // Workbook charts: live SVG built from the current cell values (rebuilt on every refresh).
  _paintCharts(pane, ox, oy) {
    const L = this.layout, wb = this.app.ctx.wb;
    for (const d of this.sheet.drawings || []) {
      if (d.kind !== 'chart') continue;
      const a = anchorBox(L, d);
      const b = { x: (a.x - ox) * this.zoom, y: (a.y - oy) * this.zoom, w: a.w * this.zoom, h: a.h * this.zoom };
      const el = document.createElement('div');
      el.className = 'drw';
      el.setAttribute('style', this._pos(b));
      el.innerHTML = chartSvg(wb, d.chart, a.w, a.h, this.rtl);
      const svg = el.firstChild;
      svg.setAttribute('width', b.w); svg.setAttribute('height', b.h);
      svg.setAttribute('viewBox', `0 0 ${a.w} ${a.h}`);
      pane.layer.appendChild(el);
    }
  }

  _limits(paneKey) {
    const L = this.layout;
    const rows = paneKey === 'top' || paneKey === 'corner' ? [1, this.fr] : [this.fr + 1, L.nrows + 1];
    const cols = paneKey === 'side' || paneKey === 'corner' ? [1, this.fc] : [this.fc + 1, L.ncols + 1];
    return { rows, cols };
  }

  _buildTile(paneKey, a, b, ox, oy) {
    const L = this.layout, lim = this._limits(paneKey);
    const r0 = Math.max(a * TILE_R + 1, lim.rows[0]), r1 = Math.min((a + 1) * TILE_R, lim.rows[1]);
    const c0 = Math.max(b * TILE_C + 1, lim.cols[0]), c1 = Math.min((b + 1) * TILE_C, lim.cols[1]);
    if (r1 < r0 || c1 < c0) return null;
    const frag = document.createElement('div');
    frag.className = 'tile';
    const html = [];
    for (let r = r0; r <= r1; r++) {
      if (!L.rowVisible(r)) continue;
      for (let c = c0; c <= c1; c++) {
        if (!L.colVisible(c)) continue;
        this._cellHtml(html, r, c, ox, oy, lim);
      }
    }
    frag.innerHTML = html.join('');
    return frag;
  }

  _box(r, c, r2, c2, ox, oy) {
    const L = this.layout, z = this.zoom;
    const x = (L.colLeft[c] - ox) * z, y = (L.rowTop[r] - oy) * z;
    const w = (L.colLeft[c2] + L.w(c2) - L.colLeft[c]) * z, h = (L.rowTop[r2] + L.h(r2) - L.rowTop[r]) * z;
    return { x, y, w, h };
  }
  _pos(b) {
    return `${this.rtl ? 'right' : 'left'}:${b.x.toFixed(2)}px;top:${b.y.toFixed(2)}px;width:${b.w.toFixed(2)}px;height:${b.h.toFixed(2)}px`;
  }

  _cellHtml(html, r, c, ox, oy, lim) {
    const L = this.layout, ctx = this.app.ctx, si = this.si;
    const merged = L.merge(r, c) || L.covered(r, c);
    const look = cellLook(ctx, si, r, c);
    // borders (every cell, merged or not, draws the edges on its merge perimeter)
    this._bordersHtml(html, r, c, look.st, merged, ox, oy);
    if (merged) return; // body painted by the merge layer
    const b = this._box(r, c, r, c, ox, oy);
    this._bodyHtml(html, r, c, r, c, b, look, ox, oy, lim);
  }

  _bodyHtml(html, r, c, r2, c2, b, look, ox, oy, lim) {
    const st = look.st || {};
    const cls = ['c', 't' + look.sid];
    let style = this._pos(b);
    if (look.bg) style += `;background:${look.bg}`; else if (this.sheet.grid) cls.push('g');
    if (look.color) style += `;color:${look.color}`;
    if (look.bold) style += ';font-weight:700';
    const editable = isEditable(this.app.ctx.wb, this.layout, this.si, r, c);
    if (editable) cls.push('in');
    let text = look.text;
    const filterBtn = this.filter && r === this.filter.r1 && c >= this.filter.c1 && c <= this.filter.c2 && this.layout.colVisible(c);
    if (text === '' && !filterBtn) { html.push(`<div class="${cls.join(' ')}" style="${style}"></div>`); return; }
    const align = hAlign(st, look.v, this.rtl);
    if (st.h === 'centerContinuous' && !st.w && r2 === r && c2 === c) {
      const ce = centerSpanEnd(this.app.ctx, this.layout, this.si, r, c, this.layout.ncols);
      if (ce > c) {
        const ob = this._box(r, c, r, ce, ox, oy);
        const over = textWidth(text, st) + 4 > ob.w / this.zoom;
        html.push(`<div class="${cls.join(' ')}" style="${style}"></div>`);
        html.push(`<div class="ov t${look.sid}" style="${this._pos(ob)};justify-content:center${over ? ';overflow:visible' : ''}${look.color ? ';color:' + look.color : ''}${look.bold ? ';font-weight:700' : ''}">${esc(text)}</div>`);
        return;
      }
    }
    const wrap = st.w;
    let tStyle = '', tw = 0;
    const cellW = b.w / this.zoom;
    const isNum = typeof look.v === 'number';
    if (!wrap && text) {
      tw = textWidth(text, st) + 4;
      if (isNum && tw > cellW + 0.5) {
        // numbers that do not fit are shown as ###
        const hw = textWidth('#', st) || 7;
        text = '#'.repeat(Math.max(1, Math.floor((cellW - 4) / hw)));
      } else if (!isNum && tw > cellW && r2 === r && c2 === c) {
        // overflow text into empty neighbouring cells
        const ext = this._overflow(r, c, tw, align, lim);
        if (ext) {
          const L = this.layout, z = this.zoom;
          const physLeftCols = ext.left, physRightCols = ext.right; // extra px each side (sheet px)
          const xb = this._box(r, c, r, c, ox, oy);
          const ob = { x: xb.x - (this.rtl ? physRightCols : physLeftCols) * z, y: xb.y, w: xb.w + (physLeftCols + physRightCols) * z, h: xb.h };
          html.push(`<div class="${cls.join(' ')}" style="${style}"></div>`);
          html.push(`<div class="ov t${look.sid}" style="${this._pos(ob)};justify-content:${flexAlign(align)}${look.color ? ';color:' + look.color : ''}${look.bold ? ';font-weight:700' : ''}">${esc(text)}</div>`);
          return;
        }
      }
    }
    if (wrap) cls.push('w');
    tStyle = `;justify-content:${flexAlign(align)};text-align:${align === 'center' ? 'center' : align === 'left' ? 'left' : 'right'}`;
    if (st.ind) tStyle += `;padding-${align === 'left' ? 'left' : 'right'}:${st.ind * 9 * this.zoom}px`;
    const fb = filterBtn ? `<button class="fbtn${this._filterActive(c) ? ' on' : ''}" data-fc="${c}" title=""></button>` : '';
    html.push(`<div class="${cls.join(' ')}" style="${style}${tStyle}"><span>${esc(text)}</span>${fb}</div>`);
  }

  // How far a non-wrapped text may spill into empty neighbours (physical left/right px).
  _overflow(r, c, tw, align, lim) {
    const L = this.layout, wb = this.app.ctx.wb, si = this.si;
    const empty = (cc) => {
      if (cc < 1 || cc > L.ncols + 1) return false;
      if (cc < lim.cols[0] || cc > lim.cols[1]) return false;
      if (L.merge(r, cc) || L.covered(r, cc)) return false;
      const v = wb.get(si, r, cc);
      return v === undefined || v === null || v === '';
    };
    const need = tw - L.w(c);
    // physical direction → column direction
    const physToCol = (side) => (side === 'left') === !this.rtl ? -1 : 1;
    const grow = (side, amount) => {
      let px = 0, cc = c + physToCol(side);
      while (px < amount && empty(cc)) { px += L.w(cc); cc += physToCol(side); }
      return Math.min(px, amount);
    };
    if (align === 'center') {
      const half = need / 2;
      const a = grow('left', half), b = grow('right', half);
      return { left: Math.min(a, b), right: Math.min(a, b) };
    }
    if (align === 'left') return { left: 0, right: grow('right', need) };
    return { left: grow('left', need), right: 0 };
  }

  _bordersHtml(html, r, c, st, merged, ox, oy) {
    if (!st) return;
    const L = this.layout, z = this.zoom;
    const sides = [['bt', 'top'], ['bb', 'bottom'], ['bl', 'left'], ['br', 'right']];
    for (const [k, side] of sides) {
      const spec = borderSpec(st[k]);
      if (!spec) continue;
      if (merged) {
        // skip edges interior to the merged block
        if (side === 'top' && r > merged.r1) continue;
        if (side === 'bottom' && r < merged.r2) continue;
        // workbook "left" is always the lower-column side ("right" the higher)
        if (side === 'left' && c > merged.c1) continue;
        if (side === 'right' && c < merged.c2) continue;
      }
      const b = this._box(r, c, r, c, ox, oy);
      const w = spec.w;
      let x, y, ww, hh;
      // Excel's "left/right" border in an RTL sheet is drawn on the mirrored side
      const phys = this.rtl ? (side === 'left' ? 'right' : side === 'right' ? 'left' : side) : side;
      if (phys === 'top' || phys === 'bottom') {
        y = (phys === 'top' ? b.y : b.y + b.h) - w / 2; x = b.x - w / 2; ww = b.w + w; hh = w;
        html.push(`<div class="bd" style="${this.rtl ? 'right' : 'left'}:${x.toFixed(2)}px;top:${y.toFixed(2)}px;width:${ww.toFixed(2)}px;height:0;border-top:${w}px ${spec.style} ${spec.color}"></div>`);
      } else {
        // physical left in LTR coords = low x; in RTL coords x is measured from the right
        const atLow = this.rtl ? phys === 'right' : phys === 'left';
        x = (atLow ? b.x : b.x + b.w) - w / 2; y = b.y - w / 2; hh = b.h + w;
        html.push(`<div class="bd" style="${this.rtl ? 'right' : 'left'}:${x.toFixed(2)}px;top:${y.toFixed(2)}px;width:0;height:${hh.toFixed(2)}px;border-left:${w}px ${spec.style} ${spec.color}"></div>`);
      }
    }
  }

  _paintMerges(pane, rows, cols, ox, oy, paneKey) {
    const L = this.layout;
    if (!pane.mergeEl) { pane.mergeEl = document.createElement('div'); pane.mergeEl.className = 'mlayer'; pane.layer.appendChild(pane.mergeEl); }
    if (!pane.mergeEl.isConnected) pane.layer.appendChild(pane.mergeEl);
    const lim = this._limits(paneKey);
    const html = [];
    for (const m of L.merges) {
      if (m.r2 < rows[0] - TILE_R || m.r1 > rows[1] + TILE_R || m.c2 < cols[0] - TILE_C || m.c1 > cols[1] + TILE_C) continue;
      // clip to this pane's region
      const r1 = Math.max(m.r1, lim.rows[0]), r2 = Math.min(m.r2, lim.rows[1]);
      const c1 = Math.max(m.c1, lim.cols[0]), c2 = Math.min(m.c2, lim.cols[1]);
      if (r2 < r1 || c2 < c1) continue;
      let anyRow = false, anyCol = false;
      for (let r = m.r1; r <= m.r2; r++) if (L.rowVisible(r)) { anyRow = true; break; }
      for (let c = m.c1; c <= m.c2; c++) if (L.colVisible(c)) { anyCol = true; break; }
      if (!anyRow || !anyCol) continue;
      const look = cellLook(this.app.ctx, this.si, m.r1, m.c1);
      const b = this._box(r1, c1, r2, c2, ox, oy);
      this._bodyHtml(html, m.r1, m.c1, m.r2, m.c2, b, look, ox, oy, lim);
    }
    pane.mergeEl.innerHTML = html.join('');
  }

  // ---------------------------------------------------------------- selection
  _paneOf(r, c) {
    const top = r <= this.fr, side = c <= this.fc;
    return top && side ? 'corner' : top ? 'top' : side ? 'side' : 'main';
  }
  _origin(paneKey) {
    const L = this.layout;
    return {
      ox: paneKey === 'side' || paneKey === 'corner' ? 0 : L.colLeft[this.fc + 1],
      oy: paneKey === 'top' || paneKey === 'corner' ? 0 : L.rowTop[this.fr + 1],
    };
  }
  _drawSelection() {
    for (const b of Object.values(this.selBoxes)) b.style.display = 'none';
    if (!this.layout) return;
    const s = this.sel;
    const r1 = Math.min(s.r, s.r2), r2 = Math.max(s.r, s.r2), c1 = Math.min(s.c, s.c2), c2 = Math.max(s.c, s.c2);
    const mg = this.layout.merge(r1, c1);
    const R2 = mg && r1 === r2 && c1 === c2 ? mg.r2 : r2, C2 = mg && r1 === r2 && c1 === c2 ? mg.c2 : c2;
    const key = this._paneOf(r1, c1);
    const o = this._origin(key);
    const b = this._box(r1, c1, R2, C2, o.ox, o.oy);
    const el = this.selBoxes[key];
    el.style.cssText = this._pos(b) + ';display:block';
  }
  select(r, c, extend = false, scroll = true) {
    const L = this.layout;
    r = Math.max(1, Math.min(L.nrows, r)); c = Math.max(1, Math.min(L.ncols, c));
    const cov = L.covered(r, c);
    if (cov && !extend) { r = cov.r1; c = cov.c1; }
    if (extend) { this.sel.r2 = r; this.sel.c2 = c; }
    else this.sel = { r, c, r2: r, c2: c };
    if (scroll) this._scrollInto(extend ? this.sel.r2 : r, extend ? this.sel.c2 : c);
    this._drawSelection();
    this.app.onSelect(this.sel);
  }
  _scrollInto(r, c) {
    const L = this.layout, z = this.zoom;
    if (r > this.fr) {
      const y = (L.rowTop[r] - L.rowTop[this.fr + 1]) * z, h = L.h(r) * z;
      if (y < this.main.scrollTop) this.main.scrollTop = y;
      else if (y + h > this.main.scrollTop + this.main.clientHeight) this.main.scrollTop = y + h - this.main.clientHeight;
    }
    if (c > this.fc) {
      const x = (L.colLeft[c] - L.colLeft[this.fc + 1]) * z, w = L.w(c) * z;
      const cur = Math.abs(this.main.scrollLeft), sign = this.rtl && this.main.scrollLeft <= 0 ? -1 : 1;
      if (x < cur) this.main.scrollLeft = sign * x;
      else if (x + w > cur + this.main.clientWidth) this.main.scrollLeft = sign * (x + w - this.main.clientWidth);
    }
  }
  // client point → cell
  cellAtPoint(clientX, clientY) {
    const L = this.layout, z = this.zoom;
    const rect = this.root.getBoundingClientRect();
    let px = this.rtl ? rect.right - clientX : clientX - rect.left;
    let py = clientY - rect.top;
    let x, y;
    if (px < this.fw) x = px / z; else x = L.colLeft[this.fc + 1] + (px - this.fw + Math.abs(this.main.scrollLeft)) / z;
    if (py < this.fh) y = py / z; else y = L.rowTop[this.fr + 1] + (py - this.fh + this.main.scrollTop) / z;
    if (y > L.totalH || x > L.totalW) return null;
    return { r: L.rowAt(y), c: L.colAt(x) };
  }

  // ---------------------------------------------------------------- input
  _bindInput() {
    let dragging = false;
    this.root.addEventListener('mousedown', (e) => {
      if (e.target.closest('.cell-editor, .dv-menu, .filter-menu')) return;
      if (e.target.classList.contains('fbtn')) { e.preventDefault(); this._openFilter(+e.target.dataset.fc, e.target); return; }
      const p = this.cellAtPoint(e.clientX, e.clientY);
      if (!p) return;
      if (!this.editor.hidden) this.commitEditor();
      this._closeMenus();
      this.select(p.r, p.c, e.shiftKey, false);
      dragging = true;
      this.main.focus({ preventScroll: true });
      e.preventDefault();
    });
    window.addEventListener('mousemove', (e) => {
      if (!dragging) return;
      const p = this.cellAtPoint(e.clientX, e.clientY);
      if (p && (p.r !== this.sel.r2 || p.c !== this.sel.c2)) this.select(p.r, p.c, true, false);
    });
    window.addEventListener('mouseup', () => { dragging = false; });
    this.root.addEventListener('dblclick', (e) => {
      const p = this.cellAtPoint(e.clientX, e.clientY);
      if (p) this.beginEdit(null);
    });
    this.main.addEventListener('keydown', (e) => this._onKey(e));
    this.editor.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); if (this.commitEditor()) this._move(e.shiftKey ? -1 : 1, 0); }
      else if (e.key === 'Tab') { e.preventDefault(); if (this.commitEditor()) this._move(0, e.shiftKey ? -1 : 1); }
      else if (e.key === 'Escape') { e.preventDefault(); this.cancelEditor(); }
    });
    this.editor.addEventListener('blur', () => { if (!this.editor.hidden && !this._editorLock) this.commitEditor(); });
    this.main.addEventListener('copy', (e) => this._copy(e));
    this.main.addEventListener('paste', (e) => this._paste(e));
    document.addEventListener('mousedown', (e) => {
      if (!e.target.closest('.dv-menu, .filter-menu, .fbtn, .dv-btn')) this._closeMenus();
    });
  }

  _move(dr, dc) {
    // physical arrow keys: in RTL sheets "left" moves to the next column
    const L = this.layout;
    let r = this.sel.r, c = this.sel.c;
    const mg = L.merge(r, c);
    if (mg) { if (dr > 0) r = mg.r2; if (dc > 0) c = mg.c2; }
    do { r += dr; } while (dr && r > 1 && r < L.nrows && !L.rowVisible(r));
    do { c += dc; } while (dc && c > 1 && c < L.ncols && !L.colVisible(c));
    this.select(r, c);
  }

  _onKey(e) {
    if (!this.layout) return;
    const k = e.key;
    const dirH = this.rtl ? -1 : 1;
    const ext = e.shiftKey;
    const mv = (dr, dc) => {
      e.preventDefault();
      if (ext) { const r = this.sel.r2 + dr, c = this.sel.c2 + dc; this.select(r, c, true); }
      else this._move(dr, dc);
    };
    if (k === 'ArrowDown') return mv(1, 0);
    if (k === 'ArrowUp') return mv(-1, 0);
    if (k === 'ArrowRight') return mv(0, dirH);
    if (k === 'ArrowLeft') return mv(0, -dirH);
    if (k === 'Enter') { e.preventDefault(); return this._move(e.shiftKey ? -1 : 1, 0); }
    if (k === 'Tab') { e.preventDefault(); return this._move(0, e.shiftKey ? -1 : 1); }
    if (k === 'PageDown' || k === 'PageUp') {
      e.preventDefault();
      const rows = Math.max(1, Math.floor(this.main.clientHeight / (this.layout.rowH[this.sel.r] * this.zoom || 20)));
      return this._move(k === 'PageDown' ? rows : -rows, 0);
    }
    if (k === 'F2') { e.preventDefault(); return this.beginEdit(null); }
    if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); return this.app.clearRange(this.si, this._range()); }
    if ((e.ctrlKey || e.metaKey) && (k === 'z' || k === 'Z')) { e.preventDefault(); return this.app.undo(); }
    if ((e.ctrlKey || e.metaKey) && (k === 'y' || k === 'Y')) { e.preventDefault(); return this.app.redo(); }
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    if (k.length === 1) { this.beginEdit(k); e.preventDefault(); }
  }

  _range() {
    const s = this.sel;
    return { r1: Math.min(s.r, s.r2), c1: Math.min(s.c, s.c2), r2: Math.max(s.r, s.r2), c2: Math.max(s.c, s.c2) };
  }

  beginEdit(initial) {
    const { r, c } = this.sel;
    const wb = this.app.ctx.wb;
    if (!isEditable(wb, this.layout, this.si, r, c)) { this.app.flash('locked'); return; }
    const key = this._paneOf(r, c);
    const o = this._origin(key);
    const mg = this.layout.merge(r, c);
    const b = this._box(r, c, mg ? mg.r2 : r, mg ? mg.c2 : c, o.ox, o.oy);
    // place editor over the cell in root coordinates
    let x = b.x, y = b.y;
    if (key === 'main' || key === 'top') x += this.fw - Math.abs(this.main.scrollLeft);
    if (key === 'main' || key === 'side') y += this.fh - this.main.scrollTop;
    const st = this.app.ctx.model.styles[wb.styleId(this.si, r, c)] || {};
    Object.assign(this.editor.style, {
      [this.rtl ? 'right' : 'left']: x + 'px', [this.rtl ? 'left' : 'right']: '', top: y + 'px',
      minWidth: Math.max(b.w, 40) + 'px', height: Math.max(b.h, 18) + 'px',
      fontFamily: fontFamily(st.fn), fontSize: ptToPx(st.sz || 11) * this.zoom + 'px',
    });
    this.editor.dir = 'auto';
    this.editor.value = initial !== null ? initial : this.app.rawInput(this.si, r, c);
    this.editor.hidden = false;
    this._editing = { r, c };
    this.editor.focus();
    if (initial === null) this.editor.select();
    const dv = this.app.ctx.rules[this.si].validationAt(r, c);
    if (dv && dv.type === 'list') this._openDvMenu(dv, x, y + b.h);
  }
  commitEditor() {
    if (this.editor.hidden || !this._editing) return true;
    const { r, c } = this._editing;
    const ok = this.app.commitEdit(this.si, r, c, this.editor.value);
    if (!ok) {
      // keep the editor open; while a validation message is shown, do not re-commit on blur
      const pending = this.app._pendingDialog;
      this.app._pendingDialog = null;
      if (pending) {
        this._editorLock = true;
        pending.then(() => { this._editorLock = false; if (!this.editor.hidden) { this.editor.focus(); this.editor.select(); } });
      } else this.editor.focus();
      return false;
    }
    this.editor.hidden = true; this._editing = null; this._closeMenus();
    this.main.focus({ preventScroll: true });
    return true;
  }
  cancelEditor() {
    this.editor.hidden = true; this._editing = null; this._closeMenus();
    this.main.focus({ preventScroll: true });
  }

  _openDvMenu(dv, x, y) {
    const opts = this.app.ctx.rules[this.si].listOptions(dv);
    const m = this.dvMenu;
    m.innerHTML = opts.map((o, i) => `<button data-i="${i}">${esc(String(o))}</button>`).join('') || '<div class="empty">—</div>';
    Object.assign(m.style, { [this.rtl ? 'right' : 'left']: x + 'px', [this.rtl ? 'left' : 'right']: '', top: y + 'px' });
    m.hidden = false;
    m.onmousedown = (e) => {
      const btn = e.target.closest('button');
      if (!btn) return;
      e.preventDefault();
      this.editor.value = String(opts[+btn.dataset.i]);
      if (this.commitEditor()) this._move(1, 0);
    };
  }
  _closeMenus() { this.dvMenu.hidden = true; this.filterMenu.hidden = true; }

  // ---------------------------------------------------------------- AutoFilter
  _filterActive(c) {
    const f = this.app.filterState(this.si);
    return !!(f && f[c] && f[c].length);
  }
  _openFilter(c, btn) {
    const F = this.filter, ctx = this.app.ctx;
    const vals = new Map();
    for (let r = F.r1 + 1; r <= F.r2; r++) {
      if (this.layout.rowHiddenBase[r]) continue;
      const t = cellLook(ctx, this.si, r, c).text;
      const key = t.trim();
      vals.set(key, (vals.get(key) || 0) + 1);
    }
    const keys = [...vals.keys()].sort((a, b) => {
      const na = parseFloat(a.replace(/[,\s]/g, '')), nb = parseFloat(b.replace(/[,\s]/g, ''));
      if (!isNaN(na) && !isNaN(nb)) return na - nb;
      return a.localeCompare(b, 'ar');
    });
    const excluded = new Set((this.app.filterState(this.si) || {})[c] || []);
    const m = this.filterMenu;
    m.innerHTML = `
      <div class="fm-head">${colName(c)}</div>
      <input class="fm-search" type="search" placeholder="بحث">
      <label class="fm-all"><input type="checkbox" data-all> (تحديد الكل)</label>
      <div class="fm-list">${keys.map((k, i) => `<label><input type="checkbox" data-k="${i}" ${excluded.has(k) ? '' : 'checked'}> ${k === '' ? '(فارغ)' : esc(k)}</label>`).join('')}</div>
      <div class="fm-actions"><button class="btn btn-primary" data-ok>موافق</button><button class="btn" data-clear>مسح التصفية</button></div>`;
    const rect = btn.getBoundingClientRect(), root = this.root.getBoundingClientRect();
    Object.assign(m.style, { top: (rect.bottom - root.top) + 'px', [this.rtl ? 'right' : 'left']: Math.max(0, this.rtl ? root.right - rect.right : rect.left - root.left) + 'px', [this.rtl ? 'left' : 'right']: '' });
    m.hidden = false;
    const boxes = [...m.querySelectorAll('[data-k]')];
    const all = m.querySelector('[data-all]');
    const syncAll = () => { all.checked = boxes.every(b => b.checked); all.indeterminate = !all.checked && boxes.some(b => b.checked); };
    syncAll();
    all.onchange = () => { boxes.forEach(b => { if (b.parentNode.style.display !== 'none') b.checked = all.checked; }); };
    boxes.forEach(b => (b.onchange = syncAll));
    m.querySelector('.fm-search').oninput = (e) => {
      const q = e.target.value.trim().toLowerCase();
      boxes.forEach((b, i) => { b.parentNode.style.display = !q || keys[i].toLowerCase().includes(q) ? '' : 'none'; });
    };
    m.querySelector('[data-ok]').onclick = () => {
      const ex = keys.filter((k, i) => !boxes[i].checked);
      this.app.setFilter(this.si, c, ex);
      m.hidden = true;
    };
    m.querySelector('[data-clear]').onclick = () => { this.app.setFilter(this.si, c, []); m.hidden = true; };
  }

  // ---------------------------------------------------------------- clipboard
  _copy(e) {
    const g = this._range(), ctx = this.app.ctx;
    const lines = [];
    for (let r = g.r1; r <= g.r2; r++) {
      if (!this.layout.rowVisible(r)) continue;
      const row = [];
      for (let c = g.c1; c <= g.c2; c++) if (this.layout.colVisible(c)) row.push(cellLook(ctx, this.si, r, c).text.trim());
      lines.push(row.join('\t'));
    }
    e.clipboardData.setData('text/plain', lines.join('\n'));
    e.preventDefault();
  }
  _paste(e) {
    const text = e.clipboardData.getData('text/plain');
    if (!text) return;
    e.preventDefault();
    const rows = text.replace(/\r/g, '').replace(/\n$/, '').split('\n').map(l => l.split('\t'));
    this.app.pasteBlock(this.si, this.sel.r, this.sel.c, rows);
  }
}

function flexAlign(a) { return a === 'center' ? 'center' : a === 'left' ? 'flex-start' : 'flex-end'; }
export function esc(s) { return String(s).replace(/[&<>"]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch])); }

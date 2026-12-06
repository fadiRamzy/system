// Clustered column chart (the workbook's two bar charts), rendered as SVG.
import { isErr } from './engine.js';
import { parseRange } from './layout.js';
import { formatGeneral } from './format.js';
import { esc } from './grid.js';

function refValues(wb, ref) {
  const bang = ref.lastIndexOf('!');
  let sheet = ref.slice(0, bang);
  if (sheet[0] === "'") sheet = sheet.slice(1, -1).replace(/''/g, "'");
  const si = wb.sheetIndex(sheet);
  const rg = parseRange(ref.slice(bang + 1));
  const out = [];
  for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) out.push(wb.get(si, r, c));
  return out;
}

const PX = 96 / 72;
const shade = (hex, k) => {           // k>0 lighten toward white, k<0 darken toward black
  const n = parseInt(hex.slice(1), 16);
  const f = (v) => Math.round(k >= 0 ? v + (255 - v) * k : v * (1 + k));
  return '#' + [(n >> 16) & 255, (n >> 8) & 255, n & 255].map(v => f(v).toString(16).padStart(2, '0')).join('');
};
const fmtThousands = (v) => {
  const r = Math.round(Math.abs(v) + 1e-9);
  return (v < 0 && r !== 0 ? '-' : '') + String(r).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
};

// 3D clustered column chart (cylinders or boxes) in right-angle-axes projection,
// drawn as SVG from live workbook values: it is rebuilt on every refresh/print.
export function chartSvg(wb, chart, w, h, rtl) {
  const P = chart.props || {};
  const shape = P.shape || 'cylinder';
  const series = chart.series.map((s, i) => ({
    name: s.name ? String(refValues(wb, s.name)[0] ?? '') : '',
    vals: refValues(wb, s.val).map(v => (typeof v === 'number' ? v : 0)),
    color: s.color || '#4472C4',
    outline: (P.outline && P.outline[i]) || null,
  }));
  const cats = chart.series[0] && chart.series[0].cat ? refValues(wb, chart.series[0].cat).map(v => (v === undefined || isErr(v) ? '' : (typeof v === 'number' ? formatGeneral(v) : String(v)))) : [];
  const n = Math.max(cats.length, ...series.map(s => s.vals.length), 1);
  const S = Math.max(1, series.length);
  const catFont = P.catFont || {}, valFont = P.valFont || {};
  const catPx = (catFont.sz || 10) * PX, valPx = (valFont.sz || 10) * PX;
  const gapW = (P.gapWidth ?? 150) / 100, gapD = (P.gapDepth ?? 150) / 100;
  const lay = P.layout || { x: 0.08, y: 0.035, w: 0.9, h: 0.93 };

  // value axis (Excel-like automatic scale)
  let vmax = 0, vmin = 0;
  for (const s of series) for (const v of s.vals) { vmax = Math.max(vmax, v); vmin = Math.min(vmin, v); }
  if (vmax === vmin) vmax = vmin + 1;
  const rangeV = vmax - vmin;
  const x0raw = lay.x * w, y0 = lay.y * h, pwRaw = lay.w * w, phRaw = lay.h * h;
  const labelH = catPx * 1.3 + 6;
  const target = Math.max(4, Math.min(10, Math.floor((phRaw - labelH) / (valPx * 2.4))));
  const step = niceStep(rangeV / target);
  let max = vmax > 0 ? Math.ceil((vmax + 0.05 * rangeV) / step) * step : 0;
  let min = vmin < 0 ? Math.floor((vmin - 0.05 * rangeV) / step) * step : 0;
  if (max === min) max = min + step;
  const ticks = [];
  for (let v = min; v <= max + step / 2; v += step) ticks.push(Math.round(v / step) * step);
  const tickText = ticks.map(v => fmtThousands(v));
  // room for value labels on the left of the plot
  const lblW = Math.max(...tickText.map(t => t.length)) * valPx * (valFont.b ? 0.62 : 0.55) + 8;
  const shift = Math.max(0, lblW - x0raw);
  const x0 = x0raw + shift, pw = Math.max(40, pwRaw - shift);

  // oblique projection: depth axis runs up and to the right
  const a = 0.342 * (1 + gapD) / (n * (S + gapW));
  const dx = a * pw / (1 + a), dy = dx * 0.757;
  const xf0 = x0, xf1 = x0 + pw - dx;
  const yTop = y0 + dy, yBot = y0 + phRaw - labelH;
  const Hf = Math.max(20, yBot - yTop), Wf = xf1 - xf0;
  const yv = (v) => yBot - (v - min) / (max - min) * Hf;
  const y00 = yv(0);
  const gw = Wf / n, bw = gw / (S + gapW);
  const rx = bw / 2, ry = Math.max(1.5, rx * 0.3);
  const gridC = '#868686';

  const o = [`<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" font-family="Calibri, Carlito, Arial, sans-serif">`];
  o.push('<defs>');
  series.forEach((s, k) => {
    o.push(`<linearGradient id="cyl${k}" x1="0" x2="1" y1="0" y2="0"><stop offset="0" stop-color="${shade(s.color, -0.3)}"/><stop offset="0.3" stop-color="${shade(s.color, 0.35)}"/><stop offset="0.65" stop-color="${s.color}"/><stop offset="1" stop-color="${shade(s.color, -0.35)}"/></linearGradient>`);
  });
  o.push('</defs>');
  o.push(`<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" rx="${P.rounded === false ? 0 : 7}" fill="#fff" stroke="${gridC}"/>`);
  // walls and floor
  o.push(`<polygon points="${xf0},${yBot} ${xf1},${yBot} ${xf1 + dx},${yBot - dy} ${xf0 + dx},${yBot - dy}" fill="#f2f2f2" stroke="${gridC}"/>`);
  o.push(`<polygon points="${xf0},${yTop} ${xf0 + dx},${yTop - dy} ${xf0 + dx},${yBot - dy} ${xf0},${yBot}" fill="#fafafa" stroke="${gridC}"/>`);
  o.push(`<rect x="${xf0 + dx}" y="${yTop - dy}" width="${Wf}" height="${Hf}" fill="none" stroke="${gridC}"/>`);
  // gridlines on back and side walls, value labels and tick marks
  ticks.forEach((v, i) => {
    const y = yv(v);
    if (P.grid !== false) {
      o.push(`<line x1="${xf0 + dx}" x2="${xf1 + dx}" y1="${y - dy}" y2="${y - dy}" stroke="${gridC}"/>`);
      o.push(`<line x1="${xf0}" x2="${xf0 + dx}" y1="${y}" y2="${y - dy}" stroke="${gridC}"/>`);
    }
    o.push(`<line x1="${xf0 - 4}" x2="${xf0}" y1="${y}" y2="${y}" stroke="#000"/>`);
    o.push(`<text x="${xf0 - 6}" y="${y + valPx * 0.35}" text-anchor="end" font-size="${valPx}" ${valFont.b ? 'font-weight="700"' : ''} fill="#000">${esc(tickText[i])}</text>`);
  });
  // bars (back to front is irrelevant for one depth row; left to right)
  const sx = dx * 0.5, sy = dy * 0.5;
  for (let i = 0; i < n; i++) {
    const left = xf0 + i * gw + gw * (gapW / 2) / (S + gapW);
    series.forEach((s, k) => {
      const v = s.vals[i] || 0;
      const cx = left + k * bw + rx + sx;
      const yb = y00 - sy, yt = yv(v) - sy;
      const hh = Math.abs(yt - yb);
      const stroke = s.outline ? `stroke="${s.outline.color}" stroke-width="${s.outline.w}"` : '';
      if (hh < 0.01) return;
      const top = Math.min(yt, yb), bot = Math.max(yt, yb);
      if (shape === 'cylinder') {
        o.push(`<path d="M${cx - rx},${top} L${cx - rx},${bot} A${rx},${ry} 0 0 0 ${cx + rx},${bot} L${cx + rx},${top} Z" fill="url(#cyl${k})" ${stroke}/>`);
        o.push(`<ellipse cx="${cx}" cy="${top}" rx="${rx}" ry="${ry}" fill="${shade(s.color, 0.3)}" ${stroke}/>`);
      } else {
        const ddx = rx * 0.6, ddy = ddx * 0.757;
        o.push(`<rect x="${cx - rx}" y="${top}" width="${bw}" height="${hh}" fill="${s.color}" ${stroke}/>`);
        o.push(`<polygon points="${cx - rx},${top} ${cx + rx},${top} ${cx + rx + ddx},${top - ddy} ${cx - rx + ddx},${top - ddy}" fill="${shade(s.color, 0.3)}" ${stroke}/>`);
        o.push(`<polygon points="${cx + rx},${top} ${cx + rx + ddx},${top - ddy} ${cx + rx + ddx},${bot - ddy} ${cx + rx},${bot}" fill="${shade(s.color, -0.25)}" ${stroke}/>`);
      }
    });
    o.push(`<line x1="${xf0 + i * gw + gw / 2}" x2="${xf0 + i * gw + gw / 2}" y1="${yBot}" y2="${yBot + 4}" stroke="#000"/>`);
    o.push(`<text x="${xf0 + i * gw + gw / 2}" y="${yBot + 4 + catPx}" text-anchor="middle" font-size="${catPx}" ${catFont.b ? 'font-weight="700"' : ''} fill="#000">${esc(cats[i] || '')}</text>`);
  }
  if (P.legend) {
    let lx = x0;
    series.forEach((s) => {
      o.push(`<rect x="${lx}" y="${h - 14}" width="9" height="9" fill="${s.color}"/><text x="${lx + 13}" y="${h - 6}" font-size="10" fill="#404040">${esc(s.name)}</text>`);
      lx += 20 + Math.min(220, s.name.length * 6);
    });
  }
  o.push('</svg>');
  return o.join('');
}
function niceStep(raw) {
  const p = Math.pow(10, Math.floor(Math.log10(Math.abs(raw) || 1)));
  const f = raw / p;
  return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * p;
}

// Box of a drawing anchor in sheet px.
export function anchorBox(layout, d) {
  const x1 = layout.colLeft[d.from.c + 1] + d.from.co, y1 = layout.rowTop[d.from.r + 1] + d.from.ro;
  const to = d.to || d.from;
  const x2 = layout.colLeft[to.c + 1] + to.co, y2 = layout.rowTop[to.r + 1] + to.ro;
  return { x: x1, y: y1, w: Math.max(1, x2 - x1), h: Math.max(1, y2 - y1), r1: d.from.r + 1, c1: d.from.c + 1, r2: to.r + 1, c2: to.c + 1 };
}

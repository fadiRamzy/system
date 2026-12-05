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

export function chartSvg(wb, chart, w, h, rtl) {
  const series = chart.series.map(s => ({
    name: s.name ? String(refValues(wb, s.name)[0] ?? '') : '',
    vals: refValues(wb, s.val).map(v => (typeof v === 'number' ? v : 0)),
    color: s.color || '#4472C4',
  }));
  const cats = chart.series[0] && chart.series[0].cat ? refValues(wb, chart.series[0].cat).map(v => (v === undefined || isErr(v) ? '' : String(v))) : [];
  const n = Math.max(cats.length, ...series.map(s => s.vals.length));
  let max = 0, min = 0;
  for (const s of series) for (const v of s.vals) { max = Math.max(max, v); min = Math.min(min, v); }
  if (max === min) max = min + 1;
  const step = niceStep((max - min) / 5);
  max = Math.ceil(max / step) * step; min = Math.floor(min / step) * step;
  const padL = 64, padR = 12, padT = 12, padB = 46;
  const pw = Math.max(10, w - padL - padR), ph = Math.max(10, h - padT - padB);
  const y = (v) => padT + ph - (v - min) / (max - min) * ph;
  const parts = [`<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" font-family="Calibri, Carlito, Arial, sans-serif" font-size="10">`];
  parts.push(`<rect x="0" y="0" width="${w}" height="${h}" fill="#fff" stroke="#d9d9d9"/>`);
  for (let v = min; v <= max + step / 2; v += step) {
    parts.push(`<line x1="${padL}" x2="${padL + pw}" y1="${y(v)}" y2="${y(v)}" stroke="#e5e5e5"/>`);
    parts.push(`<text x="${padL - 4}" y="${y(v) + 3}" text-anchor="end" fill="#595959">${esc(formatGeneral(Math.round(v * 1e6) / 1e6))}</text>`);
  }
  const gw = pw / Math.max(1, n), bw = gw * 0.7 / Math.max(1, series.length);
  for (let i = 0; i < n; i++) {
    const gi = rtl ? n - 1 - i : i;
    const gx = padL + gi * gw + gw * 0.15;
    series.forEach((s, k) => {
      const v = s.vals[i] || 0;
      const y0 = y(Math.max(0, min)), y1 = y(v);
      parts.push(`<rect x="${gx + k * bw}" y="${Math.min(y0, y1)}" width="${bw * 0.95}" height="${Math.abs(y1 - y0)}" fill="${s.color}"/>`);
    });
    parts.push(`<text x="${padL + gi * gw + gw / 2}" y="${padT + ph + 14}" text-anchor="middle" fill="#404040">${esc(cats[i] || '')}</text>`);
  }
  parts.push(`<line x1="${padL}" x2="${padL + pw}" y1="${y(Math.max(0, min))}" y2="${y(Math.max(0, min))}" stroke="#a6a6a6"/>`);
  // legend
  let lx = padL;
  series.forEach((s) => {
    parts.push(`<rect x="${lx}" y="${h - 14}" width="9" height="9" fill="${s.color}"/><text x="${lx + 13}" y="${h - 6}" fill="#404040">${esc(s.name)}</text>`);
    lx += 20 + Math.min(220, s.name.length * 6);
  });
  parts.push('</svg>');
  return parts.join('');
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

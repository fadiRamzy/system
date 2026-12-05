// Excel number-format rendering (the subset of syntax used by the workbook, plus
// the general rules: sections, literals, escapes, _ padding, * fill, colours,
// thousands separators, scaling commas, percent, ?-alignment, @ text, dates).
import { isErr, numToText } from './engine.js';

const cache = new Map();

function splitSections(fmt) {
  const out = []; let cur = ''; let q = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '"') { q = !q; cur += ch; continue; }
    if (!q && ch === '\\') { cur += ch + (fmt[i + 1] || ''); i++; continue; }
    if (!q && ch === ';') { out.push(cur); cur = ''; continue; }
    cur += ch;
  }
  out.push(cur);
  return out;
}

// Tokenize a section into literal text and a numeric/date pattern.
function parseSection(sec) {
  const bare = sec.replace(/\[[^\]]*\]|"[^"]*"|\\./g, '');
  const s = { color: null, cond: null, toks: [], isDate: false, isText: false, pct: 0, hasNum: false };
  let i = 0;
  while (i < sec.length) {
    const ch = sec[i];
    if (ch === '[') {
      const j = sec.indexOf(']', i);
      const inner = sec.slice(i + 1, j);
      if (/^(red|black|blue|green|white|yellow|magenta|cyan|color\d+)$/i.test(inner)) s.color = inner.toLowerCase();
      else if (/^[<>=]/.test(inner)) { const m = /^(<=|>=|<>|<|>|=)(-?[\d.]+)$/.exec(inner); if (m) s.cond = [m[1], parseFloat(m[2])]; }
      // [$-xxxx] locale/calendar tags and [$sym-xxx] currency: render symbol part only
      else if (inner[0] === '$') { const sym = inner.slice(1).split('-')[0]; if (sym) s.toks.push({ lit: sym }); }
      i = j + 1; continue;
    }
    if (ch === '"') { const j = sec.indexOf('"', i + 1); s.toks.push({ lit: sec.slice(i + 1, j) }); i = j + 1; continue; }
    if (ch === '\\') { s.toks.push({ lit: sec[i + 1] || '' }); i += 2; continue; }
    if (ch === '_') { s.toks.push({ pad: sec[i + 1] || ' ' }); i += 2; continue; }
    if (ch === '*') { s.toks.push({ fill: sec[i + 1] || ' ' }); i += 2; continue; }
    if (ch === '@') { s.isText = true; s.toks.push({ text: true }); i++; continue; }
    if (/[yYmMdDhHsS]/.test(ch) && !/[0#?]/.test(bare)) {
      const m = /^(yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s)/i.exec(sec.slice(i));
      s.isDate = true; s.toks.push({ date: m[1].toLowerCase() }); i += m[1].length; continue;
    }
    if (/[0#?.,%Ee]/.test(ch)) {
      if (ch === 'E' || ch === 'e') { s.toks.push({ lit: ch }); i++; continue; }
      let j = i, pat = '';
      while (j < sec.length && /[0#?.,%]/.test(sec[j])) { pat += sec[j]; j++; }
      s.toks.push({ num: pat }); s.hasNum = true;
      s.pct += (pat.match(/%/g) || []).length;
      i = j; continue;
    }
    s.toks.push({ lit: ch }); i++;
  }
  return s;
}

function compileFormat(fmt) {
  if (!fmt || fmt === 'General') return null;
  const secs = splitSections(fmt).map(parseSection);
  return secs;
}

function groupThousands(intStr) {
  return intStr.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

// Render |n| through a numeric pattern like "#,##0.00" / "0%" / "#,##0_-"
function renderNumber(n, pats) {
  // merge all num tokens of the section into one pattern (they are contiguous in practice)
  const pat = pats.join('');
  const pct = (pat.match(/%/g) || []).length;
  let p = pat.replace(/%/g, '');
  // trailing commas scale by 1000
  let scale = 0;
  while (p.endsWith(',')) { scale++; p = p.slice(0, -1); }
  const thousands = p.includes(',');
  p = p.replace(/,/g, '');
  const [ip, fp = ''] = p.split('.');
  let v = n * Math.pow(100, pct) / Math.pow(1000, scale);
  const decs = fp.length;
  let s = roundHalfAway(v, decs);
  let [is, fs = ''] = s.split('.');
  // integer part: minimum digits = count of 0 in ip; ? pads with spaces
  const minInt = (ip.match(/0/g) || []).length;
  const qInt = (ip.match(/\?/g) || []).length;
  if (is === '0' && minInt === 0) is = '';
  while (is.length < minInt) is = '0' + is;
  if (thousands && is) is = groupThousands(is);
  if (qInt && is.length < minInt + qInt) is = ' '.repeat(minInt + qInt - is.length) + is;
  // fraction: 0 forced, # optional, ? space
  let f = '';
  for (let k = 0; k < fp.length; k++) {
    const d = fs[k] || '0';
    f += d;
  }
  // strip trailing optional digits
  let cut = f.length;
  for (let k = fp.length - 1; k >= 0; k--) {
    if (fp[k] === '0') break;
    if (f[k] === '0') { cut = k; } else break;
  }
  let frac = f.slice(0, cut);
  for (let k = cut; k < fp.length; k++) if (fp[k] === '?') frac += ' ';
  let out = is;
  if (fp.length) out += (frac.length || p.includes('.') ? '.' : '') + frac;
  if (out.endsWith('.') && frac === '') out = out; // Excel keeps the point for "0."
  return out + '%'.repeat(pct);
}

// Round |v| to `decs` decimals, half away from zero, working on the 15-significant-
// digit decimal representation (what Excel displays), never on binary artefacts.
export function roundHalfAway(v, decs) {
  v = Math.abs(v);
  if (v === 0) return decs ? '0.' + '0'.repeat(decs) : '0';
  let [mant, exp] = v.toExponential(14).split('e');
  let digits = mant.replace('.', '');
  let e = parseInt(exp, 10);
  // digits represent d.ddd... x 10^e ; integer part length = e+1
  let intLen = e + 1;
  if (intLen <= 0) { digits = '0'.repeat(1 - intLen) + digits; intLen = 1; }
  const keep = intLen + decs;
  if (keep < 0) return decs ? '0.' + '0'.repeat(decs) : '0';
  let kept = digits.slice(0, keep).padEnd(keep, '0');
  const next = digits[keep] || '0';
  if (next >= '5') {
    const arr = kept.split('').map(Number);
    let k = arr.length - 1;
    while (k >= 0) { if (arr[k] === 9) { arr[k] = 0; k--; } else { arr[k]++; break; } }
    if (k < 0) { arr.unshift(1); intLen++; }
    kept = arr.join('');
  }
  let ip = kept.slice(0, intLen).replace(/^0+(?=\d)/, '') || '0';
  const fp = kept.slice(intLen);
  return decs ? ip + '.' + fp : ip;
}

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
export function serialToDate(serial) {
  // Excel 1900 system (with the 1900 leap-year bug for serials >= 60)
  const days = Math.floor(serial);
  const ms = Math.round((serial - days) * 86400000);
  const base = Date.UTC(1899, 11, 31);
  const d = new Date(base + (days - (days >= 60 ? 1 : 0)) * 86400000 + ms);
  return d;
}
export function dateToSerial(y, m, d) {
  const t = Date.UTC(y, m - 1, d);
  let serial = (t - Date.UTC(1899, 11, 31)) / 86400000;
  if (serial >= 60) serial += 1;
  return serial;
}
function renderDate(n, toks) {
  const d = serialToDate(n);
  const Y = d.getUTCFullYear(), M = d.getUTCMonth() + 1, D = d.getUTCDate();
  const hasTime = toks.some(t => t.date && /^[hs]/.test(t.date));
  let out = '';
  toks.forEach((t, k) => {
    if (t.date) {
      switch (t.date) {
        case 'yyyy': out += String(Y); break;
        case 'yy': out += String(Y % 100).padStart(2, '0'); break;
        case 'mmmm': out += MONTHS[M - 1]; break;
        case 'mmm': out += MONTHS[M - 1].slice(0, 3); break;
        case 'mm': {
          const prev = toks.slice(0, k).reverse().find(x => x.date);
          if (hasTime && prev && /^h/.test(prev.date)) out += String(d.getUTCMinutes()).padStart(2, '0');
          else out += String(M).padStart(2, '0');
          break;
        }
        case 'm': out += String(M); break;
        case 'dddd': out += DAYS[d.getUTCDay()]; break;
        case 'ddd': out += DAYS[d.getUTCDay()].slice(0, 3); break;
        case 'dd': out += String(D).padStart(2, '0'); break;
        case 'd': out += String(D); break;
        case 'hh': out += String(d.getUTCHours()).padStart(2, '0'); break;
        case 'h': out += String(d.getUTCHours()); break;
        case 'ss': out += String(d.getUTCSeconds()).padStart(2, '0'); break;
        case 's': out += String(d.getUTCSeconds()); break;
      }
    } else if (t.lit !== undefined) out += t.lit;
    else if (t.pad) out += ' ';
  });
  return out;
}

const COLORS = { red: '#FF0000', blue: '#0000FF', green: '#008000', black: '#000000', white: '#FFFFFF', yellow: '#FFFF00', magenta: '#FF00FF', cyan: '#00FFFF' };

// General format: up to 11 characters, as Excel shows in a normal-width cell.
export function formatGeneral(n) {
  if (n === 0) return '0';
  const a = Math.abs(n);
  if (a >= 1e11 || a < 1e-9) {
    let s = n.toExponential(5).replace(/\.?0+e/, 'e');
    const [m, e] = s.split('e');
    const ei = parseInt(e, 10);
    return m + 'E' + (ei < 0 ? '-' : '+') + String(Math.abs(ei)).padStart(2, '0');
  }
  const intDigits = Math.max(1, Math.floor(Math.log10(a)) + 1);
  const maxLen = 11 - (n < 0 ? 1 : 0);
  const decs = Math.max(0, maxLen - intDigits - 1);
  let s = a.toFixed(Math.min(decs, 10));
  if (s.includes('.')) s = s.replace(/0+$/, '').replace(/\.$/, '');
  return (n < 0 ? '-' : '') + s;
}

// Returns { text, color } for a value under an Excel number format.
export function formatValue(v, fmt) {
  if (v === undefined || v === null || v === '') return { text: '' };
  if (isErr(v)) return { text: v.code };
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE' };
  if (!cache.has(fmt)) cache.set(fmt, compileFormat(fmt));
  const secs = cache.get(fmt);
  if (typeof v === 'string') {
    if (secs && secs[3] && secs[3].toks.some(t => t.text)) return applyTextSection(v, secs[3]);
    if (secs && secs.length === 1 && secs[0].isText) return applyTextSection(v, secs[0]);
    return { text: v };
  }
  if (!secs) return { text: formatGeneral(v) };
  let sec, n = v, signHandled = false;
  // conditional sections
  if (secs.some(s => s.cond)) {
    const test = (s) => { const [op, x] = s.cond; return op === '<' ? n < x : op === '>' ? n > x : op === '=' ? n === x : op === '<=' ? n <= x : op === '>=' ? n >= x : n !== x; };
    sec = secs.find(s => s.cond && test(s)) || secs.find(s => !s.cond) || secs[0];
    if (sec !== secs[0] || n >= 0) { n = Math.abs(n); signHandled = sec !== secs[0]; }
  } else if (v > 0 || secs.length === 1) { sec = secs[0]; }
  else if (v < 0) { sec = secs[1] || secs[0]; signHandled = !!secs[1]; n = secs[1] ? -v : v; }
  else { sec = secs[2] || secs[0]; }
  if (sec.isDate) return { text: renderDate(v, sec.toks), color: COLORS[sec.color] };
  const neg = n < 0 && !signHandled;
  const a = Math.abs(n);
  let out = '';
  let numDone = false;
  const pats = sec.toks.filter(t => t.num).map(t => t.num);
  // a zero section that rounds: Excel shows the negative section's sign only when non-zero
  let numStr = pats.length ? renderNumber(a, pats) : '';
  const showNeg = neg;
  for (const t of sec.toks) {
    if (t.num) { if (!numDone) { out += (showNeg ? '-' : '') + numStr; numDone = true; } }
    else if (t.lit !== undefined) out += t.lit;
    else if (t.pad) out += ' ';
    else if (t.fill) out += '';
    else if (t.text) out += numToText(v);
  }
  if (!pats.length && showNeg) out = '-' + out;
  return { text: out, color: COLORS[sec.color] };
}

function applyTextSection(v, sec) {
  let out = '';
  for (const t of sec.toks) {
    if (t.text) out += v;
    else if (t.lit !== undefined) out += t.lit;
    else if (t.pad) out += ' ';
  }
  return { text: out, color: COLORS[sec.color] };
}

export function isDateFormat(fmt) {
  if (!fmt || fmt === 'General') return false;
  if (!cache.has(fmt)) cache.set(fmt, compileFormat(fmt));
  const s = cache.get(fmt);
  return !!(s && s[0].isDate);
}
export function isPercentFormat(fmt) {
  if (!fmt || fmt === 'General') return false;
  if (!cache.has(fmt)) cache.set(fmt, compileFormat(fmt));
  const s = cache.get(fmt);
  return !!(s && s[0].pct);
}

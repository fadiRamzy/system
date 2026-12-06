// User-defined Excel formulas (A1 syntax). Entirely separate from the built-in
// formula templates: this module never reads or alters them.
import { ERR, XErr, isErr, errFromCode, textToNumber, numToText, makeCriteria, irr, cmpVals, toBool, toText, _internals } from './engine.js';
import { roundHalfAway } from './format.js';

const { FN } = _internals;
const toNum = _internals.toNum;

const AR_DIGITS = '٠١٢٣٤٥٦٧٨٩';
const colIdx = (s) => [...s.toUpperCase()].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
const colLetters = (c) => { let s = ''; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };

// ------------------------------------------------------------------ tokenizer
const CELL = '\\$?[A-Za-z]{1,3}\\$?\\d+';
const REF_RE = new RegExp('^(?:(?:\'((?:[^\']|\'\')+)\'|([^\\s!\'"()+\\-*/^&=<>,;:%]+))!)?(' + CELL + '(?::' + CELL + ')?|\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}|\\$?\\d+:\\$?\\d+)(?![A-Za-z0-9_.(])');
const NUM_RE = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/;
const NAME_RE = /^[A-Za-z_؀-ۿ][A-Za-z0-9_.؀-ۿ]*/;

function tokenize(src) {
  // normalise Arabic-Indic digits and separators outside string literals
  let t = '', inStr = false;
  for (const ch of src) {
    if (ch === '"') inStr = !inStr;
    if (!inStr) {
      const d = AR_DIGITS.indexOf(ch);
      if (d >= 0) { t += d; continue; }
      if (ch === '٫') { t += '.'; continue; }
      if (ch === '؛' || ch === '،') { t += ','; continue; }
    }
    t += ch;
  }
  src = t;
  const out = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') {
      let j = i + 1, s = '';
      for (;;) {
        if (j >= src.length) throw new Error('نص غير مغلق');
        if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; }
        s += src[j++];
      }
      out.push({ k: 'str', v: s }); i = j + 1; continue;
    }
    const rest = src.slice(i);
    let m = REF_RE.exec(rest);
    if (m) { out.push({ k: 'ref', sheet: m[1] !== undefined ? m[1].replace(/''/g, "'") : (m[2] !== undefined ? m[2] : null), a1: m[3] }); i += m[0].length; continue; }
    m = NUM_RE.exec(rest);
    if (m) { out.push({ k: 'num', v: parseFloat(m[0]) }); i += m[0].length; continue; }
    m = NAME_RE.exec(rest);
    if (m) { out.push({ k: 'name', v: m[0] }); i += m[0].length; continue; }
    const two = src.substr(i, 2);
    if (two === '<=' || two === '>=' || two === '<>') { out.push({ k: 'op', v: two }); i += 2; continue; }
    if ('+-*/^&=<>(),%:'.includes(ch) || ch === ';') { out.push({ k: 'op', v: ch === ';' ? ',' : ch }); i++; continue; }
    throw new Error('رمز غير متوقع: ' + ch);
  }
  return out;
}

// ------------------------------------------------------------------ parser
// precedence: comparison < & < +,- < *,/ < ^ < unary < %
function parse(src) {
  const toks = tokenize(src);
  let p = 0;
  const peek = () => toks[p];
  const isOp = (v) => toks[p] && toks[p].k === 'op' && toks[p].v === v;
  const expect = (v) => { if (!isOp(v)) throw new Error('متوقع ' + v); p++; };
  function cmp() {
    let l = cat();
    while (toks[p] && toks[p].k === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(toks[p].v)) {
      const op = toks[p++].v; l = { t: 'cmp', op, l, r: cat() };
    }
    return l;
  }
  function cat() { let l = add(); while (isOp('&')) { p++; l = { t: 'bin', op: '&', l, r: add() }; } return l; }
  function add() {
    let l = mul();
    while (isOp('+') || isOp('-')) { const op = toks[p++].v; l = { t: 'bin', op, l, r: mul() }; }
    return l;
  }
  function mul() {
    let l = pow();
    while (isOp('*') || isOp('/')) { const op = toks[p++].v; l = { t: 'bin', op, l, r: pow() }; }
    return l;
  }
  function pow() {
    let l = unary();
    while (isOp('^')) { p++; l = { t: 'bin', op: '^', l, r: unary() }; }
    return l;
  }
  function unary() {
    if (isOp('-')) { p++; return { t: 'neg', e: unary() }; }
    if (isOp('+')) { p++; return unary(); }
    return post();
  }
  function post() {
    let e = prim();
    while (isOp('%')) { p++; e = { t: 'pct', e }; }
    return e;
  }
  function prim() {
    const t = toks[p];
    if (!t) throw new Error('صيغة غير مكتملة');
    if (t.k === 'num') { p++; return { t: 'lit', v: t.v }; }
    if (t.k === 'str') { p++; return { t: 'lit', v: t.v }; }
    if (t.k === 'ref') { p++; return { t: 'ref', sheet: t.sheet, a1: t.a1 }; }
    if (t.k === 'name') {
      p++;
      if (isOp('(')) {
        p++;
        const args = [];
        if (isOp(')')) { p++; return { t: 'fn', name: t.v.toUpperCase(), args }; }
        for (;;) {
          if (isOp(',') || isOp(')')) args.push({ t: 'missing' }); else args.push(cmp());
          if (isOp(',')) { p++; continue; }
          expect(')'); break;
        }
        return { t: 'fn', name: t.v.toUpperCase(), args };
      }
      const u = t.v.toUpperCase();
      if (u === 'TRUE') return { t: 'lit', v: true };
      if (u === 'FALSE') return { t: 'lit', v: false };
      return { t: 'err', e: 'NAME' };
    }
    if (t.k === 'op' && t.v === '(') { p++; const e = cmp(); expect(')'); return e; }
    throw new Error('رمز غير متوقع');
  }
  const ast = cmp();
  if (p < toks.length) throw new Error('رمز غير متوقع');
  return ast;
}

// ------------------------------------------------------------------ evaluation
const G = (s, r1, c1, r2, c2) => ({ __range: true, s, r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) });
const blank0 = (v) => (v === undefined || v === null ? 0 : v);

function cellsOf(ctx, a) {
  const out = [];
  const vals = ctx.vals[a.s], nc = ctx.ncols[a.s];
  for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) out.push(vals[r * nc + c]);
  return out;
}
const dims = (a) => ({ rows: a.r2 - a.r1 + 1, cols: a.c2 - a.c1 + 1 });
const cellAt = (ctx, a, i, j) => ctx.vals[a.s][(a.r1 + i) * ctx.ncols[a.s] + a.c1 + j];

class Ev {
  constructor(ctx, si, r, c) { this.ctx = ctx; this.si = si; this.r = r; this.c = c; }
  // scalar value of an evaluated node (implicit intersection for ranges)
  sc(v) {
    if (v && v.__range) {
      let rr, cc;
      if (v.r1 === v.r2 && v.c1 === v.c2) { rr = v.r1; cc = v.c1; }
      else if (v.r1 === v.r2 && this.c >= v.c1 && this.c <= v.c2) { rr = v.r1; cc = this.c; }
      else if (v.c1 === v.c2 && this.r >= v.r1 && this.r <= v.r2) { rr = this.r; cc = v.c1; }
      else return ERR.VALUE;
      return this.ctx.vals[v.s][rr * this.ctx.ncols[v.s] + cc];
    }
    return v;
  }
  ev(n) {
    switch (n.t) {
      case 'lit': return n.v;
      case 'err': return ERR[n.e];
      case 'missing': return undefined;
      case 'ref': return n.range;            // resolved at compile time
      case 'neg': { const a = this.sc(this.ev(n.e)); const x = toNum(a); return isErr(x) ? x : -x; }
      case 'pct': { const x = toNum(this.sc(this.ev(n.e))); return isErr(x) ? x : x / 100; }
      case 'bin': {
        const a = this.sc(this.ev(n.l)), b = this.sc(this.ev(n.r));
        if (n.op === '&') { if (isErr(a)) return a; if (isErr(b)) return b; return toText(a) + toText(b); }
        const x = toNum(a); if (isErr(x)) return x;
        const y = toNum(b); if (isErr(y)) return y;
        let v;
        switch (n.op) {
          case '+': v = x + y; break;
          case '-': v = x - y; break;
          case '*': v = x * y; break;
          case '/': if (y === 0) return ERR.DIV0; v = x / y; break;
          case '^':
            if (x === 0 && y === 0) return ERR.NUM;
            if (x === 0 && y < 0) return ERR.DIV0;
            v = Math.pow(x, y); break;
        }
        return isFinite(v) ? v : ERR.NUM;
      }
      case 'cmp': {
        const a = this.sc(this.ev(n.l)), b = this.sc(this.ev(n.r));
        if (isErr(a)) return a; if (isErr(b)) return b;
        const c = cmpVals(a, b);
        switch (n.op) {
          case '=': return c === 0; case '<>': return c !== 0;
          case '<': return c < 0; case '>': return c > 0;
          case '<=': return c <= 0; default: return c >= 0;
        }
      }
      case 'fn': return this.call(n);
    }
    return ERR.VALUE;
  }
  call(n) {
    const name = n.name;
    // lazy functions
    if (name === 'IF') {
      if (n.args.length < 2 || n.args.length > 3) return ERR.VALUE;
      const c = toBool(this.sc(this.ev(n.args[0]))); if (isErr(c)) return c;
      if (c) return n.args[1].t === 'missing' ? 0 : this.ev(n.args[1]);
      if (n.args.length < 3) return false;
      return n.args[2].t === 'missing' ? 0 : this.ev(n.args[2]);
    }
    if (name === 'IFERROR') {
      if (n.args.length !== 2) return ERR.VALUE;
      const v = this.sc(this.ev(n.args[0]));
      return isErr(v) ? this.ev(n.args[1]) : v;
    }
    if (name === 'IFNA') {
      if (n.args.length !== 2) return ERR.VALUE;
      const v = this.sc(this.ev(n.args[0]));
      return isErr(v) && v.code === '#N/A' ? this.ev(n.args[1]) : v;
    }
    if (name === 'IFS') {
      for (let i = 0; i + 1 < n.args.length; i += 2) {
        const c = toBool(this.sc(this.ev(n.args[i]))); if (isErr(c)) return c;
        if (c) return this.ev(n.args[i + 1]);
      }
      return ERR.NA;
    }
    if (name === 'CHOOSE') {
      const k = toNum(this.sc(this.ev(n.args[0]))); if (isErr(k)) return k;
      const i = Math.trunc(k);
      if (i < 1 || i >= n.args.length) return ERR.VALUE;
      return this.ev(n.args[i]);
    }
    const fn = IMPL[name];
    if (!fn) return ERR.NAME;
    const args = n.args.map(a => (a.t === 'missing' ? { k: 'missing' } : this.ev(a)));
    return fn(this, args);
  }
}

// ---- helpers for function implementations
const S = (e, v) => e.sc(v);
// numeric scalar argument
function num(e, v, dflt) {
  if (v && v.k === 'missing') return dflt === undefined ? 0 : dflt;
  const x = toNum(S(e, v)); return x;
}
// collect numbers across args: ranges contribute only numbers; scalars are coerced
function collect(e, args, withBool) {
  const list = [];
  for (const a of args) {
    if (a && a.k === 'missing') continue;
    if (a && a.__range) {
      for (const v of cellsOf(e.ctx, a)) {
        if (isErr(v)) return v;
        if (typeof v === 'number') list.push(v);
        else if (withBool && typeof v === 'boolean') list.push(v ? 1 : 0);
      }
    } else {
      if (isErr(a)) return a;
      if (a === undefined) continue;
      const x = toNum(a); if (isErr(x)) return x; list.push(x);
    }
  }
  return list;
}
const withNums = (fn) => (e, args) => { const l = collect(e, args); return isErr(l) ? l : fn(l); };
function round(x, d, mode) {
  if (!isFinite(x)) return ERR.NUM;
  d = Math.trunc(d);
  if (mode === 'near') {
    if (d >= 0) { const s = roundHalfAway(x, Math.min(d, 15)); const v = parseFloat(s); return x < 0 ? -v : v; }
    const f = Math.pow(10, -d); const v = Math.round(Math.abs(x) / f + 1e-12) * f; return x < 0 ? -v : v;
  }
  const f = Math.pow(10, d);
  const s = Math.abs(x) * f;
  const rs = parseFloat(s.toPrecision(15));
  const up = mode === 'up' ? Math.ceil(rs) : Math.floor(rs);
  const v = up / f;
  return x < 0 ? -v : v;
}
function crit2(e, rngArgs) {
  // pairs of (range, criteria) -> predicate over index
  const preds = [];
  let size = null;
  for (let i = 0; i + 1 < rngArgs.length; i += 2) {
    const rg = rngArgs[i];
    if (!rg || !rg.__range) return ERR.VALUE;
    const d = dims(rg);
    if (size && (size.rows !== d.rows || size.cols !== d.cols)) return ERR.VALUE;
    size = d;
    let cv = S(e, rngArgs[i + 1]);
    if (isErr(cv)) return cv;
    preds.push([rg, makeCriteria(cv)]);
  }
  return { preds, size };
}
function matchIdx(e, preds, size) {
  const idx = [];
  for (let i = 0; i < size.rows; i++) for (let j = 0; j < size.cols; j++) {
    if (preds.every(([rg, m]) => m(cellAt(e.ctx, rg, i, j)))) idx.push([i, j]);
  }
  return idx;
}
function serialToYMD(n) { const d = new Date(Math.round((Math.floor(n) - 25569) * 86400000)); return d; }
function ymdToSerial(y, m, d) { return Math.round(Date.UTC(y, m - 1, d) / 86400000) + 25569; }

function pmtCalc(rate, nper, pv, fv, type) {
  if (rate === 0) return -(pv + fv) / nper;
  const p = Math.pow(1 + rate, nper);
  return -(rate * (pv * p + fv)) / ((1 + rate * type) * (p - 1));
}

const IMPL = {
  // built-in implementations reused unchanged
  SUM: (e, a) => FN.SUM(e.ctx, a.map(x => (x && x.k === 'missing' ? 0 : (x && x.__range ? x : S(e, x))))),
  AVERAGE: (e, a) => FN.AVERAGE(e.ctx, a),
  MIN: (e, a) => FN.MIN(e.ctx, a),
  AND: (e, a) => FN.AND(e.ctx, a),
  IRR: (e, a) => FN.IRR(e.ctx, a),
  SUMIF: (e, a) => FN.SUMIF(e.ctx, a),
  MAX: (e, a) => {
    const l = collect(e, a); if (isErr(l)) return l;
    return l.length ? l.reduce((m, x) => (x > m ? x : m), -Infinity) : 0;
  },
  OR: (e, a) => {
    let res = false, any = false;
    for (const x of a) {
      if (x && x.__range) {
        for (const v of cellsOf(e.ctx, x)) { if (isErr(v)) return v; if (typeof v === 'number' || typeof v === 'boolean') { any = true; if (toBool(v)) res = true; } }
      } else {
        if (isErr(x)) return x; if (x === undefined || (x && x.k === 'missing')) continue;
        const b = toBool(x); if (isErr(b)) return b; any = true; if (b) res = true;
      }
    }
    return any ? res : ERR.VALUE;
  },
  NOT: (e, a) => { const b = toBool(S(e, a[0])); return isErr(b) ? b : !b; },
  XOR: (e, a) => { let n = 0; for (const x of a) { for (const v of (x && x.__range ? cellsOf(e.ctx, x) : [x])) { if (isErr(v)) return v; if (typeof v === 'number' || typeof v === 'boolean') if (toBool(v)) n++; } } return n % 2 === 1; },
  TRUE: () => true, FALSE: () => false,
  COUNT: (e, a) => {
    let n = 0;
    for (const x of a) {
      if (x && x.__range) { for (const v of cellsOf(e.ctx, x)) if (typeof v === 'number') n++; }
      else if (x !== undefined && !(x && x.k === 'missing') && !isErr(x) && !isErr(toNum(x))) n++;
    }
    return n;
  },
  COUNTA: (e, a) => {
    let n = 0;
    for (const x of a) {
      if (x && x.__range) { for (const v of cellsOf(e.ctx, x)) if (v !== undefined && v !== null && v !== '') n++; }
      else if (!(x && x.k === 'missing')) n++;
    }
    return n;
  },
  COUNTBLANK: (e, a) => { if (!a[0] || !a[0].__range) return ERR.VALUE; return cellsOf(e.ctx, a[0]).filter(v => v === undefined || v === null || v === '').length; },
  COUNTIF: (e, a) => {
    const c = crit2(e, a.slice(0, 2)); if (isErr(c)) return c;
    return matchIdx(e, c.preds, c.size).length;
  },
  COUNTIFS: (e, a) => {
    const c = crit2(e, a); if (isErr(c)) return c;
    return matchIdx(e, c.preds, c.size).length;
  },
  SUMIFS: (e, a) => {
    const sr = a[0]; if (!sr || !sr.__range) return ERR.VALUE;
    const c = crit2(e, a.slice(1)); if (isErr(c)) return c;
    const d = dims(sr); if (d.rows !== c.size.rows || d.cols !== c.size.cols) return ERR.VALUE;
    let s = 0;
    for (const [i, j] of matchIdx(e, c.preds, c.size)) { const v = cellAt(e.ctx, sr, i, j); if (isErr(v)) return v; if (typeof v === 'number') s += v; }
    return s;
  },
  AVERAGEIF: (e, a) => {
    const rg = a[0]; if (!rg || !rg.__range) return ERR.VALUE;
    const tgt = a[2] && a[2].__range ? a[2] : rg;
    const c = crit2(e, [rg, a[1]]); if (isErr(c)) return c;
    let s = 0, n = 0;
    for (const [i, j] of matchIdx(e, c.preds, c.size)) { const v = cellAt(e.ctx, tgt, i, j); if (isErr(v)) return v; if (typeof v === 'number') { s += v; n++; } }
    return n ? s / n : ERR.DIV0;
  },
  AVERAGEIFS: (e, a) => {
    const sr = a[0]; if (!sr || !sr.__range) return ERR.VALUE;
    const c = crit2(e, a.slice(1)); if (isErr(c)) return c;
    let s = 0, n = 0;
    for (const [i, j] of matchIdx(e, c.preds, c.size)) { const v = cellAt(e.ctx, sr, i, j); if (isErr(v)) return v; if (typeof v === 'number') { s += v; n++; } }
    return n ? s / n : ERR.DIV0;
  },
  PRODUCT: withNums(l => (l.length ? l.reduce((p, x) => p * x, 1) : 0)),
  MEDIAN: withNums(l => { if (!l.length) return ERR.NUM; const s = [...l].sort((x, y) => x - y); const m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; }),
  LARGE: (e, a) => { const l = collect(e, [a[0]]); if (isErr(l)) return l; const k = num(e, a[1]); if (isErr(k)) return k; const s = l.sort((x, y) => y - x); return k >= 1 && k <= s.length ? s[Math.ceil(k) - 1] : ERR.NUM; },
  SMALL: (e, a) => { const l = collect(e, [a[0]]); if (isErr(l)) return l; const k = num(e, a[1]); if (isErr(k)) return k; const s = l.sort((x, y) => x - y); return k >= 1 && k <= s.length ? s[Math.ceil(k) - 1] : ERR.NUM; },
  STDEV: withNums(l => { if (l.length < 2) return ERR.DIV0; const m = l.reduce((x, y) => x + y, 0) / l.length; return Math.sqrt(l.reduce((s, x) => s + (x - m) ** 2, 0) / (l.length - 1)); }),
  VAR: withNums(l => { if (l.length < 2) return ERR.DIV0; const m = l.reduce((x, y) => x + y, 0) / l.length; return l.reduce((s, x) => s + (x - m) ** 2, 0) / (l.length - 1); }),
  SUMPRODUCT: (e, a) => {
    if (!a.length) return ERR.VALUE;
    const arrs = a.map(x => (x && x.__range ? x : null));
    if (arrs.some(x => !x)) { return ERR.VALUE; }
    const d = dims(arrs[0]);
    if (arrs.some(x => dims(x).rows !== d.rows || dims(x).cols !== d.cols)) return ERR.VALUE;
    let s = 0;
    for (let i = 0; i < d.rows; i++) for (let j = 0; j < d.cols; j++) {
      let p = 1;
      for (const x of arrs) { const v = cellAt(e.ctx, x, i, j); if (isErr(v)) return v; p *= typeof v === 'number' ? v : 0; }
      s += p;
    }
    return s;
  },
  ABS: (e, a) => { const x = num(e, a[0]); return isErr(x) ? x : Math.abs(x); },
  SIGN: (e, a) => { const x = num(e, a[0]); return isErr(x) ? x : Math.sign(x); },
  INT: (e, a) => { const x = num(e, a[0]); return isErr(x) ? x : Math.floor(x); },
  TRUNC: (e, a) => { const x = num(e, a[0]); if (isErr(x)) return x; const d = num(e, a[1], 0); if (isErr(d)) return d; const f = Math.pow(10, Math.trunc(d)); return Math.trunc(parseFloat((x * f).toPrecision(15))) / f; },
  ROUND: (e, a) => { const x = num(e, a[0]), d = num(e, a[1]); return isErr(x) ? x : isErr(d) ? d : round(x, d, 'near'); },
  ROUNDUP: (e, a) => { const x = num(e, a[0]), d = num(e, a[1]); return isErr(x) ? x : isErr(d) ? d : round(x, d, 'up'); },
  ROUNDDOWN: (e, a) => { const x = num(e, a[0]), d = num(e, a[1]); return isErr(x) ? x : isErr(d) ? d : round(x, d, 'down'); },
  CEILING: (e, a) => { const x = num(e, a[0]), s = num(e, a[1], 1); if (isErr(x)) return x; if (isErr(s)) return s; if (s === 0) return 0; return Math.ceil(parseFloat((x / s).toPrecision(15))) * s; },
  FLOOR: (e, a) => { const x = num(e, a[0]), s = num(e, a[1], 1); if (isErr(x)) return x; if (isErr(s)) return s; if (s === 0) return ERR.DIV0; return Math.floor(parseFloat((x / s).toPrecision(15))) * s; },
  MOD: (e, a) => { const x = num(e, a[0]), y = num(e, a[1]); if (isErr(x)) return x; if (isErr(y)) return y; if (y === 0) return ERR.DIV0; return x - y * Math.floor(x / y); },
  POWER: (e, a) => { const x = num(e, a[0]), y = num(e, a[1]); if (isErr(x)) return x; if (isErr(y)) return y; if (x === 0 && y === 0) return ERR.NUM; if (x === 0 && y < 0) return ERR.DIV0; const v = Math.pow(x, y); return isFinite(v) ? v : ERR.NUM; },
  SQRT: (e, a) => { const x = num(e, a[0]); if (isErr(x)) return x; return x < 0 ? ERR.NUM : Math.sqrt(x); },
  EXP: (e, a) => { const x = num(e, a[0]); if (isErr(x)) return x; const v = Math.exp(x); return isFinite(v) ? v : ERR.NUM; },
  LN: (e, a) => { const x = num(e, a[0]); if (isErr(x)) return x; return x <= 0 ? ERR.NUM : Math.log(x); },
  LOG10: (e, a) => { const x = num(e, a[0]); if (isErr(x)) return x; return x <= 0 ? ERR.NUM : Math.log10(x); },
  LOG: (e, a) => { const x = num(e, a[0]), b = num(e, a[1], 10); if (isErr(x)) return x; if (isErr(b)) return b; if (x <= 0 || b <= 0 || b === 1) return ERR.NUM; return Math.log(x) / Math.log(b); },
  PI: () => Math.PI,
  ISBLANK: (e, a) => { const v = a[0] && a[0].__range ? S(e, a[0]) : a[0]; return v === undefined || v === null; },
  ISNUMBER: (e, a) => typeof S(e, a[0]) === 'number',
  ISTEXT: (e, a) => typeof S(e, a[0]) === 'string',
  ISERROR: (e, a) => isErr(S(e, a[0])),
  ISERR: (e, a) => { const v = S(e, a[0]); return isErr(v) && v.code !== '#N/A'; },
  ISNA: (e, a) => { const v = S(e, a[0]); return isErr(v) && v.code === '#N/A'; },
  ISLOGICAL: (e, a) => typeof S(e, a[0]) === 'boolean',
  NA: () => ERR.NA,
  N: (e, a) => { const v = S(e, a[0]); if (isErr(v)) return v; return typeof v === 'number' ? v : typeof v === 'boolean' ? +v : 0; },
  VALUE: (e, a) => { const v = S(e, a[0]); if (isErr(v)) return v; if (typeof v === 'number') return v; return toNum(typeof v === 'string' ? v : toText(v)); },
  // text
  CONCATENATE: (e, a) => { let s = ''; for (const x of a) { const v = S(e, x); if (isErr(v)) return v; s += toText(v); } return s; },
  CONCAT: (e, a) => { let s = ''; for (const x of a) for (const v of (x && x.__range ? cellsOf(e.ctx, x) : [x])) { if (isErr(v)) return v; s += toText(v); } return s; },
  LEN: (e, a) => { const v = S(e, a[0]); return isErr(v) ? v : toText(v).length; },
  LEFT: (e, a) => { const v = S(e, a[0]); if (isErr(v)) return v; const n = num(e, a[1], 1); if (isErr(n)) return n; if (n < 0) return ERR.VALUE; return toText(v).slice(0, Math.trunc(n)); },
  RIGHT: (e, a) => { const v = S(e, a[0]); if (isErr(v)) return v; const n = num(e, a[1], 1); if (isErr(n)) return n; if (n < 0) return ERR.VALUE; const t = toText(v); return Math.trunc(n) === 0 ? '' : t.slice(-Math.trunc(n)); },
  MID: (e, a) => { const v = S(e, a[0]); if (isErr(v)) return v; const s = num(e, a[1]), n = num(e, a[2]); if (isErr(s)) return s; if (isErr(n)) return n; if (s < 1 || n < 0) return ERR.VALUE; return toText(v).substr(Math.trunc(s) - 1, Math.trunc(n)); },
  TRIM: (e, a) => { const v = S(e, a[0]); return isErr(v) ? v : toText(v).trim().replace(/ +/g, ' '); },
  UPPER: (e, a) => { const v = S(e, a[0]); return isErr(v) ? v : toText(v).toUpperCase(); },
  LOWER: (e, a) => { const v = S(e, a[0]); return isErr(v) ? v : toText(v).toLowerCase(); },
  TEXT: (e, a) => { const v = S(e, a[0]); if (isErr(v)) return v; const x = toNum(v); if (typeof x !== 'number') return toText(v); const f = toText(S(e, a[1])); const m = /0(?:\.(0+))?/.exec(f); const d = m && m[1] ? m[1].length : 0; let s = roundHalfAway(x, d); if (/#,##|,/.test(f)) s = s.replace(/\B(?=(\d{3})+(?!\d))/g, (mm, off, str) => (str.indexOf('.') >= 0 && off > str.indexOf('.') ? '' : ',')); return (x < 0 ? '-' : '') + s + (f.includes('%') ? '%' : ''); },
  // lookup
  VLOOKUP: (e, a) => lookup(e, a, true),
  HLOOKUP: (e, a) => lookup(e, a, false),
  INDEX: (e, a) => {
    const rg = a[0]; if (!rg || !rg.__range) return ERR.VALUE;
    const d = dims(rg);
    let i = num(e, a[1], 0), j = num(e, a[2], 0);
    if (isErr(i)) return i; if (isErr(j)) return j;
    i = Math.trunc(i); j = Math.trunc(j);
    if (d.rows === 1 && a.length === 2) { j = i; i = 1; } else if (d.cols === 1 && a.length === 2) { j = 1; }
    if (i < 0 || j < 0 || i > d.rows || j > d.cols) return ERR.REF;
    if (i === 0 && j === 0) return rg;
    if (i === 0) return G(rg.s, rg.r1, rg.c1 + j - 1, rg.r2, rg.c1 + j - 1);
    if (j === 0) return G(rg.s, rg.r1 + i - 1, rg.c1, rg.r1 + i - 1, rg.c2);
    return G(rg.s, rg.r1 + i - 1, rg.c1 + j - 1, rg.r1 + i - 1, rg.c1 + j - 1);
  },
  MATCH: (e, a) => {
    const rg = a[1]; if (!rg || !rg.__range) return ERR.VALUE;
    const key = S(e, a[0]); if (isErr(key)) return key;
    const mt = num(e, a[2], 1); if (isErr(mt)) return mt;
    const list = cellsOf(e.ctx, rg);
    if (mt === 0) {
      const m = typeof key === 'string' ? makeCriteria('=' + key) : (v => v !== undefined && typeof v === typeof key && cmpVals(v, key) === 0);
      const i = list.findIndex(v => (typeof key === 'string' ? (typeof v === 'string' && m(v)) : m(v)));
      return i < 0 ? ERR.NA : i + 1;
    }
    let best = -1;
    for (let i = 0; i < list.length; i++) {
      const v = list[i]; if (v === undefined || typeof v !== typeof key) continue;
      const c = cmpVals(v, key);
      if (mt > 0 ? c <= 0 : c >= 0) best = i; else if (mt > 0 || true) { if (mt > 0) break; }
    }
    return best < 0 ? ERR.NA : best + 1;
  },
  ROW: (e, a) => (a[0] && a[0].__range ? a[0].r1 : e.r),
  COLUMN: (e, a) => (a[0] && a[0].__range ? a[0].c1 : e.c),
  ROWS: (e, a) => (a[0] && a[0].__range ? dims(a[0]).rows : ERR.VALUE),
  COLUMNS: (e, a) => (a[0] && a[0].__range ? dims(a[0]).cols : ERR.VALUE),
  // dates
  DATE: (e, a) => { const y = num(e, a[0]), m = num(e, a[1]), d = num(e, a[2]); if (isErr(y)) return y; if (isErr(m)) return m; if (isErr(d)) return d; let yy = Math.trunc(y); if (yy >= 0 && yy < 1900) yy += 1900; return ymdToSerial(yy, Math.trunc(m), Math.trunc(d)); },
  YEAR: (e, a) => { const x = num(e, a[0]); return isErr(x) ? x : serialToYMD(x).getUTCFullYear(); },
  MONTH: (e, a) => { const x = num(e, a[0]); return isErr(x) ? x : serialToYMD(x).getUTCMonth() + 1; },
  DAY: (e, a) => { const x = num(e, a[0]); return isErr(x) ? x : serialToYMD(x).getUTCDate(); },
  TODAY: () => { const n = new Date(); return ymdToSerial(n.getFullYear(), n.getMonth() + 1, n.getDate()); },
  // financial
  NPV: (e, a) => {
    const rate = num(e, a[0]); if (isErr(rate)) return rate;
    const l = collect(e, a.slice(1)); if (isErr(l)) return l;
    if (rate === -1) return ERR.DIV0;
    return l.reduce((s, x, i) => s + x / Math.pow(1 + rate, i + 1), 0);
  },
  PMT: (e, a) => { const r = num(e, a[0]), n = num(e, a[1]), pv = num(e, a[2]), fv = num(e, a[3], 0), t = num(e, a[4], 0); for (const x of [r, n, pv, fv, t]) if (isErr(x)) return x; if (n === 0) return ERR.NUM; return pmtCalc(r, n, pv, fv, t ? 1 : 0); },
  FV: (e, a) => { const r = num(e, a[0]), n = num(e, a[1]), pmt = num(e, a[2], 0), pv = num(e, a[3], 0), t = num(e, a[4], 0); for (const x of [r, n, pmt, pv, t]) if (isErr(x)) return x; if (r === 0) return -(pv + pmt * n); const p = Math.pow(1 + r, n); return -(pv * p + pmt * (1 + r * (t ? 1 : 0)) * (p - 1) / r); },
  PV: (e, a) => { const r = num(e, a[0]), n = num(e, a[1]), pmt = num(e, a[2], 0), fv = num(e, a[3], 0), t = num(e, a[4], 0); for (const x of [r, n, pmt, fv, t]) if (isErr(x)) return x; if (r === 0) return -(fv + pmt * n); const p = Math.pow(1 + r, n); return -(fv + pmt * (1 + r * (t ? 1 : 0)) * (p - 1) / r) / p; },
  NPER: (e, a) => { const r = num(e, a[0]), pmt = num(e, a[1]), pv = num(e, a[2]), fv = num(e, a[3], 0), t = num(e, a[4], 0); for (const x of [r, pmt, pv, fv, t]) if (isErr(x)) return x; const k = 1 + r * (t ? 1 : 0); if (r === 0) return pmt === 0 ? ERR.NUM : -(pv + fv) / pmt; const x1 = pmt * k - fv * r, x2 = pmt * k + pv * r; if (x2 === 0 || x1 / x2 <= 0) return ERR.NUM; return Math.log(x1 / x2) / Math.log(1 + r); },
  RATE: (e, a) => { const n = num(e, a[0]), pmt = num(e, a[1]), pv = num(e, a[2]), fv = num(e, a[3], 0), t = num(e, a[4], 0), g = num(e, a[5], 0.1); for (const x of [n, pmt, pv, fv, t, g]) if (isErr(x)) return x; let r = g; const k = t ? 1 : 0; for (let it = 0; it < 100; it++) { const p = Math.pow(1 + r, n); const f = pv * p + pmt * (1 + r * k) * (p - 1) / r + fv; const h = 1e-7; const p2 = Math.pow(1 + r + h, n); const f2 = pv * p2 + pmt * (1 + (r + h) * k) * (p2 - 1) / (r + h) + fv; const d = (f2 - f) / h; if (!isFinite(f) || d === 0) return ERR.NUM; const nr = r - f / d; if (Math.abs(nr - r) < 1e-10) return nr; r = nr; } return ERR.NUM; },
};
function lookup(e, a, vert) {
  const key = S(e, a[0]); if (isErr(key)) return key;
  const tb = a[1]; if (!tb || !tb.__range) return ERR.VALUE;
  const idx = num(e, a[2]); if (isErr(idx)) return idx;
  const approx = a[3] && a[3].k !== 'missing' ? toBool(S(e, a[3])) : true; if (isErr(approx)) return approx;
  const d = dims(tb);
  const n = vert ? d.rows : d.cols, m = vert ? d.cols : d.rows;
  const k = Math.trunc(idx);
  if (k < 1) return ERR.VALUE; if (k > m) return ERR.REF;
  const keyAt = (i) => (vert ? cellAt(e.ctx, tb, i, 0) : cellAt(e.ctx, tb, 0, i));
  const valAt = (i) => (vert ? cellAt(e.ctx, tb, i, k - 1) : cellAt(e.ctx, tb, k - 1, i));
  let found = -1;
  if (!approx) {
    for (let i = 0; i < n; i++) {
      const v = keyAt(i);
      if (typeof key === 'string' && typeof v === 'string') { if (makeCriteria('=' + key)(v)) { found = i; break; } }
      else if (typeof v === typeof key && v !== undefined && cmpVals(v, key) === 0) { found = i; break; }
    }
  } else {
    for (let i = 0; i < n; i++) {
      const v = keyAt(i); if (v === undefined || typeof v !== typeof key) continue;
      if (cmpVals(v, key) <= 0) found = i; else break;
    }
  }
  if (found < 0) return ERR.NA;
  const out = valAt(found);
  return out === undefined ? 0 : out;
}

// ------------------------------------------------------------------ compile
// Resolve a reference token to an absolute range descriptor (sheet index known).
function resolveRef(node, curSheet, wb) {
  let s = curSheet;
  if (node.sheet !== null) {
    const names = wb.sheetNames;
    let i = names.indexOf(node.sheet);
    if (i < 0) i = names.findIndex(n => n.trim() === node.sheet.trim());
    if (i < 0) return null;
    s = i;
  }
  const nr = wb.nrows[s] - 1, nc = wb.ncols[s] - 1;
  const a = node.a1.replace(/\$/g, '');
  let m;
  if ((m = /^([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?$/.exec(a))) {
    const c1 = colIdx(m[1]), r1 = +m[2];
    const c2 = m[3] ? colIdx(m[3]) : c1, r2 = m[4] ? +m[4] : r1;
    if (r1 < 1 || r2 < 1 || c1 < 1 || c2 < 1) return null;
    if (Math.max(r1, r2) > 1048576 || Math.max(c1, c2) > 16384) return null;
    return G(s, r1, c1, r2, c2);
  }
  if ((m = /^([A-Za-z]+):([A-Za-z]+)$/.exec(a))) return G(s, 1, colIdx(m[1]), nr, colIdx(m[2]));
  if ((m = /^(\d+):(\d+)$/.exec(a))) return G(s, +m[1], 1, +m[2], nc);
  return null;
}

// Compile a user formula typed in A1 syntax. Throws Error(message) on syntax errors.
// Returns { text, refs: [range], run(ctx, si, r, c) }.
export function compileUser(text, si, wb) {
  const body = text.trim().replace(/^=/, '');
  if (!body.trim()) throw new Error('صيغة فارغة');
  const ast = parse(body);
  const refs = [];
  const visit = (n) => {
    if (n.t === 'ref') {
      const g = resolveRef(n, si, wb);
      if (!g) { n.t = 'err'; n.e = n.sheet !== null && !wb.sheetNames.some(x => x.trim() === n.sheet.trim()) ? 'REF' : 'REF'; return; }
      // clamp to the sheet's addressable grid so whole-column refs stay cheap
      const R = Math.min(g.r2, wb.nrows[g.s] - 1), C = Math.min(g.c2, wb.ncols[g.s] - 1);
      n.range = G(g.s, Math.min(g.r1, R), Math.min(g.c1, C), R, C);
      refs.push(n.range);
      return;
    }
    if (n.l) visit(n.l); if (n.r) visit(n.r); if (n.e && typeof n.e === 'object') visit(n.e);
    if (n.args) n.args.forEach(visit);
  };
  visit(ast);
  const run = (ctx, s, r, c) => {
    const e = new Ev(ctx, s, r, c);
    let v = e.sc(e.ev(ast));
    if (v === undefined || v === null) v = 0;
    if (typeof v === 'number' && !isFinite(v)) return ERR.NUM;
    return v;
  };
  return { text: '=' + body, refs, run };
}

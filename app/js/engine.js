// Excel-compatible calculation engine for the workbook model.
// Formulas are stored as relative-R1C1 templates; each template is parsed once,
// compiled to a JS closure, and evaluated for every cell that uses it in a
// dependency-ordered (topological) pass.

export class XErr {
  constructor(code) { this.code = code; }
  toString() { return this.code; }
}
export const ERR = {
  DIV0: new XErr('#DIV/0!'), VALUE: new XErr('#VALUE!'), REF: new XErr('#REF!'),
  NAME: new XErr('#NAME?'), NUM: new XErr('#NUM!'), NA: new XErr('#N/A'), NULL: new XErr('#NULL!'),
};
const ERR_BY_CODE = Object.fromEntries(Object.values(ERR).map(e => [e.code, e]));
export const isErr = v => v instanceof XErr;
export const errFromCode = code => ERR_BY_CODE[code] || new XErr(code);

// ---------------------------------------------------------------- tokenizer
function tokenize(src) {
  const toks = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (ch === ' ') { i++; continue; }
    if (ch === '{') {
      const j = src.indexOf('}', i);
      toks.push({ t: 'ref', v: src.slice(i + 1, j) });
      i = j + 1; continue;
    }
    if (ch === '"') {
      let j = i + 1, s = '';
      for (;;) {
        if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; }
        s += src[j++];
      }
      toks.push({ t: 'str', v: s }); i = j + 1; continue;
    }
    if (ch === '#') {
      const m = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!)/.exec(src.slice(i));
      if (!m) throw new Error('bad error literal in ' + src);
      toks.push({ t: 'err', v: m[0] }); i += m[0].length; continue;
    }
    if (/[0-9.]/.test(ch)) {
      const m = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/.exec(src.slice(i));
      toks.push({ t: 'num', v: parseFloat(m[0]) }); i += m[0].length; continue;
    }
    if (/[A-Za-z_]/.test(ch)) {
      const m = /^[A-Za-z_][A-Za-z0-9_.]*/.exec(src.slice(i));
      const name = m[0].toUpperCase();
      i += m[0].length;
      if (src[i] === '(') { toks.push({ t: 'fn', v: name }); i++; continue; }
      if (name === 'TRUE' || name === 'FALSE') { toks.push({ t: 'bool', v: name === 'TRUE' }); continue; }
      throw new Error('unknown name ' + name + ' in ' + src);
    }
    const two = src.slice(i, i + 2);
    if (two === '<>' || two === '<=' || two === '>=') { toks.push({ t: 'op', v: two }); i += 2; continue; }
    if ('+-*/^&=<>%(),'.includes(ch)) { toks.push({ t: 'op', v: ch }); i++; continue; }
    throw new Error('bad char ' + ch + ' in ' + src);
  }
  return toks;
}

// ---------------------------------------------------------------- parser
// Excel precedence: : (range) > unary - > % > ^ > * / > + - > & > comparisons
function parse(src) {
  const toks = tokenize(src);
  let p = 0;
  const peek = () => toks[p];
  const isOp = (v) => toks[p] && toks[p].t === 'op' && toks[p].v === v;
  function expect(v) { if (!isOp(v)) throw new Error('expected ' + v + ' in ' + src); p++; }
  function cmp() {
    let l = concat();
    while (peek() && peek().t === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(peek().v)) {
      const op = toks[p++].v; l = { k: 'bin', op, l, r: concat() };
    }
    return l;
  }
  function concat() {
    let l = add();
    while (isOp('&')) { p++; l = { k: 'bin', op: '&', l, r: add() }; }
    return l;
  }
  function add() {
    let l = mul();
    while (isOp('+') || isOp('-')) { const op = toks[p++].v; l = { k: 'bin', op, l, r: mul() }; }
    return l;
  }
  function mul() {
    let l = pow();
    while (isOp('*') || isOp('/')) { const op = toks[p++].v; l = { k: 'bin', op, l, r: pow() }; }
    return l;
  }
  function pow() {
    let l = pct();
    while (isOp('^')) { p++; l = { k: 'bin', op: '^', l, r: pct() }; }
    return l;
  }
  function pct() {
    let e = unary();
    while (isOp('%')) { p++; e = { k: 'pct', e }; }
    return e;
  }
  function unary() {
    if (isOp('-')) { p++; return { k: 'neg', e: unary() }; }
    if (isOp('+')) { p++; return { k: 'pos', e: unary() }; }
    return primary();
  }
  function primary() {
    const t = toks[p++];
    if (!t) throw new Error('unexpected end in ' + src);
    if (t.t === 'num') return { k: 'num', v: t.v };
    if (t.t === 'str') return { k: 'str', v: t.v };
    if (t.t === 'bool') return { k: 'bool', v: t.v };
    if (t.t === 'err') return { k: 'err', v: t.v };
    if (t.t === 'ref') return { k: 'ref', ref: parseRef(t.v) };
    if (t.t === 'fn') {
      const args = [];
      if (!isOp(')')) {
        for (;;) {
          if (isOp(',') ) { args.push({ k: 'missing' }); p++; continue; }
          args.push(cmp());
          if (isOp(',')) { p++; if (isOp(')')) { args.push({ k: 'missing' }); } continue; }
          break;
        }
      }
      expect(')');
      return { k: 'fn', name: t.v, args };
    }
    if (t.t === 'op' && t.v === '(') { const e = cmp(); expect(')'); return e; }
    throw new Error('unexpected token ' + JSON.stringify(t) + ' in ' + src);
  }
  const ast = cmp();
  if (p !== toks.length) throw new Error('trailing tokens in ' + src);
  return ast;
}

const RC_RE = /^R(\[-?\d+\]|\d+)C(\[-?\d+\]|\d+)$/;
function parseRC(s) {
  const m = RC_RE.exec(s);
  if (!m) throw new Error('bad RC ' + s);
  const part = (x) => x[0] === '[' ? { rel: true, n: parseInt(x.slice(1, -1), 10) } : { rel: false, n: parseInt(x, 10) };
  return { r: part(m[1]), c: part(m[2]) };
}
function parseRef(s) {
  let sheet = null, body = s;
  const bang = s.lastIndexOf('!');
  if (bang >= 0) {
    sheet = s.slice(0, bang);
    if (sheet[0] === "'") sheet = sheet.slice(1, -1).replace(/''/g, "'");
    body = s.slice(bang + 1);
  }
  const [a, b] = body.split(':');
  return { sheet, a: parseRC(a), b: b ? parseRC(b) : null };
}

// ---------------------------------------------------------------- coercions
const NUM_TEXT_RE = /^[+-]?(?:\d{1,3}(?:,\d{3})+|\d*)(?:\.\d*)?(?:[eE][+-]?\d+)?%?$/;
export function textToNumber(s) {
  const t = s.trim();
  if (t === '' || !/\d/.test(t)) return null;
  let neg = false, x = t;
  if (/^\(.*\)$/.test(x)) { neg = true; x = x.slice(1, -1).trim(); }
  if (!NUM_TEXT_RE.test(x)) return null;
  let pct = false;
  if (x.endsWith('%')) { pct = true; x = x.slice(0, -1); }
  let n = parseFloat(x.replace(/,/g, ''));
  if (!isFinite(n)) return null;
  if (pct) n /= 100;
  return neg ? -n : n;
}
function toNum(v) {
  if (typeof v === 'number') return v;
  if (v === undefined || v === null) return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'string') { const n = textToNumber(v); return n === null ? ERR.VALUE : n; }
  return v; // error
}
function toBool(v) {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v === undefined || v === null) return false;
  if (typeof v === 'string') {
    const u = v.toUpperCase();
    if (u === 'TRUE') return true;
    if (u === 'FALSE') return false;
    return ERR.VALUE;
  }
  return v;
}
export function numToText(n) {
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  let s = n.toPrecision(15);
  if (s.includes('e')) {
    let [m, e] = s.split('e');
    if (m.includes('.')) m = m.replace(/0+$/, '').replace(/\.$/, '');
    const ei = parseInt(e, 10);
    return m + 'E' + (ei < 0 ? '-' : '+') + String(Math.abs(ei)).padStart(2, '0');
  }
  if (s.includes('.')) s = s.replace(/0+$/, '').replace(/\.$/, '');
  return s;
}
function toText(v) {
  if (typeof v === 'string') return v;
  if (typeof v === 'number') return numToText(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (v === undefined || v === null) return '';
  return v;
}

// Excel treats two numbers as equal in comparisons when they agree to 15 significant digits.
function approxEq(a, b) {
  if (a === b) return true;
  if (a === 0 || b === 0) return false;
  return Math.abs(a - b) <= Math.max(Math.abs(a), Math.abs(b)) * 1e-15;
}
// Rank of value types for comparison: numbers < text < booleans.
function cmpVals(a, b) {
  // blanks adopt the type of the other operand
  if (a === undefined || a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === undefined || b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const ta = typeof a === 'number' ? 0 : typeof a === 'string' ? 1 : 2;
  const tb = typeof b === 'number' ? 0 : typeof b === 'string' ? 1 : 2;
  if (ta !== tb) return ta < tb ? -1 : 1;
  if (ta === 0) return approxEq(a, b) ? 0 : (a < b ? -1 : 1);
  if (ta === 1) {
    const x = a.toLowerCase(), y = b.toLowerCase();
    return x === y ? 0 : (x < y ? -1 : 1);
  }
  return a === b ? 0 : (a ? 1 : -1);
}

// ---------------------------------------------------------------- operators
// Excel has no subnormal numbers: results below the smallest normal double are 0.
const MIN_NORMAL = 2.2250738585072014e-308;
const fz = (x) => (x !== 0 && Math.abs(x) < MIN_NORMAL ? 0 : x);
const R = {
  add(a, b) { a = toNum(a); if (isErr(a)) return a; b = toNum(b); if (isErr(b)) return b; return a + b; },
  sub(a, b) { a = toNum(a); if (isErr(a)) return a; b = toNum(b); if (isErr(b)) return b; return a - b; },
  mul(a, b) { a = toNum(a); if (isErr(a)) return a; b = toNum(b); if (isErr(b)) return b; return fz(a * b); },
  div(a, b) {
    a = toNum(a); if (isErr(a)) return a; b = toNum(b); if (isErr(b)) return b;
    if (b === 0) return ERR.DIV0; return fz(a / b);
  },
  pow(a, b) {
    a = toNum(a); if (isErr(a)) return a; b = toNum(b); if (isErr(b)) return b;
    if (a === 0 && b === 0) return ERR.NUM;
    if (a === 0 && b < 0) return ERR.DIV0;
    const r = Math.pow(a, b);
    if (!isFinite(r)) return ERR.NUM;
    return fz(r);
  },
  neg(a) { a = toNum(a); if (isErr(a)) return a; return -a; },
  pos(a) { return a; },
  pct(a) { a = toNum(a); if (isErr(a)) return a; return a / 100; },
  cat(a, b) { if (isErr(a)) return a; if (isErr(b)) return b; return toText(a) + toText(b); },
  cmp(op, a, b) {
    if (isErr(a)) return a; if (isErr(b)) return b;
    const c = cmpVals(a, b);
    switch (op) {
      case '=': return c === 0; case '<>': return c !== 0;
      case '<': return c < 0; case '>': return c > 0;
      case '<=': return c <= 0; case '>=': return c >= 0;
    }
  },
  // Excel's final-operation cancellation: when the outermost operation of a
  // formula adds/subtracts two values that cancel to within ~15 digits, the
  // result is set to exactly 0.
  snapAdd(a, b) {
    const r = R.add(a, b);
    if (typeof r === 'number' && r !== 0) {
      const x = toNum(a), y = toNum(b);
      if (Math.abs(r) <= Math.max(Math.abs(x), Math.abs(y)) * 2.220446049250313e-16 * 4) return 0;
    }
    return r;
  },
  snapSub(a, b) {
    const r = R.sub(a, b);
    if (typeof r === 'number' && r !== 0) {
      const x = toNum(a), y = toNum(b);
      if (Math.abs(r) <= Math.max(Math.abs(x), Math.abs(y)) * 2.220446049250313e-16 * 4) return 0;
    }
    return r;
  },
};

// ---------------------------------------------------------------- functions
// Iterate the values of a function argument. Range/reference arguments yield
// the stored cell values (byRef=true); scalar arguments yield the evaluated value.
function* argValues(ctx, a) {
  if (a && a.__range) {
    const vals = ctx.vals[a.s];
    const nc = ctx.ncols[a.s];
    for (let r = a.r1; r <= a.r2; r++) for (let c = a.c1; c <= a.c2; c++) {
      yield [vals[r * nc + c], true];
    }
  } else yield [a, false];
}
const FN = {
  SUM(ctx, args) {
    let s = 0;
    for (const a of args) for (const [v, byRef] of argValues(ctx, a)) {
      if (isErr(v)) return v;
      if (typeof v === 'number') s += v;
      else if (!byRef) { const n = toNum(v); if (isErr(n)) return n; s += n; }
    }
    return s;
  },
  AVERAGE(ctx, args) {
    let s = 0, n = 0;
    for (const a of args) for (const [v, byRef] of argValues(ctx, a)) {
      if (isErr(v)) return v;
      if (typeof v === 'number') { s += v; n++; }
      else if (!byRef) { const x = toNum(v); if (isErr(x)) return x; s += x; n++; }
    }
    return n === 0 ? ERR.DIV0 : s / n;
  },
  MIN(ctx, args) {
    let m = Infinity, any = false;
    for (const a of args) for (const [v, byRef] of argValues(ctx, a)) {
      if (isErr(v)) return v;
      if (typeof v === 'number') { if (v < m) m = v; any = true; }
      else if (!byRef) { const x = toNum(v); if (isErr(x)) return x; if (x < m) m = x; any = true; }
    }
    return any ? m : 0;
  },
  AND(ctx, args) {
    let res = true, any = false;
    for (const a of args) for (const [v, byRef] of argValues(ctx, a)) {
      if (isErr(v)) return v;
      if (byRef) {
        if (typeof v === 'number' || typeof v === 'boolean') { any = true; if (!toBool(v)) res = false; }
      } else {
        if (v === undefined) continue;
        const b = toBool(v); if (isErr(b)) return b; any = true; if (!b) res = false;
      }
    }
    return any ? res : ERR.VALUE;
  },
  SUMIF(ctx, args) {
    const [rng, crit, sumRng] = args;
    if (!rng || !rng.__range) return ERR.VALUE;
    let critV = crit && crit.__range ? ctx.vals[crit.s][crit.r1 * ctx.ncols[crit.s] + crit.c1] : crit;
    if (isErr(critV)) return critV;
    const match = makeCriteria(critV);
    const sr = sumRng && sumRng.__range ? sumRng : rng;
    const vals = ctx.vals[rng.s], nc = ctx.ncols[rng.s];
    const svals = ctx.vals[sr.s], snc = ctx.ncols[sr.s];
    let s = 0;
    for (let r = rng.r1; r <= rng.r2; r++) for (let c = rng.c1; c <= rng.c2; c++) {
      if (match(vals[r * nc + c])) {
        const v = svals[(sr.r1 + r - rng.r1) * snc + (sr.c1 + c - rng.c1)];
        if (isErr(v)) return v;
        if (typeof v === 'number') s += v;
      }
    }
    return s;
  },
  IRR(ctx, args) {
    const vals = [];
    for (const [v, byRef] of argValues(ctx, args[0])) {
      if (isErr(v)) return v;
      if (typeof v === 'number') vals.push(v);
      else if (!byRef) { const n = toNum(v); if (isErr(n)) return n; vals.push(n); }
    }
    let guess = 0.1;
    if (args.length > 1 && args[1] && args[1].k !== 'missing') { const g = toNum(args[1]); if (isErr(g)) return g; guess = g; }
    return irr(vals, guess);
  },
};

// Excel IRR: Newton–Raphson from the guess, at most 20 iterations,
// converged when the rate changes by less than 0.00001%.
export function irr(vals, guess) {
  let pos = false, neg = false;
  for (const v of vals) { if (v > 0) pos = true; if (v < 0) neg = true; }
  if (!pos || !neg) return ERR.NUM;
  let rate = guess;
  for (let it = 0; it < 20; it++) {
    let f = 0, df = 0;
    const b = 1 + rate;
    if (b <= 0) return ERR.NUM;
    for (let i = 0; i < vals.length; i++) {
      const d = Math.pow(b, i);
      f += vals[i] / d;
      df -= i * vals[i] / (d * b);
    }
    if (df === 0) return ERR.NUM;
    const next = rate - f / df;
    if (!isFinite(next)) return ERR.NUM;
    if (Math.abs(next - rate) < 1e-7) return next;
    rate = next;
  }
  return ERR.NUM;
}

function wildcardRe(pat) {
  let re = '';
  for (let i = 0; i < pat.length; i++) {
    const ch = pat[i];
    if (ch === '~' && i + 1 < pat.length) { re += pat[++i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); continue; }
    if (ch === '*') re += '[\\s\\S]*';
    else if (ch === '?') re += '[\\s\\S]';
    else re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp('^' + re + '$', 'i');
}
export function makeCriteria(crit) {
  if (crit === undefined || crit === null) {
    // An empty criteria cell matches cells equal to 0 (Excel treats it as the number 0).
    return v => typeof v === 'number' && v === 0;
  }
  if (typeof crit === 'number') {
    return v => (typeof v === 'number' && approxEq(v, crit)) ||
      (typeof v === 'string' && textToNumber(v) !== null && approxEq(textToNumber(v), crit));
  }
  if (typeof crit === 'boolean') return v => v === crit;
  let s = String(crit);
  let op = '=';
  const m = /^(<=|>=|<>|=|<|>)/.exec(s);
  if (m) { op = m[1]; s = s.slice(op.length); }
  const n = textToNumber(s);
  if (n !== null && s.trim() !== '') {
    return v => {
      let x = v;
      if (typeof x === 'string') { const t = textToNumber(x); if (t === null) return op === '<>'; x = t; }
      if (typeof x !== 'number') return op === '<>';
      const c = approxEq(x, n) ? 0 : x < n ? -1 : 1;
      return op === '=' ? c === 0 : op === '<>' ? c !== 0 : op === '<' ? c < 0 : op === '>' ? c > 0 : op === '<=' ? c <= 0 : c >= 0;
    };
  }
  if (s === '') {
    if (op === '=') return v => v === undefined || v === null || v === '';
    if (op === '<>') return v => !(v === undefined || v === null || v === '');
    return () => false;
  }
  if (op === '=' || op === '<>') {
    const re = /[*?~]/.test(s) ? wildcardRe(s) : null;
    const low = s.toLowerCase();
    const eq = v => typeof v === 'string' && (re ? re.test(v) : v.toLowerCase() === low);
    return op === '=' ? eq : v => !eq(v);
  }
  const low = s.toLowerCase();
  return v => {
    if (typeof v !== 'string') return false;
    const x = v.toLowerCase();
    const c = x === low ? 0 : x < low ? -1 : 1;
    return op === '<' ? c < 0 : op === '>' ? c > 0 : op === '<=' ? c <= 0 : c >= 0;
  };
}

// ---------------------------------------------------------------- compiler
// Generates `function(ctx, r, c)` returning the cell value. Rows/cols are 1-based.
function compile(ast, sheetIndex) {
  const refs = []; // collected refs for dependency analysis
  function refCode(ref) {
    const s = ref.sheet === null ? 'S' : String(sheetIndex(ref.sheet));
    const rc = (p, base) => p.rel ? `(${base}+${p.n})` : String(p.n);
    return { s, a: { r: rc(ref.a.r, 'r'), c: rc(ref.a.c, 'c') }, b: ref.b ? { r: rc(ref.b.r, 'r'), c: rc(ref.b.c, 'c') } : null };
  }
  function gen(n, top) {
    switch (n.k) {
      case 'num': return String(n.v);
      case 'str': return JSON.stringify(n.v);
      case 'bool': return String(n.v);
      case 'err': return `E(${JSON.stringify(n.v)})`;
      case 'missing': return 'undefined';
      case 'ref': {
        refs.push(n.ref);
        const rc = refCode(n.ref);
        if (rc.b) return top ? `G(${rc.s},${rc.a.r},${rc.a.c},${rc.b.r},${rc.b.c})` : `D(G(${rc.s},${rc.a.r},${rc.a.c},${rc.b.r},${rc.b.c}),r,c)`;
        return `V(${rc.s},${rc.a.r},${rc.a.c})`;
      }
      case 'neg': return `R.neg(${gen(n.e)})`;
      case 'pos': return `R.pos(${gen(n.e)})`;
      case 'pct': return `R.pct(${gen(n.e)})`;
      case 'bin': {
        const l = gen(n.l), r = gen(n.r);
        switch (n.op) {
          case '+': return top ? `R.snapAdd(${l},${r})` : `R.add(${l},${r})`;
          case '-': return top ? `R.snapSub(${l},${r})` : `R.sub(${l},${r})`;
          case '*': return `R.mul(${l},${r})`;
          case '/': return `R.div(${l},${r})`;
          case '^': return `R.pow(${l},${r})`;
          case '&': return `R.cat(${l},${r})`;
          default: return `R.cmp(${JSON.stringify(n.op)},${l},${r})`;
        }
      }
      case 'fn': {
        if (n.name === 'IF') {
          const [c, a, b] = n.args;
          const then = a && a.k !== 'missing' ? gen(a) : '0';
          const els = b === undefined ? 'false' : (b.k === 'missing' ? '0' : gen(b));
          return `((t=B(${gen(c)}))instanceof X?t:(t?(${then}):(${els})))`;
        }
        if (!FN[n.name]) throw new Error('unsupported function ' + n.name);
        // range/reference args are passed as range descriptors
        const args = n.args.map(a => {
          if (a.k === 'ref') {
            refs.push(a.ref);
            const rc = refCode(a.ref);
            const b = rc.b || rc.a;
            return `G(${rc.s},${rc.a.r},${rc.a.c},${b.r},${b.c})`;
          }
          if (a.k === 'missing') return '{k:"missing"}';
          return gen(a);
        });
        return `F.${n.name}(ctx,[${args.join(',')}])`;
      }
    }
    throw new Error('bad node ' + n.k);
  }
  const body = gen(ast, true);
  // A formula whose result is a bare reference to an empty cell evaluates to 0.
  const code = `let t;const r0=(${body});return r0===undefined||r0===null?0:(r0&&r0.__range?D(r0,r,c):r0);`;
  return { refs, code };
}

// ---------------------------------------------------------------- workbook
export class Workbook {
  constructor(model) {
    this.model = model;
    this.sheetNames = model.sheets.map(s => s.name);
    const idx = new Map(this.sheetNames.map((n, i) => [n, i]));
    this.sheetIndex = (n) => { if (!idx.has(n)) throw new Error('unknown sheet ' + n); return idx.get(n); };
    const n = model.sheets.length;
    this.nrows = new Array(n); this.ncols = new Array(n);
    this.vals = new Array(n);           // current values, flat [r*nc+c]
    this.base = new Array(n);           // template constant values
    this.formulaAt = new Array(n);      // Map pos -> template id
    this.styleAt = new Array(n);
    this.userAt = Array.from({ length: n }, () => new Map()); // user formulas: pos -> {text, refs, run}
    this._dirty = false;
    this.colStyle = new Array(n); this.rowStyle = new Array(n);
    model.sheets.forEach((s, si) => {
      // pad generously so references just outside the used range stay in-bounds
      let mr = s.dim[0], mc = s.dim[1];
      const nr = mr + 2, nc = Math.max(mc, 1) + 2;
      this.nrows[si] = nr; this.ncols[si] = nc;
      const vals = new Array(nr * nc);
      const fmap = new Map();
      const smap = new Map();
      for (const cell of s.cells) {
        const [r, c, sid, v] = cell;
        const pos = r * nc + c;
        smap.set(pos, sid || 0);
        if (v !== undefined && v !== null && typeof v === 'object') {
          if ('t' in v) fmap.set(pos, v.t);
          else if ('b' in v) vals[pos] = v.b;
        } else if (v !== undefined) vals[pos] = v;
      }
      this.vals[si] = vals;
      this.base[si] = vals.slice();
      this.formulaAt[si] = fmap;
      this.styleAt[si] = smap;
      // default styles of cells without a record: row format first, then column format
      const cs = new Int32Array(nc + 1);
      for (const col of s.cols || []) if (col.s) for (let c = col.min; c <= Math.min(col.max, nc); c++) cs[c] = col.s;
      this.colStyle[si] = cs;
      this.rowStyle[si] = new Map(Object.entries(s.rowStyle || {}).map(([r, v]) => [+r, v]));
    });
    this._compile();
    this._order();
  }

  // style id of a cell (explicit cell format, else row format, else column format)
  styleId(si, r, c) {
    const v = this.styleAt[si].get(r * this.ncols[si] + c);
    if (v !== undefined) return v;
    const rs = this.rowStyle[si].get(r);
    if (rs !== undefined) return rs;
    return (c < this.colStyle[si].length && this.colStyle[si][c]) || 0;
  }

  _compile() {
    const R_ = R, F_ = FN;
    const self = this;
    this.fns = this.model.templates.map((src) => {
      const ast = parse(src);
      const { refs, code } = compile(ast, this.sheetIndex);
      // eslint-disable-next-line no-new-func
      const f = new Function('R', 'F', 'E', 'B', 'X', 'D', 'ctx', 'S', 'r', 'c', 'V', 'G', code);
      return { src, refs, f };
    });
    const E = (code) => errFromCode(code);
    const B = toBool;
    // A multi-cell range used as a scalar is resolved by Excel's implicit
    // intersection with the formula cell's own row/column; otherwise #VALUE!.
    const D = (rg, r, c) => {
      let rr, cc;
      if (rg.r1 === rg.r2 && rg.c1 === rg.c2) { rr = rg.r1; cc = rg.c1; }
      else if (rg.r1 === rg.r2 && c >= rg.c1 && c <= rg.c2) { rr = rg.r1; cc = c; }
      else if (rg.c1 === rg.c2 && r >= rg.r1 && r <= rg.r2) { rr = r; cc = rg.c1; }
      else return ERR.VALUE;
      const v = self.vals[rg.s][rr * self.ncols[rg.s] + cc];
      return v === undefined || v === null ? 0 : v;
    };
    this._rt = { R: R_, F: F_, E, B, X: XErr, D };
  }

  _resolveRefs(si, r, c, refs, cb) {
    for (const ref of refs) {
      const s = ref.sheet === null ? si : this.sheetIndex(ref.sheet);
      const r1 = ref.a.r.rel ? r + ref.a.r.n : ref.a.r.n;
      const c1 = ref.a.c.rel ? c + ref.a.c.n : ref.a.c.n;
      if (ref.b) {
        const r2 = ref.b.r.rel ? r + ref.b.r.n : ref.b.r.n;
        const c2 = ref.b.c.rel ? c + ref.b.c.n : ref.b.c.n;
        cb(s, Math.min(r1, r2), Math.min(c1, c2), Math.max(r1, r2), Math.max(c1, c2));
      } else cb(s, r1, c1, r1, c1);
    }
  }

  // Topological order over all formula cells (Kahn's algorithm).
  _order() {
    const ids = []; // global node id -> [si,pos]
    const idOf = this.sheetNames.map(() => new Map());
    this.formulaAt.forEach((fmap, si) => { for (const pos of fmap.keys()) { idOf[si].set(pos, ids.length); ids.push([si, pos]); } });
    this.userAt.forEach((umap, si) => { for (const pos of umap.keys()) { idOf[si].set(pos, ids.length); ids.push([si, pos]); } });
    const N = ids.length;
    const indeg = new Int32Array(N);
    const out = Array.from({ length: N }, () => []);
    this.precedents = new Array(N);
    for (let id = 0; id < N; id++) {
      const [si, pos] = ids[id];
      const nc = this.ncols[si];
      const r = Math.floor(pos / nc), c = pos % nc;
      const u = this.userAt[si].get(pos);
      const seen = new Set();
      const dep = (s, r1, c1, r2, c2) => {
        const fm = this.formulaAt[s], um = this.userAt[s], snc = this.ncols[s];
        if (u) { // clamp user ranges to cells that can hold formulas
          r2 = Math.min(r2, this.nrows[s] - 1); c2 = Math.min(c2, snc - 1);
        }
        for (let rr = r1; rr <= r2; rr++) for (let cc = c1; cc <= c2; cc++) {
          const p = rr * snc + cc;
          if (fm.has(p) || um.has(p)) { const d = idOf[s].get(p); if (!seen.has(d)) { seen.add(d); out[d].push(id); indeg[id]++; } }
        }
      };
      if (u) for (const g of u.refs) dep(g.s, g.r1, g.c1, g.r2, g.c2);
      else this._resolveRefs(si, r, c, this.fns[this.formulaAt[si].get(pos)].refs, dep);
    }
    const order = [];
    const q = [];
    for (let i = 0; i < N; i++) if (indeg[i] === 0) q.push(i);
    for (let h = 0; h < q.length; h++) { const i = q[h]; order.push(i); for (const j of out[i]) if (--indeg[j] === 0) q.push(j); }
    this.cyclic = [];
    if (order.length !== N) for (let i = 0; i < N; i++) if (indeg[i] > 0) this.cyclic.push(ids[i]);
    // pre-resolve per-cell evaluation info
    this.plan = order.map(id => {
      const [si, pos] = ids[id];
      const nc = this.ncols[si];
      const u = this.userAt[si].get(pos);
      if (u) return [si, pos, Math.floor(pos / nc), pos % nc, (R_, F_, E_, B_, X_, D_, ctx, S_, r, c) => u.run(ctx, S_, r, c)];
      return [si, pos, Math.floor(pos / nc), pos % nc, this.fns[this.formulaAt[si].get(pos)].f];
    });
    this.cycleSet = new Set(this.cyclic.map(([s, p]) => s + ':' + p));
  }

  // inputs: array per sheet of Map(pos -> value|undefined) overriding template constants
  setInputs(inputs) {
    for (let si = 0; si < this.vals.length; si++) {
      const v = this.base[si].slice();
      const ov = inputs && inputs[si];
      if (ov) for (const [pos, val] of ov) v[pos] = val;
      this.vals[si] = v;
    }
  }

  recalc() {
    if (this._dirty) { this._order(); this._dirty = false; }
    const { R: R_, F: F_, E, B, X, D } = this._rt;
    const vals = this.vals, ncols = this.ncols;
    const V = (s, r, c) => vals[s][r * ncols[s] + c];
    const G = (s, r1, c1, r2, c2) => ({ __range: true, s, r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) });
    const ctx = this;
    for (const [si, pos, r, c, f] of this.plan) {
      let v;
      try { v = f(R_, F_, E, B, X, D, ctx, si, r, c, V, G); }
      catch (e) { v = ERR.VALUE; }
      if (typeof v === 'number' && !isFinite(v)) v = ERR.NUM;
      vals[si][pos] = v;
    }
    // Circular references (none expected) evaluate to 0 as in Excel with iteration off.
    for (const [si, pos] of this.cyclic) vals[si][pos] = 0;
  }

  // Compile an extra template (conditional formatting / validation) that is
  // evaluated relative to any cell: returns (si, r, c) => value.
  compileExtra(src) {
    const { code } = compile(parse(src), this.sheetIndex);
    // eslint-disable-next-line no-new-func
    const f = new Function('R', 'F', 'E', 'B', 'X', 'D', 'ctx', 'S', 'r', 'c', 'V', 'G', code);
    const { R: R_, F: F_, E, B, X, D } = this._rt;
    const V = (s, r, c) => this.vals[s][r * this.ncols[s] + c];
    const G = (s, r1, c1, r2, c2) => ({ __range: true, s, r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) });
    return (si, r, c) => { try { return f(R_, F_, E, B, X, D, this, si, r, c, V, G); } catch (e) { return ERR.VALUE; } };
  }

  // Set a single input value (undefined = blank). Formula cells cannot be set.
  setInput(si, r, c, v) {
    const pos = r * this.ncols[si] + c;
    if (this.formulaAt[si].has(pos)) throw new Error('formula cell');
    this.vals[si][pos] = v;
  }

  // ---- user-defined formulas (input cells only; built-in formulas are never touched)
  setUserFormula(si, r, c, compiled) {
    const pos = r * this.ncols[si] + c;
    if (this.formulaAt[si].has(pos)) throw new Error('formula cell');
    this.userAt[si].set(pos, compiled);
    this._dirty = true;
  }
  clearUserFormula(si, r, c) {
    if (this.userAt[si].delete(r * this.ncols[si] + c)) this._dirty = true;
  }
  clearAllUserFormulas() {
    let any = false;
    for (const m of this.userAt) if (m.size) { m.clear(); any = true; }
    if (any) this._dirty = true;
  }
  userFormulaText(si, r, c) {
    const u = this.userAt[si].get(r * this.ncols[si] + c);
    return u ? u.text : null;
  }
  hasUserFormulas() { return this.userAt.some(m => m.size > 0); }

  pos(si, r, c) { return r * this.ncols[si] + c; }
  get(si, r, c) { return this.vals[si][r * this.ncols[si] + c]; }
  isFormula(si, r, c) { return this.formulaAt[si].has(r * this.ncols[si] + c); }
  formulaText(si, r, c) {
    const t = this.formulaAt[si].get(r * this.ncols[si] + c);
    return t === undefined ? null : this.model.templates[t];
  }
}

export const _internals = { parse, tokenize, R, FN, cmpVals, toNum, toBool, toText };
export { cmpVals, toBool, toText };

// Conditional formatting and data validation, evaluated like Excel.
import { isErr, cmpVals, toBool, toText, textToNumber } from './engine.js';
import { parseRange } from './layout.js';

export class SheetRules {
  constructor(wb, si, sheet) {
    this.wb = wb; this.si = si;
    // ---- conditional formatting (sorted by priority; lower number wins)
    this.cf = sheet.cf.map((r) => ({
      ...r,
      rects: r.ranges.map(parseRange),
      fns: (r.f || []).map((src) => { try { return wb.compileExtra(src); } catch (e) { return null; } }),
    })).sort((a, b) => a.pri - b.pri);
    // index rules by row for fast lookup
    this.cfByRow = new Map();
    this.cf.forEach((rule, idx) => {
      for (const rc of rule.rects) for (let r = rc.r1; r <= rc.r2; r++) {
        if (!this.cfByRow.has(r)) this.cfByRow.set(r, []);
        const list = this.cfByRow.get(r);
        if (!list.includes(idx)) list.push(idx);
      }
    });
    this.dupCache = new Map();
    // ---- data validation
    this.dv = sheet.dv.map((d) => ({ ...d, rects: d.sqref.map(parseRange) }));
    this.version = -1;
  }

  invalidate() { this.dupCache.clear(); }

  _dupCounts(idx) {
    if (this.dupCache.has(idx)) return this.dupCache.get(idx);
    const rule = this.cf[idx];
    const counts = new Map();
    for (const rc of rule.rects) for (let r = rc.r1; r <= rc.r2; r++) for (let c = rc.c1; c <= rc.c2; c++) {
      const v = this.wb.get(this.si, r, c);
      const k = dupKey(v);
      if (k === null) continue;
      counts.set(k, (counts.get(k) || 0) + 1);
    }
    this.dupCache.set(idx, counts);
    return counts;
  }

  // Returns {fc, bg, b} overrides for a cell, or null.
  format(r, c) {
    const list = this.cfByRow.get(r);
    if (!list) return null;
    let out = null;
    for (const idx of list) {
      const rule = this.cf[idx];
      if (!rule.rects.some(rc => c >= rc.c1 && c <= rc.c2 && r >= rc.r1 && r <= rc.r2)) continue;
      if (this._match(rule, idx, r, c)) {
        out = out || {};
        for (const k of ['fc', 'bg', 'b']) if (rule.style[k] !== undefined && out[k] === undefined) out[k] = rule.style[k];
        if (rule.stop) break;
      }
    }
    return out;
  }

  _match(rule, idx, r, c) {
    const v = this.wb.get(this.si, r, c);
    switch (rule.type) {
      case 'containsErrors': return isErr(v);
      case 'notContainsErrors': return !isErr(v);
      case 'containsBlanks': return v === undefined || v === null || (typeof v === 'string' && v.trim() === '');
      case 'notContainsBlanks': return !(v === undefined || v === null || (typeof v === 'string' && v.trim() === ''));
      case 'containsText': case 'notContainsText': case 'beginsWith': case 'endsWith': {
        if (isErr(v)) return false;
        const t = toText(v).toLowerCase(), q = String(rule.text || '').toLowerCase();
        const hit = rule.type === 'beginsWith' ? t.startsWith(q) : rule.type === 'endsWith' ? t.endsWith(q) : t.includes(q);
        return rule.type === 'notContainsText' ? !hit : hit;
      }
      case 'duplicateValues': case 'uniqueValues': {
        const k = dupKey(v);
        if (k === null) return false;
        const n = this._dupCounts(idx).get(k) || 0;
        return rule.type === 'duplicateValues' ? n > 1 : n === 1;
      }
      case 'expression': {
        const f = rule.fns[0];
        if (!f) return false;
        const x = f(this.si, r, c);
        if (isErr(x)) return false;
        const b = toBool(x);
        return b === true;
      }
      case 'cellIs': {
        if (isErr(v)) return false;
        const a = rule.fns[0] ? rule.fns[0](this.si, r, c) : undefined;
        if (isErr(a)) return false;
        const ca = cmpVals(v, a);
        switch (rule.op) {
          case 'equal': return ca === 0;
          case 'notEqual': return ca !== 0;
          case 'greaterThan': return ca > 0;
          case 'lessThan': return ca < 0;
          case 'greaterThanOrEqual': return ca >= 0;
          case 'lessThanOrEqual': return ca <= 0;
          case 'between': case 'notBetween': {
            const b = rule.fns[1] ? rule.fns[1](this.si, r, c) : undefined;
            if (isErr(b)) return false;
            const lo = cmpVals(a, b) <= 0 ? a : b, hi = lo === a ? b : a;
            const inside = cmpVals(v, lo) >= 0 && cmpVals(v, hi) <= 0;
            return rule.op === 'between' ? inside : !inside;
          }
        }
        return false;
      }
    }
    return false;
  }

  // ---------------------------------------------------------- validation
  validationAt(r, c) {
    for (const d of this.dv) if (d.type && d.rects.some(rc => r >= rc.r1 && r <= rc.r2 && c >= rc.c1 && c <= rc.c2)) return d;
    return null;
  }
  listOptions(d) {
    if (d.type !== 'list' || !d.f1) return [];
    const f = d.f1.trim();
    if (f.startsWith('"')) return f.slice(1, -1).split(',');
    const rg = parseRange(f.replace(/^.*!/, ''));
    const out = [];
    for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) {
      const v = this.wb.get(this.si, r, c);
      if (v === undefined || v === null || v === '' || isErr(v)) continue;
      // a blank source cell evaluates to 0 through a formula; Excel lists it as 0
      out.push(v);
    }
    return out;
  }
  // Returns null when valid, else an error message.
  check(d, v) {
    if (!d || !d.type) return null;
    if (v === undefined || v === null || v === '') return d.blank ? null : 'blank';
    const num = (x) => { const n = typeof x === 'number' ? x : textToNumber(String(x)); return n; };
    if (d.type === 'list') {
      const opts = this.listOptions(d);
      return opts.some(o => cmpVals(o, v) === 0) ? null : 'list';
    }
    if (d.type === 'whole' || d.type === 'decimal') {
      const n = typeof v === 'number' ? v : null;
      if (n === null) return 'type';
      if (d.type === 'whole' && !Number.isInteger(n)) return 'type';
      const a = num(d.f1), b = d.f2 !== null && d.f2 !== undefined ? num(d.f2) : null;
      const op = d.op || 'between';
      const ok = op === 'between' ? n >= a && n <= b : op === 'notBetween' ? (n < a || n > b) : op === 'equal' ? n === a :
        op === 'notEqual' ? n !== a : op === 'greaterThan' ? n > a : op === 'lessThan' ? n < a :
          op === 'greaterThanOrEqual' ? n >= a : op === 'lessThanOrEqual' ? n <= a : true;
      return ok ? null : 'range';
    }
    return null;
  }
}

function dupKey(v) {
  if (v === undefined || v === null || v === '') return null;
  if (isErr(v)) return 'e:' + v.code;
  if (typeof v === 'number') return 'n:' + v;
  if (typeof v === 'boolean') return 'b:' + v;
  return 's:' + v.toLowerCase();
}

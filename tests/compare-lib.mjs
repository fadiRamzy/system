// Shared comparison helpers for formula verification.
import { isErr } from '../app/js/engine.js';

const ERRS = new Set(['#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#NULL!']);

// Normalize an engine value to the reference representation.
export function norm(v) {
  if (isErr(v)) return { t: 'e', v: v.code };
  if (v === undefined || v === null) return { t: 's', v: '' };
  if (typeof v === 'number') return { t: 'n', v };
  if (typeof v === 'boolean') return { t: 'b', v };
  return { t: 's', v };
}
// Reference values from openpyxl/LibreOffice: errors arrive as their code strings,
// empty-string results arrive as null.
// LibreOffice codes without an Excel spelling: Err:523 is "calculation does not
// converge" (Excel reports #NUM!), Err:502 "invalid argument" (Excel #NUM!).
const LO_ERR = { 523: '#NUM!', 502: '#NUM!', 503: '#NUM!', 532: '#DIV/0!', 519: '#VALUE!', 524: '#REF!', 525: '#NAME?', 32767: '#N/A' };
export function normRef(v) {
  if (v === null || v === undefined) return { t: 's', v: '' };
  if (typeof v === 'object' && 'bool' in v) return { t: 'b', v: v.bool };
  if (typeof v === 'object' && 'err' in v) return { t: 'e', v: v.text && v.text[0] === '#' ? v.text : (LO_ERR[v.err] || 'Err:' + v.err) };
  if (typeof v === 'string' && ERRS.has(v)) return { t: 'e', v };
  if (typeof v === 'number') return { t: 'n', v };
  if (typeof v === 'boolean') return { t: 'b', v };
  return { t: 's', v: String(v) };
}
// Numbers must agree to 1e-9 relative (or 1e-9 absolute near zero); everything else exactly.
// `mag` is the largest operand magnitude feeding the formula: differences below
// 1e-12 of it are double-precision rounding noise, not a calculation difference.
export function same(a, b, tol = 1e-9, mag = 0) {
  if (a.t !== b.t) return false;
  if (a.t === 'n') {
    if (a.v === b.v) return true;
    const d = Math.abs(a.v - b.v);
    return d <= tol * Math.max(1, Math.abs(a.v), Math.abs(b.v)) || d <= 1e-12 * mag;
  }
  return a.v === b.v;
}
export function relDiff(a, b) {
  if (a.t !== 'n' || b.t !== 'n') return 0;
  return Math.abs(a.v - b.v) / Math.max(1, Math.abs(a.v), Math.abs(b.v));
}

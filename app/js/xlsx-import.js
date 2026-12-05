// Read cell values from a filled copy of the workbook, entirely in the browser.
// Minimal ZIP (central directory + raw deflate) and SpreadsheetML reader.
import { errFromCode } from './engine.js';

async function inflate(bytes) {
  const ds = new DecompressionStream('deflate-raw');
  const out = new Response(new Blob([bytes]).stream().pipeThrough(ds));
  return new Uint8Array(await out.arrayBuffer());
}
function readZip(buf) {
  const dv = new DataView(buf);
  let eocd = -1;
  for (let i = buf.byteLength - 22; i >= Math.max(0, buf.byteLength - 66000); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('not a zip');
  const n = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  const entries = new Map();
  const dec = new TextDecoder();
  for (let i = 0; i < n; i++) {
    if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('bad zip');
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
    const nlen = dv.getUint16(p + 28, true), elen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
    const off = dv.getUint32(p + 42, true);
    const name = dec.decode(new Uint8Array(buf, p + 46, nlen));
    entries.set(name, { method, csize, off });
    p += 46 + nlen + elen + clen;
  }
  return {
    has: (name) => entries.has(name),
    async text(name) {
      const e = entries.get(name);
      if (!e) return null;
      const lnlen = dv.getUint16(e.off + 26, true), lelen = dv.getUint16(e.off + 28, true);
      const data = new Uint8Array(buf, e.off + 30 + lnlen + lelen, e.csize);
      const raw = e.method === 0 ? data : await inflate(data);
      return dec.decode(raw);
    },
  };
}
const xml = (t) => new DOMParser().parseFromString(t, 'application/xml');
const kids = (el, tag) => [...el.getElementsByTagName(tag)];

// Returns { sheetName: { A1: value } } for non-formula cells.
export async function readWorkbookValues(file) {
  const zip = readZip(await file.arrayBuffer());
  const wbx = xml(await zip.text('xl/workbook.xml'));
  const rels = xml(await zip.text('xl/_rels/workbook.xml.rels'));
  const relMap = new Map(kids(rels, 'Relationship').map(r => [r.getAttribute('Id'), r.getAttribute('Target')]));
  const sst = [];
  if (zip.has('xl/sharedStrings.xml')) {
    for (const si of kids(xml(await zip.text('xl/sharedStrings.xml')), 'si')) sst.push(kids(si, 't').filter(t => t.parentNode.nodeName !== 'rPh').map(t => t.textContent).join(''));
  }
  const out = {};
  for (const s of kids(wbx, 'sheet')) {
    const name = s.getAttribute('name');
    const rid = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    let target = relMap.get(rid);
    if (!target) continue;
    target = target.startsWith('/') ? target.slice(1) : 'xl/' + target;
    const sx = xml(await zip.text(target));
    const cells = {};
    for (const c of kids(sx, 'c')) {
      if (c.getElementsByTagName('f').length) continue;
      const t = c.getAttribute('t'), ref = c.getAttribute('r');
      const vEl = c.getElementsByTagName('v')[0];
      let v = null;
      if (t === 's') v = vEl ? sst[parseInt(vEl.textContent, 10)] : null;
      else if (t === 'inlineStr') v = kids(c, 't').map(x => x.textContent).join('');
      else if (t === 'str') v = vEl ? vEl.textContent : '';
      else if (t === 'b') v = vEl ? vEl.textContent === '1' : null;
      else if (t === 'e') v = vEl ? errFromCode(vEl.textContent) : null;
      else if (vEl) v = parseFloat(vEl.textContent);
      if (v !== null) cells[ref] = v;
    }
    out[name] = cells;
  }
  return out;
}

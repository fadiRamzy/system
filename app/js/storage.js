// Local persistence in IndexedDB (versioned schema, transactional writes).
// Nothing leaves the browser.
const DB_NAME = 'jadwa';
const DB_VERSION = 1;
export const SCHEMA = 1;
export const BACKUP_FORMAT = 'jadwa-backup';

let dbp = null;
export function openDB() {
  if (dbp) return dbp;
  dbp = new Promise((resolve, reject) => {
    if (!('indexedDB' in window)) { reject(new Error('IndexedDB unavailable')); return; }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = (e) => {
      const db = req.result;
      // v1: studies + meta. Future versions add migrations here keyed on e.oldVersion.
      if (e.oldVersion < 1) {
        db.createObjectStore('studies', { keyPath: 'id' });
        db.createObjectStore('meta');
      }
    };
    req.onsuccess = () => {
      const db = req.result;
      db.onversionchange = () => { db.close(); location.reload(); };
      resolve(db);
    };
    req.onerror = () => reject(req.error);
    req.onblocked = () => reject(new Error('IndexedDB blocked by another tab'));
  });
  return dbp;
}

function tx(store, mode, fn) {
  return openDB().then(db => new Promise((resolve, reject) => {
    const t = db.transaction(store, mode);
    let result;
    t.oncomplete = () => resolve(result);
    t.onerror = () => reject(t.error);
    t.onabort = () => reject(t.error || new Error('transaction aborted'));
    const r = fn(t.objectStore(store));
    if (r) r.onsuccess = () => { result = r.result; };
  }));
}

export const listStudies = () => tx('studies', 'readonly', s => s.getAll());
export const getStudy = (id) => tx('studies', 'readonly', s => s.get(id));
export const putStudy = (study) => tx('studies', 'readwrite', s => s.put(study));
export const deleteStudy = (id) => tx('studies', 'readwrite', s => s.delete(id));
export const getMeta = (k) => tx('meta', 'readonly', s => s.get(k));
export const setMeta = (k, v) => tx('meta', 'readwrite', s => s.put(v, k));

export async function requestPersistence() {
  try {
    if (navigator.storage && navigator.storage.persist) {
      if (await navigator.storage.persisted()) return true;
      return await navigator.storage.persist();
    }
  } catch (e) { /* ignore */ }
  return false;
}

export function newStudy(name) {
  const now = new Date().toISOString();
  return { id: 's' + Date.now().toString(36) + Math.random().toString(36).slice(2, 8), name, created: now, updated: now, schema: SCHEMA, inputs: {}, filters: {} };
}

// ------------------------------------------------------------- backup
async function sha256(text) {
  const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text));
  return [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, '0')).join('');
}
export async function exportBackup(studies) {
  const payload = JSON.stringify(studies);
  return JSON.stringify({ format: BACKUP_FORMAT, schema: SCHEMA, exportedAt: new Date().toISOString(), checksum: await sha256(payload), studies });
}
export async function parseBackup(text) {
  let d;
  try { d = JSON.parse(text); } catch (e) { throw new Error('invalid'); }
  if (!d || d.format !== BACKUP_FORMAT || !Array.isArray(d.studies)) throw new Error('invalid');
  if (d.schema > SCHEMA) throw new Error('newer');
  if (d.checksum && d.checksum !== await sha256(JSON.stringify(d.studies))) throw new Error('checksum');
  for (const s of d.studies) {
    if (!s || typeof s.id !== 'string' || typeof s.name !== 'string' || typeof s.inputs !== 'object') throw new Error('invalid');
    for (const cells of Object.values(s.inputs)) for (const v of Object.values(cells)) {
      if (!(v === null || typeof v === 'number' || typeof v === 'string' || typeof v === 'boolean')) throw new Error('invalid');
    }
    s.filters = s.filters || {};
    s.schema = SCHEMA;
  }
  return d.studies;
}

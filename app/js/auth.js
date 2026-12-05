// Front-end password gate. This is an access deterrent only: the site is a
// static GitHub Pages site and everything it serves can be downloaded by
// anyone who knows the URL. Only a salted PBKDF2 hash is kept in the code.
const SALT = 'c45f6b6a1604cecb1ba4653a5daffece';
const HASH = 'afa18dd189598658be38600e1b4d69ea0a4a6326a2132fe153705f979ff82355';
const ITER = 210000;
export const SESSION_SECONDS = 43200; // 12 hours
const KEY = 'jadwa.session.v1';

const hex = (buf) => [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, '0')).join('');
const unhex = (h) => new Uint8Array(h.match(/../g).map(x => parseInt(x, 16)));

export async function checkPassword(pw) {
  const key = await crypto.subtle.importKey('raw', new TextEncoder().encode(pw), 'PBKDF2', false, ['deriveBits']);
  const bits = await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt: unhex(SALT), iterations: ITER }, key, 256);
  return hex(bits) === HASH;
}

export function startSession(now = Date.now()) {
  const s = { start: now, exp: now + SESSION_SECONDS * 1000 };
  localStorage.setItem(KEY, JSON.stringify(s));
  return s;
}
export function currentSession(now = Date.now()) {
  try {
    const s = JSON.parse(localStorage.getItem(KEY) || 'null');
    if (s && typeof s.exp === 'number' && s.exp > now && s.start <= now && s.exp - s.start <= SESSION_SECONDS * 1000) return s;
  } catch (e) { /* ignore */ }
  return null;
}
// Ends the session only. Saved study data in IndexedDB is never touched here.
export function endSession() { localStorage.removeItem(KEY); }

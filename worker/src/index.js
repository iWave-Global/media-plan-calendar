/**
 * Media Plan Calendar – login & save service (Cloudflare Worker, free plan)
 *
 * - People sign in with email + password. Only emails the admin added (and marked Active) can save.
 * - The GitHub key (GH_TOKEN) lives only here, as a Worker secret – never in the browser or the repo.
 * - The user list is stored in the repo as an AES-GCM encrypted file (USERS_PATH), so emails are not public.
 * - Saves are merged post-by-post into data/posts.json and recorded in the change history with the person's name.
 *
 * Secrets: GH_TOKEN, APP_SECRET, ADMIN_PASSWORD      Vars: see wrangler.toml
 */

const enc = new TextEncoder();
const dec = new TextDecoder();
const PBKDF2_ITER = 15000;
const SESSION_DAYS = 14;
const ACTIVITY_MAX = 300;
const STATUSES = { published: 'Published', pending: 'Pending', planned: 'Planned' };
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

// ------------------------------------------------------------------ small utils
const b64u = {
  enc(buf) {
    const bytes = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
    let bin = '';
    for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(bin).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  },
  dec(s) {
    const t = s.replace(/-/g, '+').replace(/_/g, '/');
    const bin = atob(t + '==='.slice((t.length + 3) % 4));
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }
};
function toB64(str) {
  const bytes = enc.encode(str);
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}
function fromB64(b64) {
  const bin = atob(String(b64).replace(/\s/g, ''));
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return dec.decode(out);
}
function safeEqual(a, b) {
  a = String(a); b = String(b);
  let diff = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}
const normEmail = e => String(e || '').trim().toLowerCase();
const isEmail = e => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e) && e.length <= 120;
const str = (v, n) => String(v == null ? '' : v).slice(0, n);
const trunc = (v, n) => { v = String(v || ''); return v.length > n ? v.slice(0, n - 1) + '…' : v; };
const fmtDate = s => (s && /^\d{4}-\d{2}-\d{2}$/.test(s) ? `${s.slice(8)} ${MONTHS[+s.slice(5, 7) - 1]} ${s.slice(0, 4)}` : 'none');
function tempPassword() {
  const alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
  const r = crypto.getRandomValues(new Uint8Array(10));
  return Array.from(r, x => alphabet[x % alphabet.length]).join('');
}

class HttpError extends Error { constructor(status, msg) { super(msg); this.status = status; } }

// ------------------------------------------------------------------ keys (derived from APP_SECRET)
let keyCache = null;
async function keys(env) {
  if (!env.APP_SECRET || env.APP_SECRET.length < 16) throw new HttpError(500, 'Login service is not configured (APP_SECRET missing or shorter than 16 characters).');
  if (keyCache && keyCache.secret === env.APP_SECRET) return keyCache;
  const base = await crypto.subtle.importKey('raw', enc.encode(env.APP_SECRET), 'HKDF', false, ['deriveKey', 'deriveBits']);
  const hk = (salt, info) => ({ name: 'HKDF', hash: 'SHA-256', salt: enc.encode(salt), info: enc.encode(info) });
  const hmac = await crypto.subtle.deriveKey(hk('mpc-session', 'session'), base, { name: 'HMAC', hash: 'SHA-256', length: 256 }, false, ['sign', 'verify']);
  const aes = await crypto.subtle.deriveKey(hk('mpc-users', 'users'), base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
  const pepper = new Uint8Array(await crypto.subtle.deriveBits(hk('mpc-pepper', 'pepper'), base, 256));
  keyCache = { secret: env.APP_SECRET, hmac, aes, pepper };
  return keyCache;
}
async function hashPassword(env, password, saltB64) {
  const k = await keys(env);
  const salt = b64u.dec(saltB64);
  const s = new Uint8Array(salt.length + k.pepper.length); s.set(salt); s.set(k.pepper, salt.length);
  const key = await crypto.subtle.importKey('raw', enc.encode(password), 'PBKDF2', false, ['deriveBits']);
  return b64u.enc(await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt: s, iterations: PBKDF2_ITER }, key, 256));
}
async function setPassword(env, user, password) {
  user.salt = b64u.enc(crypto.getRandomValues(new Uint8Array(16)));
  user.hash = await hashPassword(env, password, user.salt);
  user.pv = (user.pv || 0) + 1; // invalidates old sessions
}

// ------------------------------------------------------------------ sessions
async function signSession(env, user) {
  const k = await keys(env);
  const body = b64u.enc(enc.encode(JSON.stringify({ e: user.email, pv: user.pv, exp: Date.now() + SESSION_DAYS * 864e5 })));
  const sig = b64u.enc(await crypto.subtle.sign('HMAC', k.hmac, enc.encode(body)));
  return `${body}.${sig}`;
}
async function readSession(env, req) {
  const h = req.headers.get('Authorization') || '';
  const token = h.startsWith('Bearer ') ? h.slice(7) : '';
  const [body, sig] = token.split('.');
  if (!body || !sig) return null;
  const k = await keys(env);
  let ok = false;
  try { ok = await crypto.subtle.verify('HMAC', k.hmac, b64u.dec(sig), enc.encode(body)); } catch (e) { ok = false; }
  if (!ok) return null;
  const p = JSON.parse(dec.decode(b64u.dec(body)));
  if (!p.exp || p.exp < Date.now()) return null;
  return p;
}
async function requireUser(env, req, role) {
  const p = await readSession(env, req);
  if (!p) throw new HttpError(401, 'Please sign in.');
  const { users } = await loadUsers(env);
  const u = users.find(x => x.email === p.e);
  if (!u || u.pv !== p.pv) throw new HttpError(401, 'Your session has ended. Please sign in again.');
  if (!u.active) throw new HttpError(403, 'Your access has been deactivated. Please contact the admin.');
  if (role === 'admin' && u.role !== 'admin') throw new HttpError(403, 'Only admins can do this.');
  return u;
}
const publicUser = u => ({ email: u.email, name: u.name, role: u.role, active: !!u.active, mustChange: !!u.mustChange, createdAt: u.createdAt || '', updatedAt: u.updatedAt || '' });
const selfUser = u => ({ email: u.email, name: u.name, role: u.role, mustChange: !!u.mustChange });

// ------------------------------------------------------------------ GitHub contents API
function ghUrl(env, path) {
  const base = (env.GH_API || 'https://api.github.com').replace(/\/+$/, '');
  return `${base}/repos/${encodeURIComponent(env.REPO_OWNER)}/${encodeURIComponent(env.REPO_NAME)}/contents/${path.split('/').map(encodeURIComponent).join('/')}`;
}
function ghHeaders(env, accept) {
  if (!env.GH_TOKEN) throw new HttpError(500, 'Login service is not configured (GH_TOKEN missing).');
  return { Authorization: `Bearer ${env.GH_TOKEN}`, Accept: accept || 'application/vnd.github+json', 'User-Agent': 'media-plan-calendar-api', 'X-GitHub-Api-Version': '2022-11-28' };
}
async function getFile(env, path) {
  const ref = encodeURIComponent(env.BRANCH || 'main');
  const res = await fetch(`${ghUrl(env, path)}?ref=${ref}`, { headers: ghHeaders(env) });
  if (res.status === 404) return { sha: null, text: null };
  if (!res.ok) throw new HttpError(502, `GitHub ${res.status} reading ${path}`);
  const info = await res.json();
  if (info.content && info.encoding === 'base64') return { sha: info.sha, text: fromB64(info.content) };
  const raw = await fetch(`${ghUrl(env, path)}?ref=${ref}`, { headers: ghHeaders(env, 'application/vnd.github.raw+json') });
  if (!raw.ok) throw new HttpError(502, `GitHub ${raw.status} reading ${path}`);
  return { sha: info.sha, text: await raw.text() };
}
async function putFile(env, path, text, sha, message) {
  return fetch(ghUrl(env, path), {
    method: 'PUT',
    headers: Object.assign({ 'Content-Type': 'application/json' }, ghHeaders(env)),
    body: JSON.stringify({ message, content: toB64(text), sha: sha || undefined, branch: env.BRANCH || 'main' })
  });
}

// ------------------------------------------------------------------ users (encrypted file in the repo)
let usersCache = null;
async function decryptUsers(env, blob) {
  const k = await keys(env);
  const pt = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: b64u.dec(blob.iv) }, k.aes, b64u.dec(blob.data));
  return JSON.parse(dec.decode(pt)).users || [];
}
async function encryptUsers(env, users) {
  const k = await keys(env);
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const ct = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, k.aes, enc.encode(JSON.stringify({ users })));
  return { v: 1, note: 'Encrypted user list for the Media Plan Calendar login service. Do not edit by hand.', iv: b64u.enc(iv), data: b64u.enc(ct) };
}
async function loadUsers(env, fresh) {
  if (!fresh && usersCache && Date.now() - usersCache.at < 15000) return usersCache;
  const f = await getFile(env, env.USERS_PATH || 'data/users.enc.json');
  let users = [];
  if (f.text) {
    try { users = await decryptUsers(env, JSON.parse(f.text)); } catch (e) { throw new HttpError(500, 'Could not read the user list (was APP_SECRET changed?).'); }
  }
  usersCache = { at: Date.now(), sha: f.sha, users };
  return usersCache;
}
/** Load the freshest list, apply `mutate(users)`, save; retries on write conflicts. */
async function updateUsers(env, mutate, message) {
  for (let attempt = 0; attempt < 4; attempt++) {
    const cur = await loadUsers(env, true);
    const users = JSON.parse(JSON.stringify(cur.users));
    const result = await mutate(users);
    const res = await putFile(env, env.USERS_PATH || 'data/users.enc.json', JSON.stringify(await encryptUsers(env, users), null, 1), cur.sha, message);
    if (res.status === 409 || res.status === 422) continue;
    if (!res.ok) throw new HttpError(502, `GitHub ${res.status} saving the user list`);
    const j = await res.json();
    usersCache = { at: Date.now(), sha: j.content && j.content.sha, users };
    return result;
  }
  throw new HttpError(409, 'Someone else changed the user list at the same time. Please try again.');
}
const adminEmails = env => String(env.ADMIN_EMAILS || '').split(',').map(normEmail).filter(Boolean);

// ------------------------------------------------------------------ login throttle (per isolate, best effort)
const fails = new Map();
function checkThrottle(key) {
  const f = fails.get(key);
  if (f && f.n >= 5 && Date.now() - f.t < 10 * 60e3) throw new HttpError(429, 'Too many wrong attempts. Please wait 10 minutes and try again.');
}
function noteFail(key) { const f = fails.get(key) || { n: 0, t: Date.now() }; if (Date.now() - f.t > 10 * 60e3) { f.n = 0; f.t = Date.now(); } f.n++; fails.set(key, f); }

// ------------------------------------------------------------------ posts data
let dataCache = null;
async function loadData(env, fresh) {
  if (!fresh && dataCache && Date.now() - dataCache.at < 8000) return dataCache;
  const f = await getFile(env, env.DATA_PATH || 'data/posts.json');
  const doc = f.text ? JSON.parse(f.text) : { version: 1, channels: [], posts: [], activity: [] };
  dataCache = { at: Date.now(), sha: f.sha, doc, text: f.text || JSON.stringify(doc) };
  return dataCache;
}
function cleanPost(p) {
  if (!p || typeof p !== 'object') return null;
  const id = str(p.id, 60).trim();
  const title = str(p.title, 1000).trim();
  if (!id || !title) return null;
  const d = v => (/^\d{4}-\d{2}-\d{2}$/.test(v || '') ? v : '');
  const date = d(p.date);
  const link = /^https?:\/\//i.test(p.link || '') ? str(p.link, 1500) : '';
  return {
    id, date, endDate: d(p.endDate) && d(p.endDate) > date ? d(p.endDate) : '',
    month: /^\d{4}-\d{2}$/.test(p.month || '') ? p.month : (date ? date.slice(0, 7) : ''),
    channel: str(p.channel, 60) || 'Social Media', title, type: str(p.type, 60) || 'Post',
    topics: Array.isArray(p.topics) ? p.topics.slice(0, 20).map(t => str(t, 60)).filter(Boolean) : [],
    status: STATUSES[p.status] ? p.status : 'planned', link, notes: str(p.notes, 3000)
  };
}
const FIELDS = { title: 'title', date: 'date', endDate: 'end date', channel: 'channel', type: 'type', status: 'status', link: 'link', notes: 'notes', topics: 'topics' };
function fmtVal(f, v) {
  if (f === 'status') return STATUSES[v] || v;
  if (f === 'date' || f === 'endDate') return fmtDate(v);
  if (f === 'topics') return (v || []).join(', ') || 'none';
  return trunc(v, 50) || 'none';
}
function diffPost(a, b) {
  const out = [];
  for (const f of Object.keys(FIELDS)) {
    const va = f === 'topics' ? (a.topics || []).join('|') : (a[f] || '');
    const vb = f === 'topics' ? (b.topics || []).join('|') : (b[f] || '');
    if (va === vb) continue;
    if (f === 'link') out.push(!a.link ? 'post link added' : !b.link ? 'post link removed' : 'post link changed');
    else if (f === 'notes') out.push('notes updated');
    else if (f === 'title') out.push(`title changed (was “${trunc(a.title, 60)}”)`);
    else out.push(`${FIELDS[f]}: ${fmtVal(f, a[f])} → ${fmtVal(f, b[f])}`);
  }
  return out;
}
async function saveChanges(env, user, upserts, deletes) {
  const ups = (Array.isArray(upserts) ? upserts : []).map(cleanPost).filter(Boolean);
  const dels = (Array.isArray(deletes) ? deletes : []).map(x => str(x, 60)).filter(Boolean);
  if (ups.length + dels.length > 3000) throw new HttpError(413, 'Too many changes in one save.');
  for (let attempt = 0; attempt < 5; attempt++) {
    const cur = await loadData(env, true);
    const doc = cur.doc;
    const map = new Map((doc.posts || []).map(p => [p.id, p]));
    const prevActivity = Array.isArray(doc.activity) ? doc.activity : [];
    const at = new Date().toISOString(), by = user.name || user.email.split('@')[0], stamp = Date.now().toString(36);
    const base = p => ({ postId: p.id, title: p.title, date: p.date || '', channel: p.channel });
    let entries = [];
    for (const p of ups) {
      const before = map.get(p.id);
      const row = Object.assign({}, p, { updatedAt: at, updatedBy: by });
      if (!before) {
        const wasDeleted = prevActivity.some(a => (a.action === 'deleted' && a.postId === p.id) || (a.action === 'bulk' && (a.snapshots || []).some(s => s.id === p.id)));
        entries.push(Object.assign({ action: wasDeleted ? 'restored' : 'added', changes: [] }, base(p)));
        map.set(p.id, row);
      } else {
        const ch = diffPost(before, p);
        if (ch.length) { entries.push(Object.assign({ action: 'edited', changes: ch }, base(p))); map.set(p.id, row); }
      }
    }
    for (const id of dels) {
      const before = map.get(id);
      if (before) { entries.push(Object.assign({ action: 'deleted', snapshot: before }, base(before))); map.delete(id); }
    }
    if (!entries.length) return { doc, saved: 0 };
    entries.forEach((e, i) => { e.id = `a${stamp}${i}`; e.at = at; e.by = by; });
    const saved = entries.length;
    if (entries.length > 25) {
      const c = a => entries.filter(e => e.action === a).length;
      entries = [{
        id: `a${stamp}b`, at, by, action: 'bulk', counts: { added: c('added') + c('restored'), edited: c('edited'), deleted: c('deleted') },
        titles: entries.slice(0, 15).map(e => `${e.action}: ${e.title}`),
        snapshots: entries.filter(e => e.action === 'deleted').slice(0, 150).map(e => e.snapshot)
      }];
    }
    const posts = [...map.values()].sort((a, b) => (a.date || (a.month || '') + '-99').localeCompare(b.date || (b.month || '') + '-99') || String(a.title).localeCompare(String(b.title)));
    const months = [...new Set(posts.map(p => (p.date ? p.date.slice(0, 7) : p.month)).filter(Boolean))].sort();
    const next = Object.assign({}, doc, { version: 1, updatedAt: at, months, posts, activity: entries.concat(prevActivity).slice(0, ACTIVITY_MAX) });
    const msg = saved === 1 && entries[0].title ? `${by} ${entries[0].action} “${trunc(entries[0].title, 60)}”` : `${by}: update media plan (${saved} changes)`;
    const text = JSON.stringify(next, null, 1);
    const res = await putFile(env, env.DATA_PATH || 'data/posts.json', text, cur.sha, msg);
    if (res.status === 409 || res.status === 422) continue;
    if (!res.ok) throw new HttpError(502, `GitHub ${res.status} saving data`);
    const j = await res.json();
    dataCache = { at: Date.now(), sha: j.content && j.content.sha, doc: next, text };
    return { doc: next, saved };
  }
  throw new HttpError(409, 'The plan was being saved by others at the same moment. Please try again.');
}

// ------------------------------------------------------------------ HTTP
function cors(env, req) {
  const origin = req.headers.get('Origin') || '';
  const allowed = String(env.ALLOWED_ORIGINS || '').split(',').map(s => s.trim()).filter(Boolean);
  const ok = allowed.includes('*') || allowed.includes(origin);
  return {
    'Access-Control-Allow-Origin': ok ? origin || '*' : allowed[0] || '',
    'Access-Control-Allow-Methods': 'GET, POST, PATCH, DELETE, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type, Authorization',
    'Access-Control-Max-Age': '86400',
    Vary: 'Origin'
  };
}
function json(env, req, body, status = 200, raw) {
  return new Response(raw || JSON.stringify(body), { status, headers: Object.assign({ 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' }, cors(env, req)) });
}
async function body(req) { try { return await req.json(); } catch (e) { return {}; } }

async function route(req, env) {
  const url = new URL(req.url);
  const path = url.pathname.replace(/\/+$/, '') || '/';
  const m = req.method;

  if (path === '/' || path === '/api/health') {
    return json(env, req, { ok: true, service: 'media-plan-calendar-api', configured: !!(env.GH_TOKEN && env.APP_SECRET && env.APP_SECRET.length >= 16), admins: adminEmails(env).length });
  }

  if (path === '/api/data' && m === 'GET') {
    const d = await loadData(env, url.searchParams.has('fresh'));
    return json(env, req, null, 200, d.text);
  }

  if (path === '/api/login' && m === 'POST') {
    const b = await body(req);
    const email = normEmail(b.email), password = String(b.password || '');
    if (!isEmail(email) || !password) throw new HttpError(400, 'Enter your email and password.');
    const ip = req.headers.get('CF-Connecting-IP') || '';
    checkThrottle(email); checkThrottle(ip);
    let { users } = await loadUsers(env, true);
    let u = users.find(x => x.email === email);
    if (!u && adminEmails(env).includes(email)) {
      // first sign-in of a configured admin: use the one-time ADMIN_PASSWORD, then they must choose their own
      if (!env.ADMIN_PASSWORD || !safeEqual(password, env.ADMIN_PASSWORD)) { noteFail(email); noteFail(ip); throw new HttpError(401, 'Wrong email or password.'); }
      u = await updateUsers(env, async list => {
        let x = list.find(y => y.email === email);
        if (!x) {
          x = { email, name: email.split('@')[0].replace(/[._-]+/g, ' ').replace(/\b\w/g, c => c.toUpperCase()), role: 'admin', active: true, mustChange: true, createdAt: new Date().toISOString() };
          await setPassword(env, x, password);
          list.push(x);
        }
        return x;
      }, `Login service: first sign-in of admin`);
    } else {
      if (!u || !u.hash) { noteFail(email); noteFail(ip); throw new HttpError(401, 'Wrong email or password.'); }
      const h = await hashPassword(env, password, u.salt);
      if (!safeEqual(h, u.hash)) { noteFail(email); noteFail(ip); throw new HttpError(401, 'Wrong email or password.'); }
      if (!u.active) throw new HttpError(403, 'Your access has been deactivated. Please contact the admin.');
    }
    fails.delete(email);
    return json(env, req, { token: await signSession(env, u), user: selfUser(u) });
  }

  if (path === '/api/me' && m === 'GET') {
    const u = await requireUser(env, req);
    return json(env, req, { user: selfUser(u) });
  }

  if (path === '/api/password' && m === 'POST') {
    const me = await requireUser(env, req);
    const b = await body(req);
    const next = String(b.next || '');
    if (next.length < 8) throw new HttpError(400, 'New password must be at least 8 characters.');
    if (!me.mustChange) {
      const h = await hashPassword(env, String(b.current || ''), me.salt);
      if (!safeEqual(h, me.hash)) throw new HttpError(400, 'Current password is wrong.');
    }
    const updated = await updateUsers(env, async list => {
      const x = list.find(y => y.email === me.email);
      await setPassword(env, x, next);
      x.mustChange = false; x.updatedAt = new Date().toISOString();
      if (b.name) x.name = str(b.name, 60).trim() || x.name;
      return x;
    }, 'Login service: password changed');
    return json(env, req, { token: await signSession(env, updated), user: selfUser(updated) });
  }

  if (path === '/api/profile' && m === 'POST') {
    const me = await requireUser(env, req);
    const b = await body(req);
    const name = str(b.name, 60).trim();
    if (!name) throw new HttpError(400, 'Enter a name.');
    const updated = await updateUsers(env, async list => { const x = list.find(y => y.email === me.email); x.name = name; x.updatedAt = new Date().toISOString(); return x; }, 'Login service: profile updated');
    return json(env, req, { user: selfUser(updated) });
  }

  if (path === '/api/save' && m === 'POST') {
    const me = await requireUser(env, req);
    if (me.mustChange) throw new HttpError(403, 'Please set your own password first.');
    const b = await body(req);
    const r = await saveChanges(env, me, b.upserts, b.deletes);
    return json(env, req, r);
  }

  if (path === '/api/users') {
    const me = await requireUser(env, req, 'admin');
    if (m === 'GET') {
      const { users } = await loadUsers(env, true);
      return json(env, req, { users: users.map(publicUser).sort((a, b) => a.email.localeCompare(b.email)) });
    }
    const b = await body(req);
    const email = normEmail(b.email);
    if (!isEmail(email)) throw new HttpError(400, 'Enter a valid email address.');
    if (m === 'POST') {
      const pw = tempPassword();
      const u = await updateUsers(env, async list => {
        if (list.some(x => x.email === email)) throw new HttpError(409, 'This email is already in the list.');
        const x = { email, name: str(b.name, 60).trim() || email.split('@')[0], role: b.role === 'admin' ? 'admin' : 'editor', active: true, mustChange: true, createdAt: new Date().toISOString(), createdBy: me.email };
        await setPassword(env, x, pw);
        list.push(x);
        return x;
      }, `Login service: user added`);
      return json(env, req, { user: publicUser(u), tempPassword: pw });
    }
    if (m === 'PATCH') {
      let pw = '';
      const u = await updateUsers(env, async list => {
        const x = list.find(y => y.email === email);
        if (!x) throw new HttpError(404, 'User not found.');
        if (email === me.email && (b.active === false || (b.role && b.role !== 'admin'))) throw new HttpError(400, 'You cannot deactivate yourself or remove your own admin role.');
        if (typeof b.active === 'boolean') { x.active = b.active; if (!b.active) x.pv = (x.pv || 0) + 1; }
        if (b.role === 'admin' || b.role === 'editor') x.role = b.role;
        if (typeof b.name === 'string' && b.name.trim()) x.name = str(b.name, 60).trim();
        if (b.resetPassword) { pw = tempPassword(); await setPassword(env, x, pw); x.mustChange = true; }
        x.updatedAt = new Date().toISOString(); x.updatedBy = me.email;
        return x;
      }, `Login service: user updated`);
      return json(env, req, { user: publicUser(u), tempPassword: pw || undefined });
    }
    if (m === 'DELETE') {
      if (email === me.email) throw new HttpError(400, 'You cannot remove yourself.');
      await updateUsers(env, async list => {
        const i = list.findIndex(y => y.email === email);
        if (i < 0) throw new HttpError(404, 'User not found.');
        list.splice(i, 1);
      }, `Login service: user removed`);
      return json(env, req, { ok: true });
    }
  }

  throw new HttpError(404, 'Not found');
}

export default {
  async fetch(req, env) {
    if (req.method === 'OPTIONS') return new Response(null, { status: 204, headers: cors(env, req) });
    try {
      return await route(req, env);
    } catch (err) {
      const status = err instanceof HttpError ? err.status : 500;
      if (status === 500 && !(err instanceof HttpError)) console.error(err);
      return json(env, req, { error: err instanceof HttpError ? err.message : 'Something went wrong in the login service.' }, status);
    }
  }
};

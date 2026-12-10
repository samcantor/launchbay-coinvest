// Co-invest desk API: a small shared document store (D1), file storage (R2),
// the open-tracking pixel, and the one-time FundTrack import.
// Every route except /api/config and the pixel needs a Microsoft sign-in from the Launchbay tenant.
import CFG from '../_config.js';
import SEED from '../_seed.json';

const J = (o, s = 200) => new Response(JSON.stringify(o), { status: s, headers: { 'content-type': 'application/json', 'cache-control': 'no-store' } });
const GIF = Uint8Array.from(atob('R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7'), c => c.charCodeAt(0));

/* ---------- Microsoft ID token check ---------- */
let JWKS = null, JWKS_AT = 0;
async function jwks() {
  if (JWKS && Date.now() - JWKS_AT < 3.6e6) return JWKS;
  const r = await fetch(`https://login.microsoftonline.com/${CFG.tenantId}/discovery/v2.0/keys`);
  JWKS = (await r.json()).keys; JWKS_AT = Date.now(); return JWKS;
}
const b64u = s => Uint8Array.from(atob(s.replace(/-/g, '+').replace(/_/g, '/') + '==='.slice((s.length + 3) % 4)), c => c.charCodeAt(0));
async function who(req) {
  const tok = (req.headers.get('authorization') || '').replace(/^Bearer /, '');
  if (!tok) return null;
  try {
    const [h, p, sg] = tok.split('.');
    const hd = JSON.parse(new TextDecoder().decode(b64u(h)));
    const pl = JSON.parse(new TextDecoder().decode(b64u(p)));
    let k = (await jwks()).find(x => x.kid === hd.kid);
    if (!k) { JWKS = null; k = (await jwks()).find(x => x.kid === hd.kid); }
    if (!k) return null;
    const key = await crypto.subtle.importKey('jwk', { kty: k.kty, n: k.n, e: k.e, alg: 'RS256', ext: true }, { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' }, false, ['verify']);
    const ok = await crypto.subtle.verify('RSASSA-PKCS1-v1_5', key, b64u(sg), new TextEncoder().encode(h + '.' + p));
    const now = Date.now() / 1000;
    if (!ok || pl.exp < now - 60 || pl.aud !== CFG.clientId || pl.tid !== CFG.tenantId) return null;
    return { email: String(pl.preferred_username || pl.email || '').toLowerCase(), name: pl.name || '' };
  } catch { return null; }
}

/* ---------- store ---------- */
let ready = false;
async function init(db) {
  if (ready) return;
  await db.prepare('CREATE TABLE IF NOT EXISTS docs (path TEXT PRIMARY KEY, coll TEXT NOT NULL, data TEXT, updated INTEGER NOT NULL, deleted INTEGER NOT NULL DEFAULT 0, by TEXT)').run();
  await db.prepare('CREATE INDEX IF NOT EXISTS docs_coll ON docs(coll, updated)').run();
  await db.prepare('CREATE TABLE IF NOT EXISTS files (id TEXT PRIMARY KEY, name TEXT, type TEXT, size INTEGER, chunks INTEGER, by TEXT, created INTEGER)').run();
  await db.prepare('CREATE TABLE IF NOT EXISTS file_chunks (id TEXT NOT NULL, idx INTEGER NOT NULL, data BLOB, PRIMARY KEY (id, idx))').run();
  ready = true;
}
const collOf = p => p.split('/').slice(0, -1).join('/');
const okPath = p => typeof p === 'string' && /^[\w@.\-]+(\/[\w@.\-]+)*$/.test(p) && p.split('/').length % 2 === 0;
let clock = 0;
const tick = () => (clock = Math.max(Date.now(), clock + 1));

async function getDoc(db, path) {
  const r = await db.prepare('SELECT data, deleted FROM docs WHERE path = ?').bind(path).first();
  return r && !r.deleted ? JSON.parse(r.data) : null;
}
async function putDoc(db, path, data, by) {
  await db.prepare('INSERT INTO docs (path, coll, data, updated, deleted, by) VALUES (?1, ?2, ?3, ?4, 0, ?5) ON CONFLICT(path) DO UPDATE SET data = ?3, updated = ?4, deleted = 0, by = ?5')
    .bind(path, collOf(path), JSON.stringify(data), tick(), by || '').run();
}

export async function onRequest({ request, env, params }) {
  const url = new URL(request.url);
  const parts = [].concat(params.path || []);
  const route = parts.join('/');
  const db = env.DB;

  if (route === 'config') return J({ clientId: CFG.clientId, tenantId: CFG.tenantId, ready: !/PASTE/.test(CFG.clientId) && !!db });

  /* open-tracking pixel: /api/o/<token>.gif (public, no sign-in) */
  if (parts[0] === 'o' && parts[1]) {
    const token = parts[1].replace(/\.gif$/, '');
    try {
      if (db && /^[\w-]{8,64}$/.test(token)) {
        await init(db);
        const t = await getDoc(db, 'opens/' + token);
        if (t && t.path) {
          const r = await getDoc(db, t.path);
          const sentAt = Date.parse(t.sentAt || 0) || 0;
          // ignore loads in the first 2 minutes: usually the sender's own Outlook rendering the sent copy
          if (r && Date.now() - sentAt > 120000) {
            const now = new Date().toISOString();
            r.opens = (r.opens || 0) + 1; r.lastOpenAt = now; if (!r.openedAt) r.openedAt = now;
            await putDoc(db, t.path, r, 'pixel');
          }
        }
      }
    } catch { /* never fail the image */ }
    return new Response(GIF, { headers: { 'content-type': 'image/gif', 'cache-control': 'no-store, max-age=0' } });
  }

  // local testing only: never active on the live site
  const me = (env.DEV_BYPASS === '1' && url.hostname === 'localhost') ? { email: 'dev@localhost', name: 'Dev' } : await who(request);
  if (!me) return J({ error: 'sign-in required' }, 401);
  if (!db) return J({ error: 'database not connected (DB)' }, 500);
  await init(db);

  try {
    if (route === 'me') return J(me);

    if (route === 'docs' && request.method === 'GET') {
      const coll = url.searchParams.get('coll') || '';
      const since = +url.searchParams.get('since') || 0;
      const rows = await db.prepare('SELECT path, data, updated, deleted FROM docs WHERE coll = ? AND updated > ? ORDER BY updated').bind(coll, since).all();
      const docs = rows.results.map(r => ({ path: r.path, id: r.path.split('/').pop(), deleted: !!r.deleted, data: r.deleted ? null : JSON.parse(r.data), updated: r.updated }));
      return J({ now: docs.length ? docs[docs.length - 1].updated : since, docs });
    }
    if (route === 'doc') {
      const path = request.method === 'GET' || request.method === 'DELETE' ? url.searchParams.get('path') : null;
      if (request.method === 'GET') { if (!okPath(path)) return J({ error: 'bad path' }, 400); const d = await getDoc(db, path); return J({ exists: !!d, data: d }); }
      if (request.method === 'DELETE') {
        if (!okPath(path)) return J({ error: 'bad path' }, 400);
        await db.prepare('UPDATE docs SET deleted = 1, data = NULL, updated = ?2, by = ?3 WHERE path = ?1').bind(path, tick(), me.email).run();
        return J({ ok: true });
      }
      if (request.method === 'PUT') {
        const b = await request.json();
        if (!okPath(b.path) || typeof b.data !== 'object') return J({ error: 'bad request' }, 400);
        let data = b.data;
        if (b.mode === 'merge' || b.mode === 'update') {
          const cur = await getDoc(db, b.path);
          if (!cur && b.mode === 'update') return J({ error: 'not found' }, 404);
          data = Object.assign(cur || {}, data);
        }
        await putDoc(db, b.path, data, me.email);
        return J({ ok: true });
      }
    }
    if (route === 'files' && request.method === 'POST') {
      const id = crypto.randomUUID();
      const name = decodeURIComponent(request.headers.get('x-name') || 'file');
      const type = request.headers.get('content-type') || 'application/octet-stream';
      if (env.FILES) {
        const obj = await env.FILES.put(id, request.body, { httpMetadata: { contentType: type }, customMetadata: { name, by: me.email } });
        return J({ id, size: obj.size, contentType: type, name });
      }
      // no R2: store in the database in 1 MB pieces
      const buf = new Uint8Array(await request.arrayBuffer());
      if (buf.length > 40e6) return J({ error: 'File is over 40 MB' }, 413);
      const CH = 1e6, n = Math.max(1, Math.ceil(buf.length / CH)), stmts = [];
      for (let i = 0; i < n; i++) stmts.push(db.prepare('INSERT INTO file_chunks (id, idx, data) VALUES (?, ?, ?)').bind(id, i, buf.subarray(i * CH, (i + 1) * CH)));
      stmts.push(db.prepare('INSERT INTO files (id, name, type, size, chunks, by, created) VALUES (?, ?, ?, ?, ?, ?, ?)').bind(id, name, type, buf.length, n, me.email, Date.now()));
      for (let i = 0; i < stmts.length; i += 10) await db.batch(stmts.slice(i, i + 10));
      return J({ id, size: buf.length, contentType: type, name });
    }
    if (parts[0] === 'files' && parts[1] && request.method === 'GET') {
      if (env.FILES) {
        const o = await env.FILES.get(parts[1]);
        if (o) return new Response(o.body, { headers: { 'content-type': o.httpMetadata?.contentType || 'application/octet-stream', 'cache-control': 'private, max-age=3600' } });
      }
      const f = await db.prepare('SELECT type, size, chunks FROM files WHERE id = ?').bind(parts[1]).first();
      if (!f) return J({ error: 'not found' }, 404);
      const out = new Uint8Array(f.size);
      let off = 0;
      for (let i = 0; i < f.chunks; i++) {
        const c = await db.prepare('SELECT data FROM file_chunks WHERE id = ? AND idx = ?').bind(parts[1], i).first();
        const b = new Uint8Array(c.data); out.set(b, off); off += b.length;
      }
      return new Response(out, { headers: { 'content-type': f.type || 'application/octet-stream', 'cache-control': 'private, max-age=3600' } });
    }
    if (route === 'seed' && request.method === 'POST') {
      let added = 0;
      for (let i = 0; i < SEED.length; i += 50) {
        const batch = SEED.slice(i, i + 50).map(r => db.prepare('INSERT OR IGNORE INTO docs (path, coll, data, updated, deleted, by) VALUES (?1, ?2, ?3, ?4, 0, ?5)')
          .bind('investors/' + r.id, 'investors', JSON.stringify({ ...r, updatedAt: new Date().toISOString() }), tick(), me.email));
        const res = await db.batch(batch);
        added += res.reduce((n, x) => n + (x.meta?.changes || 0), 0);
      }
      return J({ added, total: SEED.length });
    }
    return J({ error: 'not found' }, 404);
  } catch (e) {
    return J({ error: String(e && e.message || e) }, 500);
  }
}

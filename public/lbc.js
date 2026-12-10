/* Launchbay co-invest desk: platform layer for the standalone site.
   Provides the same small API the desk was built on (db / mcp / user / assets),
   backed by Microsoft sign-in, Microsoft Graph mail and the site's own API (Cloudflare D1 + R2). */
(() => {
  const SCOPES = ['User.Read', 'Mail.Send', 'Mail.ReadWrite'];
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const st = { cfg: null, msal: null, acct: null, gate: null };
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const err = (code, message) => Object.assign(new Error(message || code), { code, message: message || code });

  /* ---------- sign-in ---------- */
  async function boot() {
    st.cfg = await fetch('/api/config').then(r => r.json()).catch(() => ({}));
    if (!st.cfg.ready) { showGate('setup'); throw err('not_granted', 'Setup not finished'); }
    st.msal = new msal.PublicClientApplication({
      auth: { clientId: st.cfg.clientId, authority: 'https://login.microsoftonline.com/' + st.cfg.tenantId, redirectUri: location.origin + '/' },
      cache: { cacheLocation: 'localStorage' },
    });
    if (st.msal.initialize) await st.msal.initialize();
    const r = await st.msal.handleRedirectPromise().catch(e => { console.warn(e); return null; });
    st.acct = (r && r.account) || st.msal.getAllAccounts()[0] || null;
    if (!st.acct) { showGate('login'); await new Promise(() => {}); }
    st.msal.setActiveAccount(st.acct);
    if (location.hash.startsWith('#code=') || location.hash.startsWith('#state=')) history.replaceState(null, '', location.pathname);
  }
  function showGate(kind) {
    const app = document.getElementById('app');
    if (!app) return;
    app.innerHTML = kind === 'setup'
      ? '<div class="card empty"><b>Setup not finished</b>The Microsoft sign-in details have not been added yet. See SETUP.md.</div>'
      : '<div class="card" style="max-width:420px;margin:60px auto;padding:28px;text-align:center;display:flex;flex-direction:column;gap:14px;align-items:center"><div class="eyebrow">Launchbay Capital</div><h1 style="margin:0">Co-invest desk</h1><p class="sub">Sign in with your Launchbay Microsoft account.</p><button class="btn primary" id="msin" style="height:40px">Sign in with Microsoft</button></div>';
    const b = document.getElementById('msin');
    if (b) b.onclick = () => st.msal.loginRedirect({ scopes: SCOPES, prompt: 'select_account' });
  }
  async function idToken() {
    let r = await st.msal.acquireTokenSilent({ scopes: ['openid', 'profile', 'User.Read'], account: st.acct });
    const exp = r.idTokenClaims && r.idTokenClaims.exp;
    if (exp && exp * 1000 < Date.now() + 120000) r = await st.msal.acquireTokenSilent({ scopes: ['openid', 'profile', 'User.Read'], account: st.acct, forceRefresh: true });
    return r.idToken;
  }
  async function graphToken() {
    try { return (await st.msal.acquireTokenSilent({ scopes: SCOPES, account: st.acct })).accessToken; }
    catch (e) { if (e instanceof msal.InteractionRequiredAuthError) { await st.msal.acquireTokenRedirect({ scopes: SCOPES }); } throw err('needs_reauth', 'Please sign in again.'); }
  }
  async function api(path, opt = {}) {
    const r = await fetch('/api/' + path, { ...opt, headers: { ...(opt.headers || {}), authorization: 'Bearer ' + await idToken() } });
    if (r.status === 401) throw err('needs_reauth', 'Please sign in again.');
    const j = r.headers.get('content-type')?.includes('json') ? await r.json() : r;
    if (!r.ok) throw err('tool_error', j.error || r.statusText);
    return j;
  }
  async function graph(path, opt = {}, tries = 2) {
    const r = await fetch(path.startsWith('http') ? path : GRAPH + path, { ...opt, headers: { 'content-type': 'application/json', ...(opt.headers || {}), authorization: 'Bearer ' + await graphToken() } });
    if ((r.status === 429 || r.status >= 500) && tries > 0) { await sleep((+r.headers.get('retry-after') || 2) * 1000); return graph(path, opt, tries - 1); }
    if (r.status === 202 || r.status === 204) return {};
    const j = await r.json().catch(() => ({}));
    if (!r.ok) throw err(r.status === 401 ? 'needs_reauth' : 'tool_error', j.error?.message || r.statusText);
    return j;
  }

  /* ---------- shared store (polling sync) ---------- */
  const colls = new Map();
  function coll(name) {
    if (!colls.has(name)) colls.set(name, { docs: new Map(), since: 0, subs: new Set(), loaded: false, busy: null, timer: null });
    return colls.get(name);
  }
  const snap = c => ({ metadata: { fromCache: false }, docs: [...c.docs.entries()].map(([id, d]) => ({ id, exists: true, data: () => d })) });
  async function pull(name) {
    const c = coll(name);
    if (c.busy) return c.busy;
    c.busy = (async () => {
      const j = await api('docs?coll=' + encodeURIComponent(name) + '&since=' + c.since);
      let changed = !c.loaded;
      for (const d of j.docs) { changed = true; if (d.deleted) c.docs.delete(d.id); else c.docs.set(d.id, d.data); }
      c.since = Math.max(c.since, j.now || 0); c.loaded = true;
      if (changed) notify(name);
    })().finally(() => { c.busy = null; });
    return c.busy;
  }
  function notify(name) { const c = coll(name); for (const s of c.subs) { try { s(snap(c)); } catch (e) { console.error(e); } } }
  function watch(name) {
    const c = coll(name);
    if (!c.timer) c.timer = setInterval(() => { if (!document.hidden && c.subs.size) pull(name).catch(() => {}); }, 15000);
  }
  const split = p => { const a = p.split('/'); return [a.slice(0, -1).join('/'), a[a.length - 1]]; };
  const db = {
    collection(name) {
      return {
        onSnapshot(cb, onErr) { const c = coll(name); c.subs.add(cb); watch(name); if (c.loaded) setTimeout(() => cb(snap(c))); pull(name).catch(e => onErr && onErr(e)); return () => c.subs.delete(cb); },
        async get() { await pull(name); return snap(coll(name)); },
        doc(id) { return db.doc(name + '/' + id); },
      };
    },
    doc(path) {
      const [cn, id] = split(path);
      const local = (data, del) => { const c = coll(cn); if (del) c.docs.delete(id); else c.docs.set(id, data); notify(cn); };
      return {
        async get() { const j = await api('doc?path=' + encodeURIComponent(path)); return { exists: j.exists, data: () => j.data }; },
        onSnapshot(cb, onErr) { const w = s => { const d = coll(cn).docs.get(id); cb({ exists: !!d, data: () => d }); }; return db.collection(cn).onSnapshot(w, onErr); },
        async set(data) { local(JSON.parse(JSON.stringify(data))); await api('doc', { method: 'PUT', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ path, data, mode: 'set' }) }); pull(cn).catch(() => {}); },
        async update(data) { const c = coll(cn); const cur = c.docs.get(id); if (cur) local({ ...cur, ...JSON.parse(JSON.stringify(data)) }); await api('doc', { method: 'PUT', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ path, data, mode: 'update' }) }); pull(cn).catch(() => {}); },
        async delete() { local(null, true); await api('doc?path=' + encodeURIComponent(path), { method: 'DELETE' }); pull(cn).catch(() => {}); },
      };
    },
  };

  /* ---------- Outlook via Microsoft Graph ---------- */
  const SEL = 'id,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,bodyPreview,webLink,internetMessageId,conversationId';
  const shape = m => ({
    id: m.id, uri: 'graph:' + m.id, subject: m.subject || '', sender: (m.from?.emailAddress?.address || '').toLowerCase(), senderName: m.from?.emailAddress?.name || '',
    recipients: [...(m.toRecipients || []), ...(m.ccRecipients || [])].map(x => (x.emailAddress?.address || '').toLowerCase()),
    receivedDateTime: m.receivedDateTime, sentDateTime: m.sentDateTime, summary: m.bodyPreview || '', webLink: m.webLink, internetMessageId: m.internetMessageId,
  });
  const q = s => encodeURIComponent(s);
  async function search(a) {
    const top = Math.min(+a.limit || 25, 50);
    let path;
    if (a.sender && a.sender.includes('@') && a.afterDateTime) {
      const after = new Date(a.afterDateTime).toISOString();
      path = `/me/messages?$filter=${q(`from/emailAddress/address eq '${a.sender.replace(/'/g, "''")}' and receivedDateTime ge ${after}`)}&$top=${top}&$select=${SEL}`;
    } else {
      const who = (a.sender || a.recipient || '').replace(/"/g, '');
      path = `/me/messages?$search=${q(`"participants:${who}"`)}&$top=${top}&$select=${SEL}`;
    }
    const j = await graph(path);
    return (j.value || []).map(shape);
  }
  async function toB64(blob) { const b = new Uint8Array(await blob.arrayBuffer()); let s = ''; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000)); return btoa(s); }
  async function fileBlob(id) { const r = await fetch('/api/files/' + id, { headers: { authorization: 'Bearer ' + await idToken() } }); if (!r.ok) throw err('tool_error', 'Attachment could not be loaded'); return r.blob(); }
  async function send(input) {
    const addr = a => ({ emailAddress: { address: a } });
    const message = { subject: input.subject, body: { contentType: 'HTML', content: input.body }, toRecipients: (input.to || []).map(addr), ccRecipients: (input.cc || []).map(addr) };
    const files = [];
    for (const f of input.attachments || []) files.push({ ...f, blob: await fileBlob(f.fileId) });
    const total = files.reduce((n, f) => n + f.blob.size, 0);
    if (total < 3e6) {
      if (files.length) message.attachments = await Promise.all(files.map(async f => ({ '@odata.type': '#microsoft.graph.fileAttachment', name: f.name, contentType: f.contentType || f.blob.type || 'application/octet-stream', contentBytes: await toB64(f.blob) })));
      await graph('/me/sendMail', { method: 'POST', body: JSON.stringify({ message, saveToSentItems: true }) });
      return { sent: true };
    }
    // large attachments: draft, upload in chunks, then send
    const draft = await graph('/me/messages', { method: 'POST', body: JSON.stringify(message) });
    try {
      for (const f of files) {
        if (f.blob.size < 3e6) { await graph(`/me/messages/${draft.id}/attachments`, { method: 'POST', body: JSON.stringify({ '@odata.type': '#microsoft.graph.fileAttachment', name: f.name, contentType: f.contentType || f.blob.type, contentBytes: await toB64(f.blob) }) }); continue; }
        const ses = await graph(`/me/messages/${draft.id}/attachments/createUploadSession`, { method: 'POST', body: JSON.stringify({ AttachmentItem: { attachmentType: 'file', name: f.name, size: f.blob.size } }) });
        const CH = 3 * 1024 * 1024;
        for (let o = 0; o < f.blob.size; o += CH) {
          const part = f.blob.slice(o, Math.min(o + CH, f.blob.size));
          const r = await fetch(ses.uploadUrl, { method: 'PUT', headers: { 'content-type': 'application/octet-stream', 'content-range': `bytes ${o}-${o + part.size - 1}/${f.blob.size}` }, body: part });
          if (!r.ok && r.status !== 201 && r.status !== 200) throw err('tool_error', 'Attachment upload failed');
        }
      }
      await graph(`/me/messages/${draft.id}/send`, { method: 'POST' });
    } catch (e) { graph(`/me/messages/${draft.id}`, { method: 'DELETE' }).catch(() => {}); throw e; }
    return { sent: true };
  }
  async function captureSignature() {
    const j = await graph(`/me/mailFolders/sentitems/messages?$top=20&$select=body,toRecipients&$orderby=sentDateTime desc`);
    for (const m of j.value || []) {
      const html = m.body?.content || '';
      if (!/id="?Signature/i.test(html)) continue;
      const doc = new DOMParser().parseFromString(html, 'text/html');
      const sig = doc.getElementById('Signature') || doc.querySelector('[id^="Signature"]');
      if (!sig) continue;
      sig.querySelectorAll('script,style,iframe,object').forEach(x => x.remove());
      sig.querySelectorAll('img').forEach(x => { if (!/^https:/.test(x.getAttribute('src') || '')) x.remove(); });
      sig.querySelectorAll('*').forEach(x => [...x.attributes].forEach(a => { if (/^on/i.test(a.name)) x.removeAttribute(a.name); }));
      const styled = doc.querySelector('[style*="font-size"]');
      const font = styled ? (styled.getAttribute('style') || '').split(';').filter(s => /font-family|font-size|color/.test(s)).join(';') : '';
      return { html: sig.outerHTML, text: sig.innerText || sig.textContent || '', font };
    }
    return null;
  }
  const mcp = {
    async listTools() { return { servers: [{ server: 'Microsoft 365', authStatus: 'connected', tools: [] }] }; },
    async callTool(server, tool, input = {}) {
      if (tool === 'get_me') { const p = await graph('/me?$select=displayName,mail,userPrincipalName'); return { payload: p }; }
      if (tool === 'outlook_send_mail') return { payload: await send(input) };
      if (tool === 'outlook_email_search') return { payload: await search(input), content: [] };
      if (tool === 'read_resource') { const id = String(input.uri || '').replace(/^graph:/, ''); const p = await graph(`/me/messages/${encodeURIComponent(id)}?$select=body,subject,from,receivedDateTime,webLink`); return { payload: { body: { contentType: p.body?.contentType, content: p.body?.content }, webLink: p.webLink } }; }
      throw err('bad_request', 'Unknown tool ' + tool);
    },
  };
  const user = { id: async () => (st.acct.username || '').toLowerCase(), me: async () => ({ name: st.acct.name || '' }), isOwner: async () => false };
  const assets = {
    async upload(file) { const j = await api('files', { method: 'POST', headers: { 'content-type': file.type || 'application/octet-stream', 'x-name': encodeURIComponent(file.name || 'file') }, body: file }); return { id: j.id, url: '', sizeBytes: j.size, contentType: j.contentType }; },
  };

  let ready = null;
  window.claude = { use(name) { ready = ready || boot(); return ready.then(() => ({ db, mcp, user, assets })[name] || null); } };
  window.LBC = {
    standalone: true,
    captureSignature,
    seed: () => api('seed', { method: 'POST' }),
    async openFile(id, name) { const b = await fileBlob(id); const u = URL.createObjectURL(b); const a = document.createElement('a'); a.href = u; a.download = name || 'file'; a.target = '_blank'; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 60000); },
    signOut() { st.msal.logoutRedirect({ account: st.acct, postLogoutRedirectUri: location.origin + '/' }); },
  };
})();

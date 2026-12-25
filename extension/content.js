/*
 * Outlook Attachment Drag & Drop  (runs in the page's own JS world)
 *
 * 1. Watches Outlook's own network responses (fetch/XHR to service.svc) and
 *    collects attachment metadata (id, name, type) as Outlook loads a message.
 * 2. Shows a small "attachments" panel; each row can be dragged into File
 *    Explorer using Chromium's non-standard "DownloadURL" drag type.
 * 3. Also tries to make Outlook's own attachment cards draggable.
 * 4. "Save all to folder" writes every attachment into a folder you pick.
 *
 * UNVERIFIED against a live tenant: the JSON shape (AttachmentId.Id / Name),
 * the GetFileAttachment URL, and the canary source. Set DEBUG and check the
 * console ("[ODD]" lines) and window.__odd.* when testing.
 */
(() => {
  if (window.__oddLoaded) return;
  window.__oddLoaded = true;

  const VERSION = '0.3.5';
  const DEBUG = true;
  const log = (...a) => DEBUG && console.log('[ODD]', ...a);

  const known = new Map();      // attachmentId -> {id,name,contentType,size,t}
  const seenAt = new Map();     // attachment id -> last time Outlook requested its thumbnail (= its card was rendered)
  let epoch = Date.now();       // last time the selected email changed
  let showAll = false;          // panel toggle: list every attachment seen, not only those on screen
  const harvest = {};           // action/path -> number of attachments harvested (diagnostics)
  const shapeNotes = new Set(); // key names (no values) of attachment-like data we could NOT parse
  let latestBatch = [];         // attachments from the most recent response
  let canary = null;            // X-OWA-CANARY value, if we can find one
  const tokensByHost = {};      // host -> "Bearer …" (Outlook uses different tokens for different hosts)
  let authHeader = null;        // "Bearer …" copied from Outlook's own calls (kept in memory only, never logged)
  let svcPrefix = null;         // e.g. /owa/<mailbox>  (learned from Outlook's own requests)
  let svcOrigin = null;         // host Outlook itself sends attachment calls to (may differ from the page host)
  let ownInit = null;           // fetch options (credentials) Outlook uses for its own download
  const learnErrors = [];
  let svcOwn = false;           // true once svcQuery was copied from Outlook's OWN GetFileAttachment request
  let svcQuery = null;          // query params Outlook itself sends on /service.svc/s/ calls (values may be empty)
  let svcExtra = {};            // owa, scriptVer, clientId, origin ... copied from Outlook's own requests
  const failures = [];          // failed download attempts (status + redacted server text)
  const requests = [];          // log of attachment-related requests (paths/keys only)
  let recording = false;        // 'Record Outlook download' mode: log everything for a short time
  let inMine = false;
  const blobs = new Map();      // attachmentId -> blob: URL, prefetched for dragging

  // ---------- 1. harvest metadata from Outlook's own calls ----------

  function scan(node, out, depth = 0) {
    if (!node || typeof node !== 'object' || depth > 14) return;
    if (Array.isArray(node)) { node.forEach(n => scan(n, out, depth + 1)); return; }
    const id = node.AttachmentId && node.AttachmentId.Id;
    if (id && typeof node.Name === 'string' && !node.IsInline) {
      out.push({ id, name: node.Name, contentType: node.ContentType || '', size: node.Size || 0 });
    }
    for (const k in node) scan(node[k], out, depth + 1);
  }

  function shapeScan(node, tag, depth = 0, budget = { n: 4000 }) {
    if (!node || typeof node !== 'object' || depth > 8 || budget.n-- < 0 || shapeNotes.size >= 15) return;
    if (Array.isArray(node)) { node.slice(0, 5).forEach(n => shapeScan(n, tag, depth + 1, budget)); return; }
    for (const k in node) {
      const v = node[k];
      if (/attachment/i.test(k) && v && typeof v === 'object') {
        const sample = Array.isArray(v) ? v[0] : v;
        shapeNotes.add(`${tag}: ${k} -> ${sample && typeof sample === 'object' ? Object.keys(sample).slice(0, 15).join(',') : typeof sample}`);
      }
      shapeScan(v, tag, depth + 1, budget);
    }
  }
  function ingest(json, tag) {
    tag = tag || 'unknown';
    const found = [];
    scan(json, found);
    if (!found.length) { try { shapeScan(json, tag); } catch (_) {} return; }
    harvest[tag] = (harvest[tag] || 0) + found.length;
    found.forEach(a => known.set(a.id, { ...a, t: Date.now() }));
    latestBatch = found;
    log('attachments seen:', found.map(a => a.name));
    schedule();
  }
  function tagOf(url) { try { const u = new URL(url, location.href); return u.searchParams.get('action') || u.pathname.replace(/[^/]{24,}/g, '<id>'); } catch (_) { return 'unknown'; } }

  function readHeader(headers, name) {
    try {
      if (!headers) return null;
      if (typeof headers.get === 'function') return headers.get(name);
      if (Array.isArray(headers)) { const h = headers.find(p => String(p[0]).toLowerCase() === name); return h && h[1]; }
      for (const k in headers) if (k.toLowerCase() === name) return headers[k];
    } catch (_) {}
    return null;
  }
  function hostOf(url) { try { return new URL(url, location.href).host; } catch (_) { return ''; } }
  function noteHeaders(headers, url) {
    const c = readHeader(headers, 'x-owa-canary'); if (c) canary = c;
    const t = readHeader(headers, 'authorization');
    if (t && /^bearer /i.test(t)) { authHeader = t; const h = hostOf(url); if (h) tokensByHost[h] = t; }
  }
  const tokenFor = () => (svcOrigin && tokensByHost[hostOf(svcOrigin)]) || authHeader;
  const RX = /attachment|download|getfile|service\.svc\/s\//i;
  // Learn the mailbox path, canary and standard params from Outlook's own service.svc/s/ calls.
  // viaObserver: the URL came from the resource-timing log, which also contains OUR requests.
  function learn(url, viaObserver, init) {
    try {
      const u = new URL(url, location.href);
      if (!/^https?:$/.test(u.protocol)) return;
      const isDl = /GetFileAttachment/i.test(u.pathname);
      if (isDl && viaObserver) return;                              // never learn from our own requests
      const m = u.pathname.match(/^(\/owa(?:\/[^/]+)?)\/service\.svc\/s\//i);
      if (!m) return;
      const hasBox = m[1] !== '/owa';
      if (!hasBox && svcPrefix && svcPrefix !== '/owa') return;     // never downgrade to the bare path
      svcPrefix = m[1]; svcOrigin = u.origin;
      const c = u.searchParams.get('X-OWA-CANARY'); if (c) canary = c;
      if (isDl) {                                                   // Outlook's own download: copy it exactly
        svcQuery = [...u.searchParams.entries()].filter(([k]) => k !== 'id'); svcOwn = true;
        if (init && init.credentials) ownInit = { credentials: init.credentials };
      } else if (!svcOwn) {                                         // e.g. thumbnails: a weaker template
        svcQuery = [...u.searchParams.entries()].filter(([k]) => !/^(id|thumbnailType|animation|size|isImagePreview)$/i.test(k));
      }
      for (const k of ['owa', 'scriptVer', 'clientId', 'origin']) { const v = u.searchParams.get(k); if (v) svcExtra[k] = v; }
    } catch (e) { if (learnErrors.length < 5) learnErrors.push(String(e)); }
  }
  const learned = () => !!(svcPrefix && svcPrefix !== '/owa');
  const HINT = 'Not ready: in Outlook, click an attachment\'s own Download once (it can be any file), then hover a row here again.';
  function push(e) { requests.push(e); if (requests.length > 200) requests.shift(); log('request', e); }
  function logReq(kind, method, url, status, extra) {
    try {
      if (!recording && !RX.test(url)) return;
      const u = new URL(url, location.href);
      const e = { kind, method, path: u.pathname.replace(/[^/]{24,}/g, '<id>'), queryKeys: [...u.searchParams.keys()], status, ...extra };
      const act = u.searchParams.get('action'); if (act) e.action = act;
      push(e);
    } catch (_) {}
  }
  // Links / pop-ups / forms / blob downloads (shape only, no ids).
  function logNav(kind, href, extra) {
    try {
      if (!recording && !RX.test(href)) return;
      const u = new URL(href, location.href);
      const http = /^https?:$/.test(u.protocol);
      push({ kind, scheme: u.protocol, sameOrigin: u.origin === location.origin, path: http ? u.pathname.replace(/[^/]{24,}/g, '<id>') : '', queryKeys: http ? [...u.searchParams.keys()] : [], ...extra });
    } catch (_) {}
  }

  // Catch downloads Outlook starts by link click, window.open, form submit, blob links or resource load.
  document.addEventListener('click', e => {
    const a = e.target && e.target.closest && e.target.closest('a[href]');
    if (a && (recording || RX.test(a.href) || a.hasAttribute('download'))) logNav('link-click', a.href, { downloadAttr: a.hasAttribute('download') });
  }, true);
  const aClick = HTMLAnchorElement.prototype.click;
  HTMLAnchorElement.prototype.click = function () { if (this.href) logNav('a.click()', this.href, { downloadAttr: this.hasAttribute('download') }); return aClick.apply(this, arguments); };
  const wOpen = window.open;
  window.open = function (u) { if (u) logNav('window.open', String(u)); return wOpen.apply(this, arguments); };
  const fSubmit = HTMLFormElement.prototype.submit;
  HTMLFormElement.prototype.submit = function () { logNav('form', this.action || '', { method: String(this.method || 'GET') }); return fSubmit.apply(this, arguments); };
  const cou = URL.createObjectURL;
  URL.createObjectURL = function (o) { if (recording && !inMine) push({ kind: 'createObjectURL', blobType: o && o.type, blobSize: o && o.size }); return cou.apply(this, arguments); };
  try {
    new PerformanceObserver(l => l.getEntries().forEach(en => { learn(en.name, true); noteThumb(en.name); if (recording || RX.test(en.name)) logReq('resource:' + en.initiatorType, 'GET', en.name, en.responseStatus || '-'); }))
      .observe({ type: 'resource', buffered: true });
  } catch (_) {}

  const origFetch = window.fetch;
  window.fetch = async function (input, init) {
    const reqUrl = typeof input === 'string' ? input : (input && (input.url || input.href)) || '';
    learn(reqUrl, false, init || (input && typeof input === 'object' ? input : null));
    noteThumb(reqUrl);
    noteHeaders(init && init.headers, reqUrl);
    if (input && typeof input === 'object') noteHeaders(input.headers, reqUrl);
    const res = await origFetch.apply(this, arguments);
    try {
      const url = typeof input === 'string' ? input : (input && (input.url || input.href)) || '';
      logReq('fetch', (init && init.method) || (input && input.method) || 'GET', url, res.status, { type: res.headers.get('content-type'), disposition: !!res.headers.get('content-disposition') });
      const ct = res.headers.get('content-type') || '', len = +res.headers.get('content-length') || 0;
      if (ct.includes('json') && len < 8e6) res.clone().json().then(j => ingest(j, tagOf(url))).catch(() => {});
    } catch (_) {}
    return res;
  };

  // getAllResponseHeaders lists only headers the page may read, so no "unsafe header" console error on cross-origin XHR.
  function xhrHeader(x, name) {
    try { const m = new RegExp('^' + name + ':\\s*(.*)$', 'im').exec(x.getAllResponseHeaders() || ''); return m ? m[1].trim() : ''; } catch (_) { return ''; }
  }
  const xOpen = XMLHttpRequest.prototype.open;
  const xSetHeader = XMLHttpRequest.prototype.setRequestHeader;
  XMLHttpRequest.prototype.open = function (m, url) {
    this.__oddUrl = String(url);
    this.__oddMethod = m;
    learn(this.__oddUrl);
    noteThumb(this.__oddUrl);
    this.addEventListener('load', () => {
      logReq('xhr', this.__oddMethod, this.__oddUrl, this.status, { type: xhrHeader(this, 'content-type'), disposition: !!xhrHeader(this, 'content-disposition') });
      try {
        const ct = xhrHeader(this, 'content-type') || '';
        if (!ct.includes('json')) return;
        const body = this.responseType === 'json' ? this.response
          : (this.responseType === '' || this.responseType === 'text') ? JSON.parse(this.responseText) : null;
        if (body) ingest(body, tagOf(this.__oddUrl));
      } catch (_) {}
    });
    return xOpen.apply(this, arguments);
  };
  XMLHttpRequest.prototype.setRequestHeader = function (k, v) {
    const lk = String(k).toLowerCase();
    if (lk === 'x-owa-canary') canary = v;
    if (lk === 'authorization' && /^bearer /i.test(String(v))) { authHeader = v; const h = hostOf(this.__oddUrl); if (h) tokensByHost[h] = v; }
    return xSetHeader.apply(this, arguments);
  };

  function getCanary() {
    if (canary) return canary;
    const m = document.cookie.match(/(?:^|;\s*)X-OWA-CANARY=([^;]+)/i);
    return m ? decodeURIComponent(m[1]) : null;
  }

  function attachmentUrl(a) {
    const q = new URLSearchParams();
    q.set('id', a.id);
    if (svcQuery) {
      for (const [k, v] of svcQuery) q.append(k, v);
      if (!svcOwn && !q.has('isDownload')) q.set('isDownload', 'true');   // GUESSED value when not copied from Outlook's own download
    } else { const c = getCanary(); if (c) q.set('X-OWA-CANARY', c); for (const k in svcExtra) q.set(k, svcExtra[k]); }
    return `${svcOrigin || location.origin}${svcPrefix || '/owa'}/service.svc/s/GetFileAttachment?${q}`;
  }

  const safeName = n => n.replace(/[\\/:*?"<>|\r\n]/g, '_');

  // One authenticated request for an attachment's file (retries once on 401: the token may have just refreshed).
  async function requestAttachment(a, signal) {
    const attempt = () => {
      const headers = {};
      const tok = tokenFor(); if (tok) headers['Authorization'] = tok;   // latest token for the attachments host
      const c = getCanary(); if (c) headers['X-OWA-CANARY'] = c;
      const sameOrigin = !svcOrigin || svcOrigin === location.origin;
      const opts = { headers, signal };
      if (ownInit) opts.credentials = ownInit.credentials; else if (sameOrigin) opts.credentials = 'include';
      return origFetch.call(window, attachmentUrl(a), opts);
    };
    let r = await attempt();
    if (r.status === 401) { await new Promise(res => setTimeout(res, 1500)); r = await attempt(); }
    return r;
  }

  async function fetchBlob(a) {
    if (a.rest) return fetchRestBlob(a);
    const r = await requestAttachment(a);
    const type = r.headers.get('content-type') || '';
    if (!r.ok || type.includes('text/html')) {
      let body = ''; try { body = (await r.text()).slice(0, 300); } catch (_) {}
      const wa = (r.headers.get('www-authenticate') || '').slice(0, 200).replace(/[A-Za-z0-9+\/=_%-]{24,}/g, '<id>');
      log('download failed', r.status, type, body, wa);
      if (failures.length < 20) failures.push({ status: r.status, type, body: body.replace(/[A-Za-z0-9+\/=_%-]{24,}/g, '<id>'), wwwAuthenticate: wa, triedAuth: !!tokenFor(), tokenFromAttachmentsHost: !!(svcOrigin && tokensByHost[hostOf(svcOrigin)]), triedCanary: !!getCanary() });
      throw new Error(`HTTP ${r.status}`);
    }
    return r.blob();
  }


  // ---- REST discovery: ask Outlook's own mail API for the selected conversation (exact dates, senders, all file types) ----
  const restState = { key: null, groups: null, mail: null, at: 0, busy: false, failAt: 0, steps: [], summary: null };
  const restTok = () => tokensByHost[location.host] || null;
  const ready = a => (a.rest ? !!restTok() : learned());
  const convKey = () => { const m = location.pathname.match(/\/id\/([^/?#]+)/); if (!m) return null; try { return decodeURIComponent(m[1]); } catch (_) { return m[1]; } };
  async function restGet(path, step, raw, extraPrefer) {
    const r = await origFetch.call(window, location.origin + '/api/v2.0' + path, { headers: { Authorization: restTok(), Accept: raw ? '*/*' : 'application/json', Prefer: 'IdType="ImmutableId"' + (extraPrefer ? ', ' + extraPrefer : '') } });
    if (step) restState.steps.push({ step, status: r.status });
    return r;
  }
  const pad2 = n => String(n).padStart(2, '0');
  const fmtDate = iso => { const d = new Date(iso); if (isNaN(d)) return ''; return ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][d.getDay()] + ' ' + d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()) + ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes()); };
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const fmtDisp = iso => { const d = new Date(iso); if (isNaN(d)) return ''; return ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][d.getDay()] + ' ' + pad2(d.getDate()) + '-' + MON[d.getMonth()] + '-' + pad2(d.getFullYear() % 100) + ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes()); };   // Sat 12-Dec-26 16:50
  async function refreshRest() {
    const key = convKey();
    if (!key || !restTok() || restState.busy) return;
    const now = Date.now();
    if (restState.key === key && restState.groups && now - restState.at < 60000) return;
    if (restState.key === key && !restState.groups && now - restState.failAt < 20000) return;
    restState.busy = true; restState.steps = [];
    try {
      const sel = '$select=Id,ConversationId,From,ToRecipients,CcRecipients,Subject,ReceivedDateTime,HasAttachments';
      let msgs = [];
      const byConv = async cid => { const r = await restGet(`/me/messages?$filter=${encodeURIComponent("ConversationId eq '" + cid.replace(/'/g, "''") + "'")}&${sel}&$top=100`, 'list-by-conversation'); if (!r.ok) return []; return (await r.json()).value || []; };
      msgs = await byConv(key);
      if (!msgs.length) {
        const r = await restGet(`/me/messages/${encodeURIComponent(key)}?${sel}`, 'get-message');
        if (r.ok) { const m = await r.json(); msgs = m.ConversationId ? await byConv(m.ConversationId) : []; if (!msgs.length) msgs = [m]; }
      }
      const groups = [], mail = [];
      const person = p => { const e = (p && p.EmailAddress) || {}; return { name: e.Name || '', addr: e.Address || '' }; };
      for (const m of msgs) {
        let items = [];
        if (m.HasAttachments) {
          const r = await restGet(`/me/messages/${encodeURIComponent(m.Id)}/attachments?$select=Id,Name,ContentType,Size,IsInline&$top=100`, 'attachments');
          if (r.ok) items = ((await r.json()).value || []).filter(x => !x.IsInline && x.Name).map(x => ({ id: 'rest:' + m.Id + ':' + x.Id, name: x.Name, contentType: x.ContentType || '', size: x.Size || 0, rest: { mid: m.Id, aid: x.Id } }));
        }
        const sender = ((m.From && m.From.EmailAddress && (m.From.EmailAddress.Name || m.From.EmailAddress.Address)) || '').slice(0, 60);
        const dateText = fmtDate(m.ReceivedDateTime);
        mail.push({ id: m.Id, iso: m.ReceivedDateTime, t: Date.parse(m.ReceivedDateTime) || 0, dateText, dateDisp: fmtDisp(m.ReceivedDateTime), from: person(m.From), to: (m.ToRecipients || []).map(person), cc: (m.CcRecipients || []).map(person), subject: m.Subject || '(no subject)', attCount: items.length });
        if (items.length) groups.push({ mid: m.Id, dateText, sender, label: (dateText || 'Date not detected') + (sender ? ' · ' + sender : ''), items, t: Date.parse(m.ReceivedDateTime) || 0 });
      }
      { const seenM = new Set(); const u = mail.filter(x => { const sig = x.from.addr + '|' + x.iso + '|' + x.subject; if (seenM.has(sig)) return false; seenM.add(sig); return true; }); mail.length = 0; mail.push(...u); }
      // The same message can sit in Inbox and Sent Items (e.g. mail to yourself): keep one copy per sender+time+file set.
      const seen = new Set();
      const uniq = groups.filter(g => { const sig = g.sender + '|' + g.dateText + '|' + g.items.map(i => i.name + ':' + i.size).sort().join(','); if (seen.has(sig)) return false; seen.add(sig); return true; });
      groups.length = 0; groups.push(...uniq);
      restState.key = key; restState.at = Date.now();
      restState.groups = groups; restState.mail = mail;
      restState.summary = { messages: msgs.length, groupsWithFiles: groups.length, files: groups.reduce((n, g) => n + g.items.length, 0) };
      if (!msgs.length) { restState.groups = null; restState.mail = null; restState.failAt = Date.now(); }
    } catch (e) {
      restState.key = key; restState.groups = null; restState.mail = null; restState.failAt = Date.now(); restState.steps.push({ step: 'error', status: String(e && e.message || e).slice(0, 80) });
    } finally { restState.busy = false; schedule(); }
  }
  async function fetchRestBlob(a) {
    const path = `/me/messages/${encodeURIComponent(a.rest.mid)}/attachments/${encodeURIComponent(a.rest.aid)}/$value`;
    let r = await restGet(path, null, true);
    if (r.status === 401) { await new Promise(res => setTimeout(res, 1500)); r = await restGet(path, null, true); }
    if (!r.ok) throw new Error('HTTP ' + r.status);
    return r.blob();
  }

  // ---- discover attachments (PDFs etc.) from the thumbnails Outlook requests for every card on screen ----
  // Outlook asks for GetAttachmentThumbnail?id=… for each attachment card it renders. We ask the same server for
  // that attachment's headers only (name/type/size), then abort before the body downloads.
  const probed = new Set(), probeQueue = [], probeStats = { ok: 0, failed: 0, noName: 0, lastStatus: null };
  let probing = 0;
  function filenameFrom(cd) {
    if (!cd) return '';
    let m = cd.match(/filename\*\s*=\s*([^']*)'[^']*'([^;]+)/i);
    if (m) { try { return decodeURIComponent(m[2].trim().replace(/^"|"$/g, '')); } catch (_) {} }
    m = cd.match(/filename\s*=\s*"([^"]+)"/i) || cd.match(/filename\s*=\s*([^;]+)/i);
    return m ? m[1].trim() : '';
  }
  function noteThumb(url) {
    try {
      const u = new URL(url, location.href);
      if (!/GetAttachmentThumbnail/i.test(u.pathname)) return;
      const id = u.searchParams.get('id');
      if (id) { seenAt.set(id, Date.now()); schedule(); }
      if (!id || known.has(id) || probed.has(id)) return;
      probed.add(id); probeQueue.push(id); setTimeout(pump, 150);   // let the request's own token headers be captured first
    } catch (_) {}
  }
  function pump() { while (probing < 3 && probeQueue.length) { const id = probeQueue.shift(); probing++; probeOne(id).finally(() => { probing--; pump(); }); } }
  async function probeOne(id) {
    if (!learned()) { probed.delete(id); return; }
    const ctl = new AbortController();
    try {
      const r = await requestAttachment({ id }, ctl.signal);
      probeStats.lastStatus = r.status;
      if (!r.ok) throw new Error('HTTP ' + r.status);
      const name = filenameFrom(r.headers.get('content-disposition'));
      const a = { id, name, contentType: (r.headers.get('content-type') || '').split(';')[0], size: +r.headers.get('content-length') || 0 };
      ctl.abort();                                              // we only wanted the headers
      if (!name) { probeStats.noName++; return; }
      known.set(id, { ...a, t: Date.now() }); probeStats.ok++;
      harvest['thumbnail-probe'] = (harvest['thumbnail-probe'] || 0) + 1;
      log('attachment discovered', name);
      schedule();
    } catch (e) {
      probeStats.failed++; log('probe failed', String(e));
      setTimeout(() => probed.delete(id), 30000);               // allow one later retry
    }
  }

  // dragstart must be synchronous, so the bytes are fetched ahead (on hover).
  const failedAt = new Map();
  function prefetch(a, quiet) {
    if (blobs.has(a.id)) return;
    if (!ready(a)) { if (quiet) return; if (statusEl) { statusEl.style.color = '#c25e00'; statusEl.textContent = HINT; } return; }
    if (Date.now() - (failedAt.get(a.id) || 0) < 30000) return;   // don't hammer the server after a failure
    blobs.set(a.id, null);
    fetchBlob(a).then(b => { inMine = true; try { blobs.set(a.id, URL.createObjectURL(b)); } finally { inMine = false; } log('ready', a.name); schedule(); })
      .catch(err => { blobs.delete(a.id); failedAt.set(a.id, Date.now()); log('prefetch failed', a.name, err.message);
        if (statusEl && !quiet) { statusEl.style.color = '#a4262c'; statusEl.textContent = `Could not fetch "${a.name}" (${err.message}).`; } });
  }

  function startDrag(e, a) {
    const url = blobs.get(a.id);
    if (!url) {                       // never hand Chrome a direct URL: a failed one would be saved as a broken file
      e.preventDefault();
      if (statusEl) { statusEl.style.color = '#c25e00'; statusEl.textContent = ready(a) ? 'File not ready yet: hover the row for a second, then drag.' : HINT; }
      log('drag cancelled (not prefetched)', a.name);
      return;
    }
    const mime = a.contentType || 'application/octet-stream';
    e.dataTransfer.effectAllowed = 'copy';
    // Chromium-only: "mime:filename:url". Colons in filename are replaced.
    e.dataTransfer.setData('DownloadURL', `${mime}:${safeName(a.name)}:${url}`);
    log('drag start', a.name, '(prefetched blob)');
  }

  // ---------- 2. panel ----------

  let tipEl, tglRef, host, root, listEl, statusEl, pill, open = false, timer = null;
  let bodyEl, noteMsg = '', hlMailId = null, hlGroupKey = null, selFile = null, mailWrap, mailBody, mailMsg, btnOne, btnAll, selId = null, selKey = null;

  function build() {
    host = document.createElement('div');
    host.style.cssText = 'position:fixed;right:24px;bottom:24px;z-index:2147483647;';
    root = host.attachShadow({ mode: 'open' });
    const h = (tag, props = {}, ...kids) => { const e = document.createElement(tag); Object.assign(e, props); kids.forEach(k => e.append(k)); return e; };
    root.append(h('style', { textContent: `
        *{box-sizing:border-box;font:13px "Segoe UI",system-ui,sans-serif;font-weight:400}
        button{cursor:pointer;color:#000;background:#fff2a8;border:1px solid #000;border-radius:4px;padding:3px 9px;font-size:12px;line-height:1.3;white-space:nowrap}
        button:hover:not(:disabled){background:#ffdcb8}
        button:disabled{opacity:.45;cursor:default}
        .pill{border:2px solid #000;border-radius:16px;padding:6px 12px;font-size:11px;box-shadow:0 2px 8px #0007}
        .card{position:relative;display:flex;flex-direction:column;min-width:340px;width:max-content;max-width:calc(100vw - 48px);max-height:calc(100vh - 48px);background:#fff;color:#222;border-radius:8px;box-shadow:0 4px 18px #0005;overflow:hidden}
        .grip{position:absolute;left:3px;top:3px;width:14px;height:14px;cursor:nwse-resize;z-index:3;border-top:3px solid #000;border-left:3px solid #000;border-radius:6px 0 0 0;opacity:.55}
        .grip:hover{opacity:1}
        .hd{flex:none;display:flex;justify-content:space-between;align-items:center;padding:8px 10px 8px 22px;background:#fff2a8;color:#000;font-size:16px}
        .hd b{font-weight:400}
        .hd .x{background:none;border:0;font-size:30px;line-height:1;padding:0 10px;border-radius:4px}
        .body{flex:1;min-height:0;overflow:auto}
        .mail{padding:8px 8px 0}
        .mtw{max-height:200px;overflow:auto;border:1px solid #ddd;border-radius:5px}
        table{border-collapse:collapse;width:100%}
        th{position:sticky;top:0;background:#fff2a8;color:#000;font-size:11px;text-align:left;padding:5px 8px;white-space:nowrap}
        td{font-size:11px;padding:4px 8px;white-space:nowrap;border-top:1px solid #eee;max-width:220px;overflow:hidden;text-overflow:ellipsis}
        td.n,th.n{text-align:right}
        .cp{margin-left:6px;padding:0 6px;font:inherit;font-size:10px;line-height:15px;border:1px solid #bbb;border-radius:4px;background:#fff;color:#000;cursor:pointer}
        .cp:hover{background:#ffdcb8;border-color:#e0a060}
        tbody tr{cursor:pointer}
        tbody tr:hover{background:#ffdcb8}
        tbody tr.sel,tbody tr.sel:hover{background:#ffc58a}
        tbody tr.hl,tbody tr.hl:hover{background:#ffdcb8}
        .bar{display:flex;flex-wrap:nowrap;gap:6px;padding:8px 0;overflow-x:auto}
        .mmsg{color:#666;font-size:11px;padding:4px 2px}
        h4{margin:4px 14px 0;font-size:12px;font-weight:400}
        ul{list-style:none;margin:0;padding:6px;max-height:300px;overflow:auto}
        li{padding:4px 8px;border-radius:5px;cursor:grab;display:flex;gap:6px;align-items:flex-start;user-select:none}
        li:hover{background:#ffdcb8}
        li.sel,li.sel:hover{background:#ffc58a}
        li.hl,li.hl:hover,li.sep.hl:hover{background:#ffdcb8}
        li.sep.hl{background:#ffdcb8}
        li span{flex:1;white-space:nowrap;font-size:11px;line-height:1.3}
        li small{color:#444;font-size:10px;white-space:nowrap;margin-top:1px}
        li.sep{cursor:default;align-items:center;gap:6px;padding:8px 2px 2px;color:#000}
        li.sep:hover{background:none}
        li.sep .line{flex:1;height:1px;background:#e3d68a;min-width:8px}
        li.sep span{flex:none;white-space:nowrap;text-align:center;font-size:10px;line-height:1.25}
        li.sep button{flex:none;font-size:10px;padding:1px 7px}
        .ft{padding:4px 8px 6px;border-top:1px solid #ddd;display:flex;flex-direction:column;align-items:flex-start;gap:4px}
        .ft .row{display:flex;gap:6px;flex-wrap:wrap}
        .ft .more{background:none;border:0;font-size:16px;line-height:1;padding:0 8px}
        .ft .more:hover{background:#ffdcb8}
        .st{padding:0 10px 8px;color:#a4262c;font-size:12px}
        .tip{padding:4px 12px;color:#555;font-size:12px}
      ` }));
    pill = h('button', { className: 'pill' });
    listEl = h('ul');
    statusEl = h('div', { className: 'st' });
    const closeBtn = h('button', { className: 'x', title: 'Close', textContent: '×' });
    const allBtn = h('button', { className: 'all', textContent: 'Save all (sub-folder per message)' });
    const toggleBtn = h('button', { className: 'all', textContent: 'Show all loaded files' });
    toggleBtn.onclick = () => { showAll = !showAll; render(); };
    tglRef = toggleBtn;
    const diagBtn = h('button', { className: 'all', textContent: 'Copy diagnostics' });
    const recBtn = h('button', { className: 'all', textContent: 'Record Outlook download (90s)' });
    mailBody = h('tbody');
    mailMsg = h('div', { className: 'mmsg' });
    mailWrap = h('div', { className: 'mtw' }, h('table', {}, h('thead', {}, h('tr', {}, ...[['Date & time', ''], ['From', ''], ['To', ''], ['Email subject', ''], ['Attachments', 'n'], ['Days since today', 'n']].map(([t, c]) => h('th', { textContent: t, className: c })))), mailBody));
    btnOne = h('button', { textContent: 'Download selected email (PDF)' });
    btnAll = h('button', { textContent: 'Download whole conversation (PDF)' });
    btnOne.onclick = () => downloadPdf(false);
    btnAll.onclick = () => downloadPdf(true);
    const moreBox = h('div', { className: 'row' }, diagBtn, recBtn);
    moreBox.style.display = 'none';
    const moreBtn = h('button', { className: 'more', title: 'More tools (diagnostics)', textContent: '\u25BE' });
    moreBtn.onclick = () => { const o = moreBox.style.display === 'none'; moreBox.style.display = o ? '' : 'none'; moreBtn.textContent = o ? '\u25B4' : '\u25BE'; };
    const grip = h('div', { className: 'grip', title: 'Drag to resize' });
    const card = h('div', { className: 'card' }, grip,
      h('div', { className: 'hd' }, h('b', { textContent: 'Outlook Mail Tools  v' + VERSION + ' by Puneet Narayan' }), closeBtn),
      (bodyEl = h('div', { className: 'body' },
        h('div', { className: 'mail' }, mailWrap, mailMsg, h('div', { className: 'bar' }, btnOne, btnAll, allBtn, toggleBtn)),
        h('h4', { textContent: 'Attachments' }),
        (tipEl = h('div', { className: 'tip', textContent: 'Drag a file into an open File Explorer window.' })),
        listEl,
        h('div', { className: 'ft' }, moreBtn, moreBox),
        statusEl)));
    // resizable: the panel is anchored bottom-right, so the top-left grip grows it up and to the left
    const SKEY = 'odd.size';
    const applySize = (w, hgt) => {
      w = Math.max(340, Math.min(w, innerWidth - 48)); hgt = Math.max(220, Math.min(hgt, innerHeight - 48));
      card.style.width = w + 'px'; card.style.height = hgt + 'px';
      mailWrap.style.maxHeight = Math.max(80, Math.round(hgt * 0.38)) + 'px';
      listEl.style.maxHeight = Math.max(80, Math.round(hgt * 0.3)) + 'px';
      return [w, hgt];
    };
    try { const sv = JSON.parse(localStorage.getItem(SKEY) || 'null'); if (sv && sv.w && sv.h) applySize(sv.w, sv.h); } catch (_) {}
    grip.addEventListener('pointerdown', e => {
      e.preventDefault(); grip.setPointerCapture(e.pointerId);
      const r = card.getBoundingClientRect(), x0 = e.clientX, y0 = e.clientY;
      const mv = ev => applySize(r.width + (x0 - ev.clientX), r.height + (y0 - ev.clientY));
      const up = ev => { grip.removeEventListener('pointermove', mv); grip.removeEventListener('pointerup', up);
        const [w, hgt] = mv(ev); try { localStorage.setItem(SKEY, JSON.stringify({ w, h: hgt })); } catch (_) {} };
      grip.addEventListener('pointermove', mv); grip.addEventListener('pointerup', up);
    });
    card.style.display = 'none';
    root.append(pill, card);
    const toggle = v => { open = v; if (v) renderMail(); card.style.display = v ? '' : 'none'; pill.style.display = v ? 'none' : ''; };
    pill.onclick = () => toggle(true);
    closeBtn.onclick = () => toggle(false);
    allBtn.onclick = () => saveAll(buildGroups().groups);
    recBtn.onclick = () => {
      recording = true; requests.length = 0;
      statusEl.style.color = '#c25e00';
      statusEl.textContent = 'Recording for 90s: now use Outlook\'s own Download on one attachment, then click Copy diagnostics.';
      setTimeout(() => { recording = false; }, 90000);
    };
    diagBtn.onclick = async () => {
      const text = JSON.stringify({ version: VERSION, hasToken: !!authHeader, hasCanary: !!getCanary(), hasMailboxPath: learned(), ownTemplate: svcOwn, known: known.size, probe: probeStats, onScreen: buildGroups().total, groups: buildGroups().groups.map(g => ({ dateDetected: !!g.dateText, senderDetected: !!g.sender, files: g.items.length })), dateLikeTexts: buildGroups().pieces.filter(x => !x.attr && x.v.length < 40 && /\d{1,2}:\d{2}/.test(x.v)).slice(0, 8).map(x => x.v), datePieces: buildGroups().pieces.filter(x => x.v.length < 70 && /\d{4}-\d{2}-\d{2}|\d{1,2}\/\d{1,2}\/\d{2,4}/.test(x.v)).slice(0, 8).map(x => (x.attr ? '[attr] ' : '') + x.v), source: buildGroups().source, rest: { tokenForPageHost: !!restTok(), urlIdPresent: !!convKey(), steps: restState.steps, summary: restState.summary },  harvest, unparsedShapes: [...shapeNotes], tokenHosts: Object.keys(tokensByHost), learnedHost: svcOrigin ? new URL(svcOrigin).host : null, pageHost: location.host, ownCredentials: ownInit && ownInit.credentials, learnErrors, learnedParams: svcQuery ? svcQuery.map(([k, v]) => k + (v ? '=<set>' : '=<empty>')) : null, extraParams: Object.keys(svcExtra), requests, failures }, null, 2);
      try { await navigator.clipboard.writeText(text); statusEl.style.color = '#107c10'; statusEl.textContent = 'Diagnostics copied. Paste them into the chat.'; }
      catch (_) { const t = document.createElement('textarea'); t.value = text; t.style.cssText = 'width:100%;height:120px'; card.append(t); t.select(); statusEl.textContent = 'Select all in the box below and copy it.'; }
    };
    document.documentElement.appendChild(host);
    toggle(false);
  }

  // Everything Outlook currently shows (text + labels), in document order, excluding our own panel.
  const norm = t => t.toLowerCase().replace(/\s+/g, ' ');
  const DATE_RES = [
    /^(?:(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*,?\s+)?\d{4}-\d{2}-\d{2}[ t]+\d{1,2}:\d{2}(?::\d{2})?(?:\s?[ap]m)?$/i,
    /^(?:(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*,?\s+)?\d{1,2}\/\d{1,2}\/\d{2,4},?\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s?[ap]m)?$/i,
    /^(?:(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*,?\s+)?\d{1,2}\s+[a-z]{3,9}\.?\s+\d{4},?\s+\d{1,2}:\d{2}(?:\s?[ap]m)?$/i,
  ];
  const clean = t => t.replace(/[\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g, '').replace(/[\u00A0\u202F]/g, ' ').trim();
  const ISO_DT = /\d{4}-\d{2}-\d{2}[ t]+\d{1,2}:\d{2}/i;
  const isDateText = v => (v.length < 45 && DATE_RES.some(re => re.test(v))) || (v.length < 70 && ISO_DT.test(v) && !/repl|forward|sent|received|edit|modif|draft/i.test(v));
  function scanPieces() {
    const pieces = [];
    if (!document.body) return pieces;
    const w = document.createTreeWalker(document.body, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT,
      { acceptNode: n => {
        if (n === host) return NodeFilter.FILTER_REJECT;
        if (n.nodeType === 1) { try { if (getComputedStyle(n).display === 'none') return NodeFilter.FILTER_REJECT; } catch (_) {} }   // hidden (e.g. previous conversation kept by Outlook)
        return NodeFilter.FILTER_ACCEPT;
      } });
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      if (n.nodeType === 3) { const v = clean(n.nodeValue); if (v) pieces.push({ n, v, nv: norm(v) }); }
      else for (const k of ['aria-label', 'title']) { const v = clean(n.getAttribute(k) || ''); if (v) pieces.push({ n, v, nv: norm(v), attr: true }); }
    }
    return pieces;
  }
  // Whole-name match: "1.docx" must not match inside "11.docx" or "a-1.docx".
  const reCache = new Map();
  function nameIn(hay, name) {
    let re = reCache.get(name);
    if (!re) { re = new RegExp('(?<![\\w.\\-])' + norm(name).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?![\\w\\-]|\\.\\w)'); reCache.set(name, re); }
    return re.test(hay);
  }
  // Attachments of the message(s) on screen. When several files share a name (e.g. "1.docx" in two emails),
  // prefer those whose card Outlook rendered since the email changed.
  function pickVisible(hay) {
    const all = [...known.values()];
    if (showAll) return all;
    const byName = all.filter(a => nameIn(hay, a.name));
    const groups = new Map();
    byName.forEach(a => { const k = a.name.toLowerCase(); (groups.get(k) || groups.set(k, []).get(k)).push(a); });
    const out = [];
    for (const g of groups.values()) {
      if (g.length > 1) { const fresh = g.filter(a => (seenAt.get(a.id) || 0) >= epoch - 500); out.push(...(fresh.length ? fresh : g)); }
      else out.push(g[0]);
    }
    return out;
  }
  // The sender name sitting in the same header as a message's timestamp (heuristic).
  function senderFor(dateNode) {
    let el = dateNode.parentElement;
    for (let i = 0; i < 8 && el; i++, el = el.parentElement) {
      const t = el.textContent || '';
      if (t.length > 4000) break;
      if (!/(?:to|cc|from)\s*:/i.test(t)) continue;
      const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
      for (let n = w.nextNode(); n; n = w.nextNode()) {
        const v = n.nodeValue.trim();
        if (v.length < 3 || isDateText(v) || /^(to|cc|bcc|from)\s*:?$/i.test(v) || /^[A-Z]{1,3}$/.test(v) || /^[\W\d]+$/.test(v)) continue;
        return v.slice(0, 60);
      }
      break;
    }
    return '';
  }
  // Group the on-screen attachments by the message they belong to, in the order Outlook shows them.
  // A file belongs to the nearest timestamp that precedes it on the page (the message header).
  function buildGroups() {
    const pieces = scanPieces();
    if (!showAll && restState.groups && restState.key === convKey()) {
      const gs = restState.groups.slice().sort((x, y) => x.t - y.t);
      const dts = pieces.filter(p => !p.attr && isDateText(p.v)).map(p => Date.parse(p.v.replace(/^[a-z]+,?\s+/i, '').replace(' ', 'T'))).filter(t => !isNaN(t));
      const asc = dts.length >= 2 && dts[0] < dts[dts.length - 1];
      if (!asc) gs.reverse();
      return { groups: gs, total: gs.reduce((n, g) => n + g.items.length, 0), pieces, source: 'rest' };
    }
    const hay = norm(pieces.map(x => x.v).join('\n'));
    const list = pickVisible(hay);
    const byName = new Map();
    list.forEach(a => { const k = a.name.toLowerCase(); (byName.get(k) || byName.set(k, []).get(k)).push(a); });
    byName.forEach(arr => arr.sort((x, y) => (seenAt.get(x.id) || 0) - (seenAt.get(y.id) || 0)));
    const el = pc => (pc.n.nodeType === 3 ? pc.n.parentElement : pc.n);
    const near = (a, b) => { for (let i = 0, x = a; i < 5 && x; i++, x = x.parentElement) if (x.contains(b)) return true; return false; };
    const occ = new Map(); let cur = null, seq = 0;
    for (const pc of pieces) {
      if (isDateText(pc.v)) { cur = pc; continue; }
      if (pc.v.length > 300) continue;
      for (const [k, arr] of byName) {
        if (!pc.nv.includes(k) || !nameIn(pc.nv, arr[0].name)) continue;
        const o = occ.get(k) || occ.set(k, []).get(k), last = o[o.length - 1], e = el(pc);
        if (last && last.date === cur && (near(last.el, e) || near(e, last.el))) continue;   // label + text of the same card
        o.push({ date: cur, el: e, seq: seq++ });
      }
    }
    const asg = [];
    for (const [k, arr] of byName) {
      const o = occ.get(k) || [];
      o.forEach((x, i) => asg.push({ seq: x.seq, date: x.date, a: arr[Math.min(i, arr.length - 1)] }));
      for (let i = o.length; i < arr.length; i++) asg.push({ seq: Infinity, date: null, a: arr[i] });
    }
    asg.sort((x, y) => x.seq - y.seq);
    const map = new Map(), order = []; let unknown = null, total = 0;
    for (const x of asg) {
      let g;
      if (x.date) {
        g = map.get(x.date);
        if (!g) { const sender = senderFor(x.date.n); g = { dateText: x.date.v, sender, label: x.date.v + (sender ? ' · ' + sender : ''), items: [] }; map.set(x.date, g); order.push(g); }
      } else { g = unknown || (unknown = { dateText: '', sender: '', label: 'Date not detected', items: [] }); }
      if (!g.items.some(i => i.id === x.a.id)) { g.items.push(x.a); total++; }
    }
    if (unknown) order.push(unknown);
    return { groups: order, total, pieces, source: 'page' };
  }

  function render() {
    timer = null;
    try { renderInner(); } catch (e) { console.error('[ODD] render failed', e); }
  }
  function renderInner() {
    if (!host) build();
    renderMail();
    const { groups, total, source } = buildGroups();
    tipEl.textContent = 'Drag a file into an open File Explorer window. Source: ' + (source === 'rest' ? 'Outlook mail service' : 'page scan');
    tglRef.textContent = showAll ? `Showing all loaded files (${known.size}). Click to show only this email` : `Show all loaded files (${known.size})`;
    pill.textContent = total ? `📎 ${total} attachment${total === 1 ? '' : 's'} – drag me` : '📎 Attachments: none detected';
    const keepScroll = listEl.scrollTop;
    listEl.textContent = '';
    let preloaded = 0;
    if (!total) { const e = document.createElement('li'); e.style.cssText = 'cursor:default;color:#666;font-size:11px'; e.textContent = known.size ? 'No attachments from the selected email are on screen. Use "Show all loaded files" if you expect some.' : 'No attachments seen yet. If this email has attachments, press Ctrl+Shift+R once so Outlook reloads them.'; listEl.appendChild(e); }
    for (const g of groups) {
      const sep = document.createElement('li');
      sep.className = 'sep' + (hlGroupKey && hlGroupKey === groupKey(g) ? ' hl' : '');
      const gHl = !!(hlGroupKey && hlGroupKey === groupKey(g));
      const l1 = document.createElement('div'), l2 = document.createElement('div'), lab = document.createElement('span'), sv = document.createElement('button');
      l1.className = l2.className = 'line';
      lab.textContent = g.label; lab.title = g.label;
      sv.textContent = 'Save'; sv.title = 'Save only these files into a new From_To_date folder…';
      sv.addEventListener('click', () => saveOne(g));
      sep.append(l1, lab, sv, l2);
      listEl.appendChild(sep);
      for (const a of g.items) {
        const li = document.createElement('li');
        li.draggable = true;
        li.className = (selFile === a.id ? 'sel' : '') + (gHl ? ' hl' : '');
        const span = document.createElement('span');
        span.textContent = a.name;
        span.title = a.name;
        const ic = document.createElement('i');
        ic.textContent = blobs.get(a.id) ? '✅' : '⏳'; ic.title = blobs.get(a.id) ? 'Ready to drag' : 'Loading… wait for the tick before dragging'; ic.style.cssText = 'font-style:normal;font-size:11px;flex:none';
        li.append(ic, span);
        if (a.size) {
          const sm = document.createElement('small');
          sm.textContent = a.size > 1048576 ? (a.size / 1048576).toFixed(1) + ' MB' : Math.ceil(a.size / 1024) + ' KB';
          li.append(sm);
        }
        li.addEventListener('click', () => selectFile(a, g));
        li.addEventListener('mouseenter', () => prefetch(a));
        if (a.size <= 15 * 1048576 && (++preloaded) <= 15) prefetch(a, true);   // preload so a drag never has to wait
        li.addEventListener('dragstart', e => startDrag(e, a));
        listEl.appendChild(li);
      }
    }
    listEl.scrollTop = keepScroll;
  }
  // ---------- 2b. email table + PDF export ----------

  const daysSince = t => { const a = new Date(t), n = new Date(); return Math.round((new Date(n.getFullYear(), n.getMonth(), n.getDate()) - new Date(a.getFullYear(), a.getMonth(), a.getDate())) / 864e5); };
  const personShort = p => p.name || p.addr || '';
  const personFull = p => (p.name && p.addr && p.name !== p.addr ? `${p.name} <${p.addr}>` : (p.name || p.addr || ''));
  const currentMail = () => (restState.mail && restState.key === convKey() ? restState.mail.slice().sort((a, b) => b.t - a.t) : null);   // newest first

  function renderMail() {
    if (!mailBody) return;
    const mail = currentMail();
    if (selKey !== restState.key) { selKey = restState.key; selId = null; }       // another conversation opened: reset selection
    if (mail && mail.length && !mail.some(m => m.id === selId)) selId = mail[0].id;  // default: newest message
    const top = mailWrap.scrollTop;
    mailBody.textContent = '';
    mailMsg.textContent = '';
    if (!mail || !mail.length) {
      mailMsg.textContent = convKey() ? 'Loading emails of this conversation… (if this stays, click once on the email in Outlook)' : 'Open an email conversation in Outlook to see its messages here.';
    } else {
      for (const m of mail) {
        const tr = document.createElement('tr');
        tr.className = (m.id === selId ? 'sel' : '') + (m.id === hlMailId ? ' hl' : '');
        const cells = [[m.dateDisp || ''], [personShort(m.from), personFull(m.from)], [m.to.map(personShort).join('; '), m.to.map(personFull).join('; ')], [m.subject], [String(m.attCount), '', 'n'], [String(daysSince(m.t)), '', 'n']];
        for (const [txt, title, cls] of cells) { const td = document.createElement('td'); td.textContent = txt; td.title = title || txt; if (cls) td.className = cls; tr.appendChild(td); }
        const sub = tr.children[3], cp = document.createElement('button');
        cp.className = 'cp'; cp.textContent = 'Copy'; cp.title = 'Copy the subject';
        cp.addEventListener('click', async e => {
          e.stopPropagation();
          try { await navigator.clipboard.writeText(m.subject); }
          catch (_) { const ta = document.createElement('textarea'); ta.value = m.subject; document.body.appendChild(ta); ta.select(); try { document.execCommand('copy'); } catch (__) {} ta.remove(); }
          cp.textContent = 'Copied'; setTimeout(() => { cp.textContent = 'Copy'; }, 1200);
        });
        sub.appendChild(cp);
        tr.addEventListener('click', () => selectMail(m));
        mailBody.appendChild(tr);
      }
    }
    mailWrap.scrollTop = top;
    if (mail && mail.length) mailMsg.textContent = noteMsg;
    if (btnOne) { btnOne.disabled = !(mail && mail.length); btnAll.disabled = !(mail && mail.length); }
  }

  // Bring the clicked email into view in Outlook's reading pane, positioned at the top third.
  // Outlook only renders the messages near the scroll position, so if the header is not on the page the pane is
  // scrolled step by step (towards where that date should be) until it appears.
  let goToken = 0;
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const visibleEl = p => { const e = p.n.nodeType === 3 ? p.n.parentElement : p.n; return e && e.getClientRects().length ? e : null; };
  function scrollParent(el) {
    for (let x = el && el.parentElement; x && x !== document.body; x = x.parentElement) {
      try { const o = getComputedStyle(x).overflowY; if (/(auto|scroll)/.test(o) && x.scrollHeight > x.clientHeight + 5) return x; } catch (_) {}
    }
    return null;
  }
  const headerTime = v => Date.parse(v.replace(/^[a-z]+,?\s+/i, '').replace(/\s+/, 'T'));
  // Outlook's message LIST (left) also carries the same date text; only the reading pane is wanted.
  const LISTROLE = '[role="listbox"],[role="option"],[role="grid"],[role="treegrid"],[role="gridcell"]';
  const inList = el => !!(el.closest && el.closest(LISTROLE));
  function renderedHeaders() {
    const all = [];
    for (const p of scanPieces()) {
      if (!p.attr || !DATE_RES[0].test(p.v)) continue;
      const el = visibleEl(p), t = headerTime(p.v);
      if (el && !isNaN(t) && !inList(el)) all.push({ el, t, y: el.getBoundingClientRect().top, cont: scrollParent(el) });
    }
    // several scrolling areas may carry dates: the reading pane is the widest one
    let best = null;
    for (const h of all) if (h.cont && (!best || h.cont.clientWidth > best.clientWidth)) best = h.cont;
    return { cont: best, headers: best ? all.filter(h => h.cont === best) : all };
  }
  // ---- cross-linking: email row <-> its attachments ----
  const groupKey = g => (g.mid || '') + '|' + g.dateText + '|' + g.sender;
  const groupOfMail = (m, groups) => groups.find(g => g.mid && g.mid === m.id) || groups.find(g => g.dateText && g.dateText === m.dateText && g.sender === personShort(m.from).slice(0, 60));
  const mailOfGroup = (g, mail) => mail.find(m => g.mid && m.id === g.mid) || mail.find(m => g.dateText && m.dateText === g.dateText && g.sender === personShort(m.from).slice(0, 60));
  // scroll `el` to the top of its scrolling container `cont` (below a sticky header of height `off`)
  function toTop(cont, el, off) {
    if (!cont || !el) return;
    cont.scrollTo({ top: cont.scrollTop + (el.getBoundingClientRect().top - cont.getBoundingClientRect().top) - (off || 0), behavior: 'auto' });
    el.scrollIntoView({ block: 'nearest' });     // also reveal it inside the panel if the panel itself is scrolled
  }
  function selectMail(m) {
    selId = m.id; selFile = null; hlMailId = null; noteMsg = '';
    const g = groupOfMail(m, buildGroups().groups);
    hlGroupKey = g ? groupKey(g) : null;
    if (!g) noteMsg = 'This email has no attachments.';
    render();
    if (g) toTop(listEl, listEl.querySelector('li.sep.hl'), 0);
    goToMail(m);
  }
  function selectFile(a, g) {
    selFile = a.id; hlGroupKey = null; noteMsg = '';
    const mail = currentMail() || [];
    const m = mailOfGroup(g, mail);
    hlMailId = m ? m.id : null;
    render();
    const tr = mailBody.querySelector('tr.hl');
    if (tr) { statusEl.textContent = ''; toTop(mailWrap, tr, (mailWrap.querySelector('thead') || {}).offsetHeight || 0); }
    if (m) goToMail(m);                           // also bring that email into view in Outlook's conversation
  }

  async function goToMail(m) {
    const my = ++goToken;
    const want = norm(m.dateText || '');
    if (!want) return;
    const say = (txt, color) => { statusEl.style.color = color || '#c25e00'; statusEl.textContent = txt; };
    let cont = renderedHeaders().cont;
    const find = () => { const p = scanPieces().filter(x => x.nv === want).map(visibleEl).filter(e => e && !inList(e) && (!cont || scrollParent(e) === cont)); return p[0] || null; };
    let el = find();
    if (!el) {
      cont = renderedHeaders().cont;
      if (!cont) { say('That email is not on screen in Outlook (open the conversation, then click the row again).'); return; }
      say('Searching for that email in Outlook…');
      let dir = -1, flipped = false;
      for (let i = 0; i < 40 && my === goToken; i++) {
        const hs = renderedHeaders().headers.sort((a, b) => a.y - b.y);
        if (hs.length >= 2 && hs[0].t !== hs[hs.length - 1].t) {
          const asc = hs[0].t < hs[hs.length - 1].t;                    // older messages at the top?
          const older = m.t < Math.min(...hs.map(h => h.t)), newer = m.t > Math.max(...hs.map(h => h.t));
          if (older || newer) dir = (older === asc) ? -1 : 1;
        }
        const before = cont.scrollTop;
        cont.scrollTop = before + dir * Math.max(120, cont.clientHeight * 0.8);
        await sleep(300);
        if (my !== goToken) return;
        el = find();
        if (el) break;
        if (Math.abs(cont.scrollTop - before) < 2) { if (flipped) break; flipped = true; dir = -dir; }
      }
      if (!el) { say('Could not find that email in Outlook. Scroll the conversation manually and click the row again.'); return; }
    }
    statusEl.textContent = '';
    for (let i = 0, x = el; i < 12 && x; i++, x = x.parentElement) {
      if (x.getAttribute && x.getAttribute('aria-expanded') === 'false') { x.click(); break; }
    }
    await sleep(300);
    if (my !== goToken) return;
    el = find() || el;
    cont = scrollParent(el);
    if (cont) cont.scrollTo({ top: cont.scrollTop + (el.getBoundingClientRect().top - cont.getBoundingClientRect().top) - cont.clientHeight / 3, behavior: 'smooth' });
    else el.scrollIntoView({ block: 'start', behavior: 'smooth' });
    const old = el.style.outline; el.style.outline = '3px solid #ff9500'; el.style.outlineOffset = '2px';
    setTimeout(() => { el.style.outline = old; }, 2500);
  }

  // ---- print-quality "PDF": a formatted printable page in a hidden frame, then the browser's own print dialog ----
  const escH = t => String(t == null ? '' : t).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  // The frame is sandboxed (no scripts), and this also removes anything executable from the email HTML.
  const sanitizeHtml = h => String(h || '')
    .replace(/<(script|iframe|object|embed|form|base|meta|link|applet|title)\b[\s\S]*?<\/\1\s*>/gi, '')
    .replace(/<(script|iframe|object|embed|form|base|meta|link|applet|title)\b[^>]*>/gi, '')
    .replace(/\son\w+\s*=\s*("[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/(href|src|xlink:href|action|formaction)\s*=\s*(["']?)\s*javascript:[^"'>\s]*\2/gi, '$1="#"');
  async function fetchBodyHtml(m) {
    const r = await restGet(`/me/messages/${encodeURIComponent(m.id)}?$select=Body`, 'body');
    if (!r.ok) throw new Error('HTTP ' + r.status);
    const b = (await r.json()).Body || {};
    if (/html/i.test(b.ContentType || '')) return sanitizeHtml(b.Content);
    return '<pre style="white-space:pre-wrap;font:inherit">' + escH(String(b.Content || '').replace(/\r/g, '')) + '</pre>';
  }
  // Pictures embedded in the email (src="cid:…") only exist as attachments: fetch them and inline as data: URIs.
  async function inlineImages(m, html) {
    if (!/cid:/i.test(html)) return html;
    const r = await restGet(`/me/messages/${encodeURIComponent(m.id)}/attachments?$select=Id,ContentId,ContentType&$top=100`, 'inline-images');
    if (!r.ok) return html;
    const low = html.toLowerCase(), map = new Map();
    for (const a of ((await r.json()).value || []).filter(x => x.ContentId).slice(0, 30)) {
      const id = String(a.ContentId).replace(/[<>]/g, '').toLowerCase();
      if (!low.includes(id)) continue;
      const rr = await restGet(`/me/messages/${encodeURIComponent(m.id)}/attachments/${encodeURIComponent(a.Id)}`, null);
      if (!rr.ok) continue;
      const j = await rr.json();
      if (j.ContentBytes) map.set(id, `data:${a.ContentType || 'image/png'};base64,${j.ContentBytes}`);
    }
    return html.replace(/\bcid:([^"'\s)>]+)/gi, (x, id) => { let k = id; try { k = decodeURIComponent(id); } catch (_) {} return map.get(k.toLowerCase()) || x; });
  }
  const sentLine = iso => { const d = new Date(iso); return isNaN(d) ? '' : d.toLocaleString(undefined, { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric', hour: '2-digit', minute: '2-digit' }); };
  function messageHtml(m, bodyHtml) {
    const row = (k, v) => v ? `<tr><td class="k">${k}:</td><td>${escH(v)}</td></tr>` : '';
    return `<section class="msg"><h1>${escH(m.subject)}</h1><table class="hd">${row('From', personFull(m.from))}${row('Sent', sentLine(m.iso))}${row('To', m.to.map(personFull).join('; '))}${row('Cc', m.cc.map(personFull).join('; '))}${row('Subject', m.subject)}</table><div class="bd">${bodyHtml}</div></section>`;
  }
  let printFrame = null;
  async function downloadPdf(whole) {
    const mail = currentMail();
    statusEl.style.color = '#c25e00';
    if (!mail || !mail.length) { statusEl.textContent = 'No emails loaded yet.'; return; }
    if (!restTok()) { statusEl.textContent = 'Not ready: click on an email in Outlook once, then try again.'; return; }
    const chosen = whole ? mail.slice().reverse() : [mail.find(m => m.id === selId) || mail[0]];   // conversation: oldest first
    btnOne.disabled = btnAll.disabled = true;
    try {
      statusEl.textContent = 'Preparing the printable page…';
      let parts = '';
      for (const m of chosen) parts += messageHtml(m, await inlineImages(m, await fetchBodyHtml(m)));
      const title = safeName((whole ? 'Conversation' : 'Email') + ' - ' + mail[0].subject).slice(0, 90) + ((chosen[chosen.length - 1].iso || '').slice(0, 10) ? ' - ' + chosen[chosen.length - 1].iso.slice(0, 10) : '');
      const doc = `<!doctype html><html><head><meta charset="utf-8"><title>${escH(title)}</title><style>
        @page{size:A4;margin:14mm}
        html,body{margin:0;padding:0}
        body{font:14px "Segoe UI",Arial,sans-serif;color:#000;background:#fff}
        h1{font-size:20px;font-weight:600;margin:0 0 8px}
        table.hd{border-collapse:collapse;margin:0 0 10px;font-size:13px}
        table.hd td{padding:1px 8px 1px 0;vertical-align:top}
        table.hd td.k{font-weight:600;white-space:nowrap}
        section.msg{padding:0 0 14px;margin:0 0 14px;border-bottom:2px solid #999}
        section.msg:last-child{border-bottom:0}
        .bd{overflow-wrap:anywhere}
        .bd img{max-width:100%;height:auto}
        .bd table{max-width:100%}
      </style></head><body>${parts}</body></html>`;
      if (printFrame) { try { URL.revokeObjectURL(printFrame.dataset.u); printFrame.remove(); } catch (_) {} }
      inMine = true;
      const url = URL.createObjectURL(new Blob([doc], { type: 'text/html' }));
      inMine = false;
      const fr = document.createElement('iframe');
      fr.setAttribute('sandbox', 'allow-same-origin allow-modals');   // no scripts inside the email page
      fr.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden';
      fr.dataset.u = url;
      printFrame = fr;
      let done = false;
      fr.onload = () => {
        if (done) return; done = true;
        statusEl.style.color = '#107c10';
        statusEl.textContent = 'Print dialog opened: choose "Save as PDF" as the destination.';
        setTimeout(() => {
          // Chrome proposes the file name from the page title: use the same name as before while printing, then restore Outlook's title.
          const oldTitle = document.title; document.title = title;
          const back = () => { if (document.title === title) document.title = oldTitle; };
          try { fr.contentWindow.addEventListener('afterprint', back); } catch (_) {}
          setTimeout(back, 120000);
          try { fr.contentWindow.focus(); fr.contentWindow.print(); back(); } catch (e) { statusEl.style.color = '#a4262c'; statusEl.textContent = 'Could not open the print dialog: ' + e.message; } }, 400);
      };
      fr.src = url;
      document.documentElement.appendChild(fr);
      setTimeout(() => { if (!done) { statusEl.style.color = '#a4262c'; statusEl.textContent = 'Outlook blocked the print page. Tell the developer (frame blocked).'; } }, 6000);
    } catch (e) {
      statusEl.style.color = '#a4262c';
      statusEl.textContent = 'Could not prepare the PDF: ' + String(e && e.message || e);
    } finally { renderMail(); }
  }

  // Show the pill as soon as the page loads, even before anything is detected.
  function init() { if (document.documentElement) render(); else setTimeout(init, 50); }
  init();
  function schedule() { if (!timer) timer = setTimeout(render, 400); }

  // ---------- 3. make Outlook's own attachment cards draggable ----------

  document.addEventListener('mouseover', e => {
    let el = e.target;
    for (let i = 0; i < 8 && el && el !== document.body; i++, el = el.parentElement) {
      const label = el.getAttribute && (el.getAttribute('aria-label') || el.getAttribute('title')) || '';
      if (!label || label.length > 300) continue;
      for (const a of known.values()) {
        if (label.includes(a.name) && label.length < a.name.length + 120 && (el.innerText || '').length < 400) {
          el.draggable = true;
          el.dataset.oddId = a.id;
          prefetch(a);
          return;
        }
      }
    }
  }, true);

  document.addEventListener('dragstart', e => {
    const el = e.target && e.target.closest && e.target.closest('[data-odd-id]');
    const a = el && known.get(el.dataset.oddId);
    if (a) startDrag(e, a);
  }, true);

  // ---------- 4. save all to a chosen folder ----------

  async function writeOne(dir, a, used) {
    let blob;
    try { blob = await fetchBlob(a); } catch (err) { throw new Error(`Could not download "${a.name}" (${err.message}).`); }
    let nm = safeName(a.name); const dot = nm.lastIndexOf('.'), base = dot > 0 ? nm.slice(0, dot) : nm, ext = dot > 0 ? nm.slice(dot) : '';
    for (let i = 2; used.has(nm.toLowerCase()); i++) nm = `${base} (${i})${ext}`;
    used.add(nm.toLowerCase());
    const fh = await dir.getFileHandle(nm, { create: true });
    const w = await fh.createWritable();
    await w.write(blob);
    await w.close();
  }
  // Folder name per message: From_To_2026-12-09_1138 (From/To are the display names; extra recipients become "+N")
  function folderName(g) {
    const mail = currentMail() || [], m = mailOfGroup(g, mail);
    const src = (m && m.dateText) || g.dateText || '';
    const dm = src.match(/(\d{4})-(\d{2})-(\d{2})[ t]+(\d{1,2}):(\d{2})/i);
    const stamp = dm ? `${dm[1]}-${dm[2]}-${dm[3]}_${dm[4].padStart(2, '0')}${dm[5]}` : safeName(src || 'date not detected');
    const part = (t, n) => safeName(t || '').replace(/\s+/g, ' ').trim().slice(0, n);
    const from = part(m ? personShort(m.from) : g.sender, 30) || 'Unknown';
    let to = 'Unknown';
    if (m && m.to.length) to = part(personShort(m.to[0]), 30) + (m.to.length > 1 ? ` +${m.to.length - 1}` : '');
    return `${from}_${to}_${stamp}`.replace(/[. ]+$/, '').slice(0, 120);
  }
  async function runSave(items, makeDirs) {
    statusEl.textContent = '';
    if (!items.length) return;
    if (!items.every(ready)) { statusEl.style.color = '#c25e00'; statusEl.textContent = HINT; return; }
    try {
      const dir = await window.showDirectoryPicker({ mode: 'readwrite' });
      let n = 0;
      for (const { g, list } of makeDirs) {
        const target = g ? await dir.getDirectoryHandle(folderName(g), { create: true }) : dir;
        const used = new Set();
        for (const a of list) { await writeOne(target, a, used); n++; }
      }
      statusEl.style.color = '#107c10';
      statusEl.textContent = `Saved ${n} file(s).`;
    } catch (err) {
      if (err && err.name === 'AbortError') return;
      statusEl.style.color = '#a4262c';
      statusEl.textContent = String(err.message || err);
    }
  }
  const saveAll = groups => runSave(groups.flatMap(g => g.items), groups.map(g => ({ g, list: g.items })));   // one sub-folder per message
  const saveOne = g => runSave(g.items, [{ g, list: g.items }]);                                             // just this message, in its own From_To_date folder

  // Debug helpers for testing in the console.
  window.__odd = { rest: restState, failures, requests, get hasToken() { return !!authHeader; }, known, get latest() { return latestBatch; }, getCanary, attachmentUrl, ingest };

  // Re-evaluate when the user opens another message.
  new MutationObserver(schedule).observe(document, { childList: true, subtree: true });
  let lastHref = location.href;
  setInterval(() => { if (location.href !== lastHref) { lastHref = location.href; epoch = Date.now(); schedule(); } refreshRest(); }, 300);
})();

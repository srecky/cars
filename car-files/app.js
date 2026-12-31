/* Car Files - PWA: capture, scan/OCR, offline queue, SharePoint (Microsoft Graph) upload and search */
'use strict';

// show unexpected script errors on screen (helps to diagnose problems on a phone)
window.addEventListener('error', e => { const b = document.getElementById('banner'); if (b) { b.textContent = (window.t ? t('err') : 'Error: ') + (e.message || e.error); b.classList.remove('hidden'); } });
window.addEventListener('unhandledrejection', e => console.warn('unhandled', e.reason));
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const sleep = ms => new Promise(r => setTimeout(r, ms));
const abs = rel => new URL(rel, new URL('./', location.href)).href;
const GRAPH = 'https://graph.microsoft.com/v1.0';

let CFG = null;
let msalApp = null;
let account = null;

/* ------------------------------------------------------------------ config */
function stripJsonComments(t) {
  let o = '', inS = false, esc = false;
  for (let i = 0; i < t.length; i++) {
    const c = t[i];
    if (inS) { o += c; if (esc) esc = false; else if (c === '\\') esc = true; else if (c === '"') inS = false; continue; }
    if (c === '"') { inS = true; o += c; continue; }
    if (c === '/' && t[i + 1] === '/') { while (i < t.length && t[i] !== '\n') i++; o += '\n'; continue; }
    o += c;
  }
  return o;
}
async function loadConfig() {
  const res = await fetch('config.jsonc', { cache: 'no-cache' });
  if (!res.ok) throw new Error('config.jsonc: HTTP ' + res.status);
  return JSON.parse(stripJsonComments(await res.text()));
}
const DEMO = () => !!CFG?.demo?.enabled;
const configured = () => CFG && CFG.azure.clientId && !/^0+(-0+)*$/.test(CFG.azure.clientId);

/* ----------------------------------------------------------------- helpers */
const ymd = (d = new Date()) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const stamp = (d = new Date()) => ymd(d).replace(/-/g, '') + String(d.getHours()).padStart(2, '0') + String(d.getMinutes()).padStart(2, '0') + String(d.getSeconds()).padStart(2, '0');
const fmtDate = s => { if (!s) return ''; const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d).toLocaleDateString(window.I18N ? I18N.locale : undefined); };
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmtSize = n => n > 1048576 ? (n / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB';
const normVin = v => (v || '').toUpperCase().replace(/\s+/g, '');
const normPlate = v => { v = (v || '').toUpperCase().trim(); return CFG.fields.normalizePlate ? v.replace(/[\s-]+/g, '') : v; };
const normSo = v => (v || '').toUpperCase().trim();
const isNetErr = e => e && (e.name === 'TypeError' || e.isNetwork);

function toast(msg, ms = 3500) {
  const t = $('#toast'); t.textContent = msg; t.classList.remove('hidden');
  clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.add('hidden'), ms);
}
const hideToast = () => $('#toast').classList.add('hidden');
function banner(msg) { const b = $('#banner'); b.textContent = msg || ''; b.classList.toggle('hidden', !msg); }

// SharePoint-safe path segment
function safe(v, max = 80) {
  v = String(v ?? '').replace(/[\u0000-\u001f"*:<>?/\\|#%~&{}]/g, '-').replace(/\s+/g, ' ').replace(/-{2,}/g, '-').trim();
  v = v.replace(/^[.\s-]+|[.\s-]+$/g, '');
  return v.slice(0, max);
}
function fillTemplate(tpl, vars) {
  return tpl.replace(/\{(\w+)\}/g, (_, k) => { const v = safe(vars[k]); return v || 'UNKNOWN'; });
}
function extOf(name) { const m = /\.([A-Za-z0-9]{1,8})$/.exec(name || ''); return m ? '.' + m[1].toLowerCase() : ''; }
function fileIcon(type, name) {
  if (type?.startsWith('image/')) return '🖼';
  if (type === 'application/pdf' || /\.pdf$/i.test(name)) return '📕';
  if (/\.docx?$/i.test(name)) return '📘';
  if (/\.xlsx?$|\.csv$/i.test(name)) return '📗';
  return '📄';
}

/* --------------------------------------------------------------- IndexedDB */
const DB = {
  db: null,
  open() {
    return this.db ? Promise.resolve(this.db) : new Promise((res, rej) => {
      const r = indexedDB.open('carfiles', 2);
      r.onupgradeneeded = () => { for (const n of ['queue', 'demo']) if (!r.result.objectStoreNames.contains(n)) r.result.createObjectStore(n, { keyPath: 'id', autoIncrement: true }); };
      r.onsuccess = () => { this.db = r.result; res(this.db); };
      r.onerror = () => rej(r.error);
    });
  },
  async tx(mode, fn, store = 'queue') {
    const db = await this.open();
    return new Promise((res, rej) => {
      const t = db.transaction(store, mode); const st = t.objectStore(store);
      const rq = fn(st); t.oncomplete = () => res(rq?.result); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error);
    });
  },
  add(item) { return this.tx('readwrite', s => s.add(item)); },
  put(item) { return this.tx('readwrite', s => s.put(item)); },
  del(id) { return this.tx('readwrite', s => s.delete(id)); },
  all() { return this.tx('readonly', s => s.getAll()); },
  demoAdd(item) { return this.tx('readwrite', s => s.add(item), 'demo'); },
  demoAll() { return this.tx('readonly', s => s.getAll(), 'demo'); },
  demoClear() { return this.tx('readwrite', s => s.clear(), 'demo'); }
};

/* -------------------------------------------------------------------- auth */
async function initAuth() {
  if (DEMO()) { account = { username: 'demo' }; banner(t('demoBanner')); $('#authBtn').classList.add('hidden'); $('#demoClear').classList.remove('hidden'); return; }
  if (!configured()) { banner(t('notConfigured')); return; }
  if (!window.msal) return;
  msalApp = new msal.PublicClientApplication({
    auth: {
      clientId: CFG.azure.clientId,
      authority: 'https://login.microsoftonline.com/' + CFG.azure.tenantId,
      redirectUri: abs(CFG.azure.redirectPage),
      postLogoutRedirectUri: abs('index.html'),
      navigateToLoginRequestUrl: true
    },
    cache: { cacheLocation: 'localStorage' }
  });
  await msalApp.initialize();
  try { await msalApp.handleRedirectPromise(); } catch (e) { banner(t('signInFailed', { m: e.errorMessage || e.message })); }
  const accs = msalApp.getAllAccounts();
  if (accs.length) { account = accs[0]; msalApp.setActiveAccount(account); }
  renderAuth();
}
function renderAuth() {
  const b = $('#authBtn');
  b.textContent = account ? t('signOut') : t('signIn');
  b.title = account ? account.username : '';
  b.classList.toggle('hidden', !msalApp);
}
async function signIn() {
  if (!navigator.onLine) return toast(t('offlineSignIn'));
  await msalApp.loginRedirect({ scopes: CFG.azure.scopes });
}
async function signOut() { await msalApp.logoutRedirect({ account }); }

class AuthError extends Error { constructor(m) { super(m || t('signInRequired')); this.isAuth = true; } }
async function getToken() {
  if (!msalApp || !account) throw new AuthError();
  try {
    const r = await msalApp.acquireTokenSilent({ scopes: CFG.azure.scopes, account });
    return r.accessToken;
  } catch (e) {
    if (!navigator.onLine || /network|timed_out|failed to fetch/i.test((e.errorCode || '') + (e.message || ''))) { e.isNetwork = true; throw e; }
    throw new AuthError(e.errorMessage || e.message);
  }
}

/* ------------------------------------------------------------------- graph */
async function graph(path, opts = {}, retry = 3) {
  const token = await getToken();
  const url = path.startsWith('http') ? path : GRAPH + path;
  const res = await fetch(url, { ...opts, headers: { Authorization: 'Bearer ' + token, ...(opts.headers || {}) } });
  if ((res.status === 429 || res.status === 503 || res.status === 504) && retry > 0) {
    await sleep((Number(res.headers.get('Retry-After')) || 2) * 1000);
    return graph(path, opts, retry - 1);
  }
  if (res.status === 401) throw new AuthError();
  if (!res.ok) {
    let msg = ''; try { msg = (await res.json()).error?.message; } catch { /* ignore */ }
    const e = new Error(`SharePoint ${res.status}${msg ? ': ' + msg : ''}`); e.status = res.status; throw e;
  }
  return res.status === 204 ? null : res.json();
}
const encPath = p => p.split('/').map(encodeURIComponent).join('/');

async function getDriveId() {
  const sp = CFG.sharepoint;
  const key = 'cf_drive:' + sp.hostname + sp.sitePath + '|' + sp.libraryName;
  const cached = localStorage.getItem(key);
  if (cached) return cached;
  const site = await graph(`/sites/${sp.hostname}:${sp.sitePath}?$select=id`);
  const drives = await graph(`/sites/${site.id}/drives?$select=id,name`);
  const d = drives.value.find(x => x.name.toLowerCase() === sp.libraryName.toLowerCase());
  if (!d) throw new Error(`Document library "${sp.libraryName}" not found on ${sp.sitePath}. Available: ${drives.value.map(x => x.name).join(', ')}`);
  localStorage.setItem(key, d.id);
  return d.id;
}

/* ------------------------------------------------------------- upload queue */
function targetPath(it, uploadDate) {
  const m = it.meta, S = CFG.storage;
  const vars = {
    VIN: m.vin, Plate: m.plate, ServiceOrder: m.serviceOrder, ServiceOrderDate: m.serviceOrderDate,
    Year: (m.serviceOrderDate || '').slice(0, 4), Month: (m.serviceOrderDate || '').slice(0, 7),
    UploadDate: uploadDate, CaptureStamp: it.stamp, Seq: String(it.seq).padStart(2, '0'),
    FileType: it.fileType, OriginalName: it.name.replace(/\.[^.]+$/, '')
  };
  const folders = S.folderTemplate.split('/').filter(Boolean).map(seg => fillTemplate(seg, vars));
  const root = (CFG.sharepoint.rootFolder || '').split('/').filter(Boolean).map(s => safe(s));
  const file = fillTemplate(S.fileNameTemplate, vars).slice(0, 150) + extOf(it.name);
  return [...root, ...folders, file].join('/');
}

async function putFile(driveId, path, it) {
  const cb = CFG.storage.uploadConflictBehavior || 'rename';
  const size = it.blob.size;
  if (size <= 4 * 1024 * 1024) {
    return graph(`/drives/${driveId}/root:/${encPath(path)}:/content?@microsoft.graph.conflictBehavior=${cb}`,
      { method: 'PUT', headers: { 'Content-Type': it.type || 'application/octet-stream' }, body: it.blob });
  }
  const sess = await graph(`/drives/${driveId}/root:/${encPath(path)}:/createUploadSession`, {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': cb } })
  });
  const chunk = Math.max(1, Math.round(CFG.offline.uploadChunkSizeKB / 320)) * 320 * 1024;
  for (let s = 0; s < size; s += chunk) {
    const e = Math.min(s + chunk, size);
    const res = await fetch(sess.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${s}-${e - 1}/${size}` }, body: it.blob.slice(s, e) });
    if (res.status === 200 || res.status === 201) return res.json();
    if (res.status !== 202) { const err = new Error('Upload failed: HTTP ' + res.status); err.status = res.status; throw err; }
  }
  throw new Error('Upload session ended without result');
}

async function setFields(driveId, itemId, it, uploadDate) {
  const C = CFG.columns, m = it.meta, f = {};
  const put = (col, v) => { if (col && v) f[col] = v; };
  put(C.vin, m.vin); put(C.plate, m.plate); put(C.serviceOrder, m.serviceOrder);
  put(C.serviceOrderDateKey, m.serviceOrderDate);
  if (m.serviceOrderDate) put(C.serviceOrderDate, m.serviceOrderDate + 'T12:00:00Z');
  put(C.uploadDate, uploadDate + 'T12:00:00Z');
  put(C.fileType, it.fileType);
  for (let i = 0; i < 6; i++) { // list item may need a moment after upload
    try { return await graph(`/drives/${driveId}/items/${itemId}/listItem/fields`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(f) }); }
    catch (e) {
      if (e.status === 404 && i < 5) { await sleep(1500); continue; }
      if (e.status === 400 && f[C.fileType] && f[C.fileType] !== FALLBACK()) { it.fileType = f[C.fileType] = FALLBACK(); continue; } // type rejected by SharePoint -> General
      throw e;
    }
  }
}

let uploading = false, retryTimer = null;
async function processQueue() {
  if (uploading) return;
  if (!navigator.onLine) return;
  if (!account) { const n = (await DB.all()).length; if (n) banner(t('signInToUpload', { n })); return; }
  uploading = true; if (!DEMO()) banner('');
  let stop = false, done = 0;
  try {
    if (!DEMO()) await refreshFileTypes();
    const items = (await DB.all()).sort((a, b) => a.id - b.id);
    for (const it of items) {
      if (stop) break;
      if (it.status === 'error' && !it.retry) continue;
      it.status = 'uploading'; it.error = ''; it.retry = false; await DB.put(it); await renderQueue();
      try {
        const driveId = DEMO() ? 'demo' : await getDriveId();
        if (!it.fileType || (typesFromSP && !FT().values.includes(it.fileType))) { it.fileType = FALLBACK(); await DB.put(it); } // type no longer exists in SharePoint
        const uploadDate = CFG.storage.uploadDateSource === 'capture' ? it.captureDate : ymd();
        if (!it.driveItemId) {
          const di = DEMO() ? await demoPut(it, uploadDate) : await putFile(driveId, targetPath(it, uploadDate), it);
          it.driveItemId = di.id; it.remoteName = di.name; await DB.put(it);
        }
        if (!DEMO()) await setFields(driveId, it.driveItemId, it, uploadDate);
        await DB.del(it.id); done++;
      } catch (e) {
        if (e.isAuth) { it.status = 'pending'; await DB.put(it); account = null; renderAuth(); banner(t('sessionExpiredQueue')); stop = true; }
        else if (isNetErr(e)) { it.status = 'pending'; await DB.put(it); stop = true; scheduleRetry(); }
        else { it.status = 'error'; it.error = e.message; await DB.put(it); }
      }
      await renderQueue();
    }
  } finally { uploading = false; }
  if (done) toast(t(DEMO() ? 'storedDemo' : 'uploaded', { n: done }));
  await renderQueue();
}
function scheduleRetry() {
  clearTimeout(retryTimer);
  retryTimer = setTimeout(processQueue, (CFG.offline.retryDelaySeconds || 30) * 1000);
}

async function renderQueue() {
  const items = (await DB.all()).sort((a, b) => a.id - b.id);
  const cnt = $('#queueCount'); cnt.textContent = items.length; cnt.classList.toggle('hidden', !items.length);
  $('#queueEmpty').classList.toggle('hidden', !!items.length);
  $('#queueInfo').textContent = items.length ? t('nFiles', { n: items.length }) : '';
  const ul = $('#queueList');
  ul.innerHTML = items.map(it => {
    const m = it.meta, label = [it.fileType, m.vin, m.plate, m.serviceOrder, fmtDate(m.serviceOrderDate)].filter(Boolean).join(' · ');
    const st = it.status === 'error' ? `<span class="st-error">${esc(t('qError', { m: it.error }))}</span>` : it.status === 'uploading' ? `<span class="st-uploading">${t('qUploading')}</span>` : `<span>${t('qWaiting')}</span>`;
    return `<li data-id="${it.id}"><div class="ico">${fileIcon(it.type, it.name)}</div><div class="meta"><b>${esc(it.name)}</b><span>${esc(label)} · ${fmtSize(it.blob.size)}</span><br>${st}</div>` +
      `${it.status === 'error' ? '<button data-act="retry">↻</button>' : ''}<button data-act="del" title="${t('remove')}">🗑</button></li>`;
  }).join('');
}

/* ------------------------------------------------------------ demo storage */
async function demoPut(it, uploadDate) {
  await sleep(300);
  const path = targetPath(it, uploadDate), m = it.meta;
  const id = await DB.demoAdd({
    path, name: path.split('/').pop(), type: it.type, blob: it.blob, size: it.blob.size,
    fields: { vin: m.vin, plate: m.plate, serviceOrder: m.serviceOrder, date: m.serviceOrderDate, uploadDate, fileType: it.fileType }
  });
  return { id: 'demo' + id, name: path.split('/').pop() };
}
async function demoSearch() {
  const full = CFG.search.fulltext !== false;
  const vin = normVin($('#sVin').value), plate = normPlate($('#sPlate').value), so = normSo($('#sSo').value);
  const from = $('#sFrom').value, to = $('#sTo').value, ft = $('#sType').value;
  return (await DB.demoAll()).filter(r => {
    const f = r.fields;
    if (vin && !(full && vin.length < 17 ? f.vin.includes(vin) : f.vin === vin)) return false;
    if (plate && !(full ? f.plate.includes(plate) : f.plate.startsWith(plate))) return false;
    if (so && !(full ? f.serviceOrder.includes(so) : f.serviceOrder.startsWith(so))) return false;
    if (from && !to && f.date !== from) return false;
    if (from && to && (f.date < from || f.date > to)) return false;
    if (to && !from && f.date > to) return false;
    if (ft && f.fileType !== ft) return false;
    return true;
  }).map(r => ({
    fields: { [CFG.columns.vin]: r.fields.vin, [CFG.columns.plate]: r.fields.plate, [CFG.columns.serviceOrder]: r.fields.serviceOrder, [CFG.columns.serviceOrderDateKey]: r.fields.date, [CFG.columns.fileType]: r.fields.fileType },
    driveItem: { name: r.path, webUrl: URL.createObjectURL(r.blob), size: r.size, file: { mimeType: r.type } }
  }));
}

/* ------------------------------------------- file types (from SharePoint) */
const TYPES_KEY = 'cf_filetypes';
function applyTypes(values) {
  if (!values?.length) return;
  CFG.fileTypes.values = withFallback(values);
  const bs = $('#batchType').value, ss = $('#sType').value;
  $('#batchType').innerHTML = typeOptions(bs, t('typeChoose')); $('#sType').innerHTML = typeOptions(ss, t('typeAny'));
  renderPending();
}
async function refreshFileTypes() {
  if (DEMO() || !account || !navigator.onLine || !CFG.columns.fileType) return;
  try {
    const driveId = await getDriveId();
    const r = await graph(`/drives/${driveId}/list/columns?$select=name,choice`);
    const col = r.value.find(c => c.name === CFG.columns.fileType);
    const vals = col?.choice?.choices;
    if (vals?.length) { localStorage.setItem(TYPES_KEY, JSON.stringify(vals)); applyTypes(vals); typesFromSP = true; }
  } catch (e) { console.warn('file types not refreshed', e.message); }
}

/* --------------------------------------------------------- pending (form) */
let pending = []; // {blob,name,type,url,fileType}
let batchDefault = '';
const FT = () => CFG.fileTypes || { values: [] };
const FALLBACK = () => FT().fallback || 'General';
const withFallback = v => (v.includes(FALLBACK()) ? v : [...v, FALLBACK()]);
let typesFromSP = false; // true once the list was really read from SharePoint
function defaultType(mime, name) {
  if (batchDefault) return batchDefault;
  const isImg = /^image\//.test(mime || '') || /\.(jpe?g|png|gif|webp|heic|heif)$/i.test(name || '');
  const d = (isImg ? FT().defaultForImage : FT().defaultForOther) || '';
  return FT().values.includes(d) ? d : '';
}
const typeOptions = (sel, blank) => `<option value="">${blank}</option>` + FT().values.map(v => `<option${v === sel ? ' selected' : ''}>${esc(v)}</option>`).join('');

async function maybeResize(file) {
  const I = CFG.images;
  if (!I.resize || !/^image\/(jpeg|png|webp|heic|heif)$/i.test(file.type || '') && !/\.(jpe?g|png|webp|heic|heif)$/i.test(file.name)) return file;
  try {
    const bmp = await createImageBitmap(file, { imageOrientation: 'from-image' });
    const k = Math.min(1, I.maxDimension / Math.max(bmp.width, bmp.height));
    if (k === 1 && /jpe?g/i.test(file.type)) { bmp.close?.(); return file; }
    const c = document.createElement('canvas'); c.width = Math.round(bmp.width * k); c.height = Math.round(bmp.height * k);
    c.getContext('2d').drawImage(bmp, 0, 0, c.width, c.height); bmp.close?.();
    const blob = await new Promise(r => c.toBlob(r, 'image/jpeg', I.jpegQuality));
    if (!blob) return file;
    const f = new File([blob], file.name.replace(/\.[^.]+$/, '') + '.jpg', { type: 'image/jpeg' });
    return f;
  } catch { return file; } // e.g. HEIC not decodable: keep original
}
async function addFiles(list, cameraShot = false) {
  const max = CFG.files.maxFileSizeMB * 1048576;
  for (let f of list) {
    if (f.size > max) { toast(t('tooLarge', { name: f.name, mb: CFG.files.maxFileSizeMB })); continue; }
    f = await maybeResize(f);
    let name = f.name || 'file';
    if (cameraShot && (!f.name || /^image\.(jpe?g|png)$/i.test(f.name))) name = 'photo' + (extOf(f.name) || '.jpg');
    pending.push({ blob: f, name, type: f.type || 'application/octet-stream', fileType: defaultType(f.type, name), url: f.type.startsWith('image/') ? URL.createObjectURL(f) : null });
  }
  renderPending();
}
function renderPending() {
  $('#pendingEmpty').classList.toggle('hidden', !!pending.length);
  $('#pending').innerHTML = pending.map((p, i) =>
    `<li data-i="${i}">${p.url ? `<img src="${p.url}" alt="">` : `<div class="ico">${fileIcon(p.type, p.name)}</div>`}<div class="meta"><b>${esc(p.name)}</b><span>${fmtSize(p.blob.size)}</span><br><select class="ftype" data-i="${i}">${typeOptions(p.fileType, t('typeSelect'))}</select></div><button type="button" data-act="rm">✕</button></li>`).join('');
  $('#batchTypeRow').classList.toggle('hidden', pending.length < 2);
}

const F = { vin: () => $('#vin'), plate: () => $('#plate'), serviceOrder: () => $('#serviceOrder'), serviceOrderDate: () => $('#serviceOrderDate') };
const LABEL = new Proxy({}, { get: (_, k) => t('L_' + String(k)) });
function formMeta() {
  return { vin: normVin(F.vin().value), plate: normPlate(F.plate().value), serviceOrder: normSo(F.serviceOrder().value), serviceOrderDate: F.serviceOrderDate().value };
}
function validate(m) {
  const S = CFG.storage;
  for (const k of S.requiredFields || []) if (!m[k]) return t('reqField', { label: LABEL[k] });
  if ((S.requireAnyOf || []).length && !S.requireAnyOf.some(k => m[k])) return t('reqAny', { list: S.requireAnyOf.map(k => LABEL[k]).join(', ') });
  if (!pending.length) return t('addFile');
  if (FT().required && pending.some(p => !p.fileType)) return t('selTypeAll');
  return '';
}
function vinHint() {
  const v = normVin(F.vin().value), h = $('#vinHint');
  if (!v) { h.textContent = ''; return; }
  const ok = new RegExp('^(?:' + CFG.fields.vinRegex + ')$').test(v);
  h.textContent = ok ? '' : t('vinHint', { n: v.length, re: CFG.fields.vinRegex });
  h.classList.toggle('warn', !ok);
}
function resetForm() {
  $('#form').reset(); pending.forEach(p => p.url && URL.revokeObjectURL(p.url)); pending = []; batchDefault = ''; $('#batchType').value = ''; renderPending(); vinHint();
  $('#uploadDateView').value = fmtDate(ymd());
}
async function onSave(e) {
  e.preventDefault();
  const m = formMeta(), err = validate(m), box = $('#formError');
  box.textContent = err; box.classList.toggle('hidden', !err);
  if (err) return;
  const now = new Date(), st = stamp(now), cd = ymd(now);
  $('#saveBtn').disabled = true;
  try {
    let seq = 1;
    for (const p of pending) {
      await DB.add({ createdAt: now.getTime(), captureDate: cd, stamp: st, seq: seq++, meta: m, name: p.name, type: p.type, blob: p.blob, fileType: p.fileType, status: 'pending' });
    }
    const n = pending.length; resetForm(); await renderQueue();
    toast(t(navigator.onLine && account ? 'savedUploading' : 'savedQueue', { n }));
    processQueue();
  } catch (ex) { box.textContent = t('saveFail', { m: ex.message }); box.classList.remove('hidden'); }
  finally { $('#saveBtn').disabled = false; }
}

/* -------------------------------------------------------- script loading */
const loaded = {};
function loadScript(src) {
  return loaded[src] ||= new Promise((res, rej) => {
    const s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = () => { delete loaded[src]; rej(new Error(t('cannotLoad', { src }))); };
    document.head.appendChild(s);
  });
}
let zxReady = false;
async function zx() {
  await loadScript('vendor/zxing/zxing-reader.js');
  if (!zxReady) {
    ZXingWASM.prepareZXingModule({ overrides: { locateFile: (p, prefix) => p.endsWith('.wasm') ? abs('vendor/zxing/zxing_reader.wasm') : prefix + p }, fireImmediately: true });
    zxReady = true;
  }
  return ZXingWASM;
}
let ocrWorker = null;
async function getOcr() {
  if (ocrWorker) return ocrWorker;
  await loadScript('vendor/tesseract/tesseract.min.js');
  ocrWorker = await Tesseract.createWorker('eng', 1, {
    workerPath: abs('vendor/tesseract/worker.min.js'), corePath: abs('vendor/tesseract/'), langPath: abs('vendor/tesseract/'), gzip: true
  });
  return ocrWorker;
}

/* --------------------------------------------------- recognition helpers */
function rx(field, flags = 'g') { return new RegExp('(?:' + ({ vin: CFG.fields.vinRegex, plate: CFG.fields.plateRegex, serviceOrder: CFG.fields.serviceOrderRegex })[field] + ')', flags); }

function candidates(field, text, ocr = true, strict = false) {
  candidates.costs = new Map(); // value -> number of OCR corrections / gaps (lower = more trustworthy)
  const up = (text || '').toUpperCase();
  const out = new Set();
  const add = v => { v = v.trim(); if (v) out.add(v); };
  if (field === 'vin') {
    const fix = s => ocr ? s.replace(/O/g, '0').replace(/Q/g, '0').replace(/I/g, '1') : s; // OCR confuses O/Q/I with 0/1
    const re = rx('vin');
    const scan = s => { for (const m of fix(s).matchAll(re)) if (!ocr || (m[0].match(/[0-9]/g) || []).length >= 4) add(m[0]); }; // real VINs end in digits: >= 4 digits
    if (ocr) {
      // per text line: the VIN must be (nearly) the whole line - at most 2 stray characters before / after; split
      // groups ("AAJ3030 150S100354") are joined. Windows inside long garbage lines are not VINs.
      for (const line of up.split(/\r?\n/)) { const t = line.replace(/[^A-Z0-9]/g, ''); for (let i = 0; i <= 2 && i + 17 <= t.length; i++) if (t.length - (i + 17) <= 2) scan(t.slice(i, i + 17)); }
    } else {
      const toks = up.split(/[^A-Z0-9]+/).filter(Boolean);
      toks.forEach(t => { if (t.length >= 17) { for (let i = 0; i + 17 <= t.length; i++) scan(t.slice(i, i + 17)); } });
    }
  } else {
    const re = rx(field);
    const vins = candidates('vin', text, ocr);
    // Plate templates: L = letter, D = digit, A = any letter/digit. Standard plate first; personalised plates
    // (e.g. "BU GATTI") only in a located text line (strict), with a small penalty so standard plates win.
    const tpls = [];
    if (field === 'plate' && ocr) {
      if (CFG.fields.plateTemplate) tpls.push([CFG.fields.plateTemplate, 0, true]);
      if (strict) (CFG.fields.plateCustomTemplates || []).forEach(t => tpls.push([t, 3, false]));
    }
    if (tpls.length) { // positional correction: OCR mixes 0/O, 1/I, 5/S, 8/B, 2/Z ...
      const toL = { 0: 'O', 1: 'I', 5: 'S', 8: 'B', 2: 'Z', 6: 'G' }, toD = { O: 0, Q: 0, D: 0, I: 1, L: 1, S: 5, B: 8, Z: 2, G: 6 };
      const hits = [], maxGap = CFG.fields.plateMaxGap ?? 3, districts = CFG.fields.plateDistricts || [];
      const fixCh = (ch, kind) => {
        if (kind === 'A') return [ch, 0];
        const isD = /[0-9]/.test(ch);
        if (kind === 'D') return isD ? [ch, 0] : (ch in toD ? [String(toD[ch]), 1] : null);
        return !isD ? [ch, 0] : (ch in toL ? [toL[ch], 1] : null);
      };
      for (const [T, extra, isStd] of tpls) {
        const groups = T.match(/L+|D+|A+/g);
        // groups may be separated by up to maxGap junk characters (state emblem, stickers); junk before/after is ignored
        const walk = (t, i, gi, acc, cost, fx, st) => {
          const kind = groups[gi][0], n = groups[gi].length; let w = '', c = cost, f = fx;
          if (i + n > t.length) return;
          for (let j = 0; j < n; j++) { const r = fixCh(t[i + j], kind); if (!r) return; w += r[0]; c += r[1]; f += r[1]; }
          if (f > (CFG.fields.plateMaxFixes ?? 2)) return; // too many OCR corrections = probably not a plate
          if (isStd && gi === 0 && districts.length && !districts.includes(w)) return; // known district codes only
          if (gi === groups.length - 1) { // in a located text line only a little junk (EU strip "SK", stray marks) may surround the plate
            const after = t.length - (i + n);
            if (!strict || (st <= 3 && after <= 3)) hits.push([c + extra - (isStd ? 0 : 0.08 * (acc + w).length) + (strict ? 0.4 * after + 0.4 * st : 0), acc + w]); // personalised: longer reading preferred
            return;
          }
          for (let gap = 0; gap <= maxGap; gap++) walk(t, i + n + gap, gi + 1, acc + w, c + gap * 0.3, f, st); // the emblem sits between the groups: a small gap is expected
        };
        for (const line of up.split(/\r?\n/)) { const t = line.replace(/[^A-Z0-9]/g, ''); for (let i = 0; i < t.length; i++) walk(t, i, 0, '', 0, 0, i); }
      }
      hits.sort((a, b) => a[0] - b[0]).forEach(h => { add(h[1]); if (!candidates.costs.has(h[1]) || candidates.costs.get(h[1]) > h[0]) candidates.costs.set(h[1], h[0]); });
      if (out.size || strict) return [...out].slice(0, 12);
    }
    for (const line of up.split(/\r?\n/)) for (const m of line.matchAll(new RegExp('(?<![A-Z0-9])' + re.source + '(?![A-Z0-9])', 'g'))) {
      const v = m[0].replace(/\s+/g, ' ').trim();
      // plain words are not plates / order numbers: require a digit; skip parts of a VIN and dates
      if (!/\d/.test(v) || vins.some(x => x.includes(v.replace(/ /g, ''))) || /^\d{1,2}[./]\d{1,2}[./]\d{4}$|^\d{4}-\d{2}-\d{2}$/.test(v)) continue;
      add(v);
    }
    if (field === 'plate') { const rank = v => (/\d/.test(v) && /[A-Z]/.test(v)) ? 0 : 1; return [...out].sort((a, b) => rank(a) - rank(b)).slice(0, 12); }
  }
  return [...out].slice(0, 12);
}
function findDate(text) {
  const ds = new Set(); const dayFirst = CFG.fields.dateDayFirst !== false;
  for (const m of text.matchAll(/\b(\d{4})-(\d{2})-(\d{2})\b/g)) ds.add(`${m[1]}-${m[2]}-${m[3]}`);
  for (const m of text.matchAll(/\b(\d{1,2})[./](\d{1,2})[./](\d{4})\b/g)) {
    const [a, b] = [+m[1], +m[2]]; const d = dayFirst ? a : b, mo = dayFirst ? b : a;
    if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) ds.add(`${m[3]}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`);
  }
  return ds.size === 1 ? [...ds][0] : null;
}

async function decodeBarcodeBlob(blob) {
  const Z = await zx();
  const r = await Z.readBarcodes(blob, { formats: CFG.scan.barcodeFormats, tryHarder: true, maxNumberOfSymbols: 3 });
  return r.map(x => x.text).filter(Boolean);
}
async function ocrBlob(blob, field, opts = {}) {
  const bmp = await createImageBitmap(blob, { imageOrientation: 'from-image' });
  try { return await ocrSource(bmp, bmp.width, bmp.height, field, opts); } finally { bmp.close?.(); }
}
async function ocrSource(src, sw, sh, field, opts = {}) {
  // small crops are enlarged (OCR needs ~30+ px character height)
  const k = opts.line ? Math.min(3, Math.max(1, 1400 / sw)) : Math.min(Math.max(1, 1000 / Math.max(sw, sh)), CFG.ocr.maxImageDimension / Math.max(sw, sh), 2);
  const c = document.createElement('canvas'); c.width = Math.round(sw * k); c.height = Math.round(sh * k);
  const g = c.getContext('2d'); g.filter = (opts.invert ? 'grayscale(1) invert(1) contrast(1.4)' : 'grayscale(1) contrast(1.4)'); g.drawImage(src, 0, 0, c.width, c.height);
  if (opts.bin) { // black/white by Otsu threshold: removes colour, emblem shading and dirt
    const im = g.getImageData(0, 0, c.width, c.height), d = im.data, hist = new Array(256).fill(0);
    for (let i = 0; i < d.length; i += 4) hist[d[i]]++;
    let tot = d.length / 4, sum = 0; for (let i = 0; i < 256; i++) sum += i * hist[i];
    let wb = 0, sb = 0, best = 0, t0 = 128;
    for (let t = 0; t < 256; t++) { wb += hist[t]; if (!wb) continue; const wf = tot - wb; if (!wf) break; sb += t * hist[t]; const mb = sb / wb, mf = (sum - sb) / wf, v = wb * wf * (mb - mf) * (mb - mf); if (v > best) { best = v; t0 = t; } }
    for (let i = 0; i < d.length; i += 4) { const v = d[i] > t0 ? 255 : 0; d[i] = d[i + 1] = d[i + 2] = v; }
    g.putImageData(im, 0, 0);
  }
  const w = await getOcr();
  // text line (located region): single line, letters/digits only; whole picture: sparse text, no restriction
  await w.setParameters({
    tessedit_char_whitelist: (opts.line && (field === 'vin' || field === 'plate')) ? 'ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789-' : 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789 .,:;/#()+*-',
    tessedit_pageseg_mode: opts.line ? '7' : '11',
    preserve_interword_spaces: '1'
  });
  const { data } = await w.recognize(c);
  ocrSource.lastConf = data.confidence ?? 50; // 0..100
  return data.text || '';
}

/* ------------------------------------------- find text lines anywhere in a picture */
// Plate / VIN can be a small part of a photo or camera frame. We look for rectangles with a dense, evenly spread
// pattern of vertical edges (characters) with the right width:height ratio, then OCR only those.
function findTextRegions(bmp, aMin, aMax, maxN = 10, vMargin = 0.3) {
  const sc = Math.min(1, 800 / bmp.width), w = Math.round(bmp.width * sc), h = Math.round(bmp.height * sc);
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  const g = c.getContext('2d', { willReadFrequently: true }); g.drawImage(bmp, 0, 0, w, h);
  const px = g.getImageData(0, 0, w, h).data, gray = new Float32Array(w * h);
  for (let i = 0; i < w * h; i++) gray[i] = 0.299 * px[i * 4] + 0.587 * px[i * 4 + 1] + 0.114 * px[i * 4 + 2];
  const dx = new Float32Array(w * h); let sum = 0, sum2 = 0;
  for (let y = 1; y < h - 1; y++) for (let x = 1; x < w - 1; x++) { const i = y * w + x, v = Math.abs(gray[i + 1] - gray[i - 1]) + 0.5 * Math.abs(gray[i + w] - gray[i - w]); dx[i] = v; sum += v; sum2 += v * v; }
  const n = w * h, mean = sum / n, std = Math.sqrt(Math.max(0, sum2 / n - mean * mean)), T = Math.max(30, mean + 0.8 * std);
  const W1 = w + 1, I = new Int32Array(W1 * (h + 1));
  for (let y = 0; y < h; y++) { let row = 0; for (let x = 0; x < w; x++) { row += dx[y * w + x] > T ? 1 : 0; I[(y + 1) * W1 + x + 1] = I[y * W1 + x + 1] + row; } }
  const S = (x0, y0, x1, y1) => I[y1 * W1 + x1] - I[y0 * W1 + x1] - I[y1 * W1 + x0] + I[y0 * W1 + x0];
  const boxes = [], aspects = [aMin, Math.sqrt(aMin * aMax), aMax];
  for (let bw = 70; bw <= w * 0.95; bw = Math.round(bw * 1.2)) for (const a of aspects) {
    const bh = Math.round(bw / a); if (bh < 12 || bh > h) continue;
    const sx = Math.max(4, Math.round(bw / 8)), sy = Math.max(3, Math.round(bh / 3)), area = bw * bh;
    for (let y = 0; y + bh <= h; y += sy) for (let x = 0; x + bw <= w; x += sx) {
      const d = S(x, y, x + bw, y + bh) / area; if (d < 0.08 || d > 0.55) continue;
      let minq = 1; const q = bw / 4;
      for (let k = 0; k < 4; k++) minq = Math.min(minq, S(Math.round(x + k * q), y, Math.round(x + (k + 1) * q), y + bh) / (q * bh));
      if (minq < 0.45 * d) continue; // text is spread over the whole width
      boxes.push({ x, y, w: bw, h: bh, s: minq * Math.sqrt(area) });
    }
  }
  boxes.sort((p, q) => q.s - p.s);
  const iou = (p, q) => { const ix = Math.max(0, Math.min(p.x + p.w, q.x + q.w) - Math.max(p.x, q.x)), iy = Math.max(0, Math.min(p.y + p.h, q.y + q.h) - Math.max(p.y, q.y)), it = ix * iy; return it / (p.w * p.h + q.w * q.h - it); };
  const keep = [];
  for (const b of boxes) { if (keep.length >= maxN) break; if (keep.every(k => iou(k, b) < 0.2)) keep.push(b); }
  // grow each box sideways while the text continues (characters / blue strip / emblem), tolerating small gaps
  const grown = [];
  for (const o of keep) {
    const b = { ...o }, maxGrow = o.w * 0.35;
    const stepW = Math.max(3, Math.round(b.h / 6)), thr = 0.6 * (S(b.x, b.y, b.x + b.w, b.y + b.h) / (b.w * b.h));
    const strip = (x0, x1) => x0 < 0 || x1 > w ? 0 : S(x0, b.y, x1, b.y + b.h) / ((x1 - x0) * b.h);
    for (let guard = 0; guard < 80; guard++) {
      let moved = false;
      for (let k = 1; k <= 3 && !moved; k++) if (b.w - o.w < maxGrow * 2 && strip(b.x + b.w + (k - 1) * stepW, b.x + b.w + k * stepW) >= thr) { b.w += k * stepW; moved = true; }
      if (!moved) break;
    }
    for (let guard = 0; guard < 80; guard++) {
      let moved = false;
      for (let k = 1; k <= 3 && !moved; k++) if (b.w - o.w < maxGrow * 2 && strip(b.x - k * stepW, b.x - (k - 1) * stepW) >= thr) { b.x -= k * stepW; b.w += k * stepW; moved = true; }
      if (!moved) break;
    }
    if (b.w > o.w * 1.15) grown.push(b);
  }
  return [...keep, ...grown].map(b => { // back to full resolution + margin
    const mx = b.w * 0.12, my = b.h * vMargin; // generous margin: cut-off characters ruin OCR
    const x0 = Math.max(0, (b.x - mx) / sc), y0 = Math.max(0, (b.y - my) / sc);
    return { x: x0, y: y0, w: Math.min(bmp.width - x0, (b.w + 2 * mx) / sc), h: Math.min(bmp.height - y0, (b.h + 2 * my) / sc) };
  });
}
// Text lines (e.g. VIN) as horizontal bands: rows with many character edges, then the dense horizontal span of each band.
function findTextBands(bmp, aMin, maxN = 6, vMargins = [1.2, 2.3]) { // the edge-dense rows are thinner than the glyphs: try two margins
  const sc = Math.min(1, 800 / bmp.width), w = Math.round(bmp.width * sc), h = Math.round(bmp.height * sc);
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  const g = c.getContext('2d', { willReadFrequently: true }); g.drawImage(bmp, 0, 0, w, h);
  const px = g.getImageData(0, 0, w, h).data, gray = new Float32Array(w * h);
  for (let i = 0; i < w * h; i++) gray[i] = 0.299 * px[i * 4] + 0.587 * px[i * 4 + 1] + 0.114 * px[i * 4 + 2];
  const m = new Float32Array(w * h); let sum = 0, sum2 = 0;
  for (let y = 1; y < h - 1; y++) for (let x = 1; x < w - 1; x++) { const i = y * w + x, v = Math.abs(gray[i + 1] - gray[i - 1]) + 0.5 * Math.abs(gray[i + w] - gray[i - w]); m[i] = v; sum += v; sum2 += v * v; }
  const n = w * h, T = Math.max(30, sum / n + 0.8 * Math.sqrt(Math.max(0, sum2 / n - (sum / n) ** 2)));
  const rs = new Float32Array(h); for (let y = 0; y < h; y++) { let k = 0; for (let x = 0; x < w; x++) if (m[y * w + x] > T) k++; rs[y] = k / w; }
  const sm = new Float32Array(h); for (let y = 0; y < h; y++) { let t = 0, c2 = 0; for (let d = -2; d <= 2; d++) if (y + d >= 0 && y + d < h) { t += rs[y + d]; c2++; } sm[y] = t / c2; }
  let rsum = 0, rsum2 = 0; for (let y = 0; y < h; y++) { rsum += sm[y]; rsum2 += sm[y] * sm[y]; }
  const rmean = rsum / h, thr = Math.max(0.04, rmean + 0.5 * Math.sqrt(Math.max(0, rsum2 / h - rmean * rmean)));
  const bands = []; let y = 0;
  while (y < h) {
    if (sm[y] < thr) { y++; continue; }
    let y1 = y; while (y1 + 1 < h && (sm[y1 + 1] >= thr || (y1 + 3 < h && sm[y1 + 3] >= thr))) y1++;
    const bh = y1 - y + 1;
    if (bh >= 8 && bh <= 130) {
      const cs = new Float32Array(w); for (let x = 0; x < w; x++) { let k = 0; for (let yy = y; yy <= y1; yy++) if (m[yy * w + x] > T) k++; cs[x] = k / bh; }
      // dense span: columns with edges, bridging gaps up to ~1.5 band heights
      const dense = cs.map(v => v >= 0.12); let best = null, x = 0;
      while (x < w) {
        if (!dense[x]) { x++; continue; }
        let x1 = x, gap = 0; for (let xx = x; xx < w; xx++) { if (dense[xx]) { x1 = xx; gap = 0; } else if (++gap > bh * 1.5) break; }
        if (!best || x1 - x > best.x1 - best.x0) best = { x0: x, x1 };
        x = x1 + 1;
      }
      if (best && (best.x1 - best.x0 + 1) / bh >= aMin) bands.push({ x: best.x0, y, w: best.x1 - best.x0 + 1, h: bh, s: (best.x1 - best.x0) * bh });
    }
    y = y1 + 1;
  }
  bands.sort((a, b) => b.s - a.s);
  return bands.slice(0, maxN).flatMap(b => vMargins.map(vm => {
    const mx = b.w * 0.05 + 4, my = b.h * vm, x0 = Math.max(0, (b.x - mx) / sc), y0 = Math.max(0, (b.y - my) / sc);
    return { x: x0, y: y0, w: Math.min(bmp.width - x0, (b.w + 2 * mx) / sc), h: Math.min(bmp.height - y0, (b.h + 2 * my) / sc) };
  }));
}

// Plates are bright, low-saturation rectangles (white background) with dark characters. Find such blobs
// (excludes the blue EU strip), measure their tilt and return them for OCR.
function findPlateRects(bmp) {
  const sc = Math.min(1, 480 / bmp.width), w = Math.round(bmp.width * sc), h = Math.round(bmp.height * sc);
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  const g = c.getContext('2d', { willReadFrequently: true }); g.drawImage(bmp, 0, 0, w, h);
  const px = g.getImageData(0, 0, w, h).data, gray = new Uint8Array(w * h), sat = new Uint8Array(w * h);
  const hist = new Array(256).fill(0);
  for (let i = 0; i < w * h; i++) { const r = px[i * 4], gg = px[i * 4 + 1], b = px[i * 4 + 2]; gray[i] = (r + gg + b) / 3; sat[i] = Math.max(r, gg, b) - Math.min(r, gg, b); hist[gray[i]]++; }
  // Otsu threshold
  let tot = w * h, sumAll = 0; for (let i = 0; i < 256; i++) sumAll += i * hist[i];
  let wb = 0, sb = 0, best = 0, otsu = 128;
  for (let t = 0; t < 256; t++) { wb += hist[t]; if (!wb) continue; const wf = tot - wb; if (!wf) break; sb += t * hist[t]; const mb = sb / wb, mf = (sumAll - sb) / wf, v = wb * wf * (mb - mf) * (mb - mf); if (v > best) { best = v; otsu = t; } }
  const out = [], seenKey = new Set();
  for (const thr of [otsu, Math.max(90, otsu * 0.8)]) {
    const mask = new Uint8Array(w * h); for (let i = 0; i < w * h; i++) mask[i] = gray[i] >= thr && sat[i] < 70 ? 1 : 0;
    // close small gaps (characters, dirt) with a 5x1 horizontal + 1x5 vertical dilation then erosion is costly; use dilate only for labeling
    const lab = new Int32Array(w * h), stack = new Int32Array(w * h), order = new Int32Array(w * h);
    let nl = 0;
    for (let y0 = 0; y0 < h; y0++) for (let x0 = 0; x0 < w; x0++) {
      const i0 = y0 * w + x0; if (!mask[i0] || lab[i0]) continue;
      nl++; let sp = 0; stack[sp++] = i0; lab[i0] = nl;
      let area = 0, minx = x0, maxx = x0, miny = y0, maxy = y0, sx = 0, sy = 0, sxx = 0, syy = 0, sxy = 0;
      let tl = [x0, y0, 1e9], br = [x0, y0, -1e9], tr = [x0, y0, -1e9], bl = [x0, y0, 1e9];
      while (sp) {
        const i = stack[--sp], x = i % w, y = (i - x) / w; order[area] = i; area++;
        if (x + y < tl[2]) tl = [x, y, x + y]; if (x + y > br[2]) br = [x, y, x + y]; if (x - y > tr[2]) tr = [x, y, x - y]; if (x - y < bl[2]) bl = [x, y, x - y]; sx += x; sy += y; sxx += x * x; syy += y * y; sxy += x * y;
        if (x < minx) minx = x; if (x > maxx) maxx = x; if (y < miny) miny = y; if (y > maxy) maxy = y;
        if (x > 0 && mask[i - 1] && !lab[i - 1]) { lab[i - 1] = nl; stack[sp++] = i - 1; }
        if (x < w - 1 && mask[i + 1] && !lab[i + 1]) { lab[i + 1] = nl; stack[sp++] = i + 1; }
        if (y > 0 && mask[i - w] && !lab[i - w]) { lab[i - w] = nl; stack[sp++] = i - w; }
        if (y < h - 1 && mask[i + w] && !lab[i + w]) { lab[i + w] = nl; stack[sp++] = i + w; }
      }
      const bw = maxx - minx + 1, bh = maxy - miny + 1, fill = area / (bw * bh), asp = bw / bh;
      if (area < w * h * 0.012 || area > w * h * 0.8 || fill < 0.4 || asp < 1.8 || asp > 8) continue;
      const mx = sx / area, my = sy / area, cxx = sxx / area - mx * mx, cyy = syy / area - my * my, cxy = sxy / area - mx * my;
      let ang = 0.5 * Math.atan2(2 * cxy, cxx - cyy); if (Math.abs(ang) > 0.5) ang = 0; // ignore implausible tilt (> ~29 deg)
      // robust edge lines of the blob: top/bottom per column, left/right per row, then their intersections
      const colT = new Int16Array(w).fill(-1), colB = new Int16Array(w).fill(-1), rowL = new Int16Array(h).fill(-1), rowR = new Int16Array(h).fill(-1);
      for (let k = 0; k < area; k++) { const i = order[k], x = i % w, y = (i - x) / w; if (colT[x] < 0 || y < colT[x]) colT[x] = y; if (y > colB[x]) colB[x] = y; if (rowL[y] < 0 || x < rowL[y]) rowL[y] = x; if (x > rowR[y]) rowR[y] = x; }
      const fit = (pts) => { // y = a + b*x, least squares with one outlier-rejection pass
        let use = pts; for (let pass = 0; pass < 2; pass++) {
          const n = use.length; if (n < 5) return null; let sx = 0, sy = 0, sxx = 0, sxy = 0;
          for (const [x, y] of use) { sx += x; sy += y; sxx += x * x; sxy += x * y; }
          const den = n * sxx - sx * sx; if (!den) return null; const b = (n * sxy - sx * sy) / den, a = (sy - b * sx) / n;
          const res = pts.map(([x, y]) => Math.abs(y - (a + b * x))), sd = Math.sqrt(res.reduce((t, r) => t + r * r, 0) / res.length) || 1;
          if (pass === 1) return { a, b };
          use = pts.filter((p, i) => res[i] <= 2 * sd);
        }
      };
      const cols = [], rows = [];
      for (let x = minx + Math.round(bw * 0.1); x <= maxx - Math.round(bw * 0.1); x++) if (colT[x] >= 0) cols.push(x);
      for (let y = miny + Math.round(bh * 0.15); y <= maxy - Math.round(bh * 0.15); y++) if (rowL[y] >= 0) rows.push(y);
      const top = fit(cols.map(x => [x, colT[x]])), bot = fit(cols.map(x => [x, colB[x]])), lef = fit(rows.map(y => [y, rowL[y]])), rig = fit(rows.map(y => [y, rowR[y]]));
      let quad = [tl, tr, br, bl].map(p => [p[0] / sc, p[1] / sc]);
      if (top && bot && lef && rig) { // x = lef.a + lef.b*y ; y = top.a + top.b*x  -> intersection
        const isect = (L, T) => { const y = (T.a + T.b * L.a) / (1 - T.b * L.b), x = L.a + L.b * y; return [x, y]; };
        const q = [isect(lef, top), isect(rig, top), isect(rig, bot), isect(lef, bot)];
        if (q.every(p => p[0] > -bw * 0.2 && p[0] < w + bw * 0.2 && p[1] > -bh && p[1] < h + bh)) quad = q.map(p => [p[0] / sc, p[1] / sc]);
      }
      const key = `${Math.round(minx / 8)}_${Math.round(miny / 8)}_${Math.round(bw / 8)}`;
      if (seenKey.has(key)) continue; seenKey.add(key);
      out.push({ quad, score: area * fill, x: minx / sc, y: miny / sc, w: bw / sc, h: bh / sc, ang });
    }
  }
  return out.sort((a, b) => b.score - a.score).slice(0, 4);
}
// perspective correction: map the plate quadrilateral (tl,tr,br,bl) to an upright rectangle
function warpQuad(bmp, quad, outW) {
  const d = (a, b) => Math.hypot(a[0] - b[0], a[1] - b[1]);
  const [tl, tr, br, bl] = quad;
  const wq = (d(tl, tr) + d(bl, br)) / 2, hq = (d(tl, bl) + d(tr, br)) / 2;
  const aspect = Math.min(6, Math.max(3, wq / hq)), outH = Math.round(outW / aspect);
  // slightly enlarge the quad around its centre so that characters at the border are kept
  const cx = quad.reduce((s, p) => s + p[0], 0) / 4, cy = quad.reduce((s, p) => s + p[1], 0) / 4;
  const q = quad.map(p => [cx + (p[0] - cx) * 1.03, cy + (p[1] - cy) * 1.06]);
  // homography dst(rect) -> src(quad), solved as 8x8 linear system
  const dst = [[0, 0], [outW, 0], [outW, outH], [0, outH]], A = [], B = [];
  for (let i = 0; i < 4; i++) {
    const [x, y] = dst[i], [u, v] = q[i];
    A.push([x, y, 1, 0, 0, 0, -u * x, -u * y]); B.push(u);
    A.push([0, 0, 0, x, y, 1, -v * x, -v * y]); B.push(v);
  }
  for (let i = 0; i < 8; i++) { // Gaussian elimination
    let p = i; for (let r = i + 1; r < 8; r++) if (Math.abs(A[r][i]) > Math.abs(A[p][i])) p = r;
    [A[i], A[p]] = [A[p], A[i]]; [B[i], B[p]] = [B[p], B[i]];
    if (Math.abs(A[i][i]) < 1e-9) return null;
    for (let r = i + 1; r < 8; r++) { const f = A[r][i] / A[i][i]; for (let c = i; c < 8; c++) A[r][c] -= f * A[i][c]; B[r] -= f * B[i]; }
  }
  const hh = new Array(8); for (let i = 7; i >= 0; i--) { let s = B[i]; for (let c = i + 1; c < 8; c++) s -= A[i][c] * hh[c]; hh[i] = s / A[i][i]; }
  const k = Math.min(1, 2600 / Math.max(bmp.width, bmp.height)), sw = Math.round(bmp.width * k), sh = Math.round(bmp.height * k);
  const sc = document.createElement('canvas'); sc.width = sw; sc.height = sh;
  const sg = sc.getContext('2d', { willReadFrequently: true }); sg.drawImage(bmp, 0, 0, sw, sh);
  const sd = sg.getImageData(0, 0, sw, sh).data;
  const oc = document.createElement('canvas'); oc.width = outW; oc.height = outH;
  const og = oc.getContext('2d'), od = og.createImageData(outW, outH);
  for (let y = 0; y < outH; y++) for (let x = 0; x < outW; x++) {
    const den = hh[6] * x + hh[7] * y + 1, u = ((hh[0] * x + hh[1] * y + hh[2]) / den) * k, v = ((hh[3] * x + hh[4] * y + hh[5]) / den) * k;
    const x0 = Math.floor(u), y0 = Math.floor(v), o = (y * outW + x) * 4;
    if (x0 < 0 || y0 < 0 || x0 >= sw - 1 || y0 >= sh - 1) { od.data[o] = od.data[o + 1] = od.data[o + 2] = 255; od.data[o + 3] = 255; continue; }
    const fx = u - x0, fy = v - y0, i00 = (y0 * sw + x0) * 4, i10 = i00 + 4, i01 = i00 + sw * 4, i11 = i01 + 4;
    for (let c = 0; c < 3; c++) od.data[o + c] = sd[i00 + c] * (1 - fx) * (1 - fy) + sd[i10 + c] * fx * (1 - fy) + sd[i01 + c] * (1 - fx) * fy + sd[i11 + c] * fx * fy;
    od.data[o + 3] = 255;
  }
  og.putImageData(od, 0, 0);
  return oc;
}
// crop (optionally rotated to level the text) from the bitmap
function cropRect(bmp, r, levelled) {
  const mx = r.w * 0.04, my = r.h * 0.12, cw = r.w + 2 * mx, ch = r.h + 2 * my, cx = r.x + r.w / 2, cy = r.y + r.h / 2;
  const c = document.createElement('canvas');
  if (!levelled || !r.ang) { c.width = Math.round(cw); c.height = Math.round(ch); c.getContext('2d').drawImage(bmp, r.x - mx, r.y - my, cw, ch, 0, 0, c.width, c.height); return c; }
  c.width = Math.round(cw * 1.08); c.height = Math.round(ch * 1.25);
  const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
  g.translate(c.width / 2, c.height / 2); g.rotate(-r.ang); g.drawImage(bmp, -cx, -cy);
  return c;
}

// ISO 3779 check digit (mandatory in North America only): a pass is strong evidence for a correct OCR reading
function vinCheckOk(v) {
  if (v.length !== 17) return false;
  const val = { A: 1, B: 2, C: 3, D: 4, E: 5, F: 6, G: 7, H: 8, J: 1, K: 2, L: 3, M: 4, N: 5, P: 7, R: 9, S: 2, T: 3, U: 4, V: 5, W: 6, X: 7, Y: 8, Z: 9 };
  const wt = [8, 7, 6, 5, 4, 3, 2, 10, 0, 9, 8, 7, 6, 5, 4, 3, 2]; let sum = 0;
  for (let i = 0; i < 17; i++) { const ch = v[i], n = /[0-9]/.test(ch) ? +ch : val[ch]; if (n === undefined) return false; sum += n * wt[i]; }
  const r = sum % 11; return v[8] === (r === 10 ? 'X' : String(r));
}
// quick passes used by the live auto-scan: value -> cost (lower = more trustworthy)
async function plateCandidatesFromBitmap(bmp) {
  const res = new Map();
  for (const r of findPlateRects(bmp).slice(0, 2)) {
    for (const lv of ['warp', true]) {
      if (lv !== 'warp' && res.size) break; // perspective-corrected reading is enough; levelled crop only as fallback
      const cv = lv === 'warp' ? warpQuad(bmp, r.quad, 1200) : cropRect(bmp, r, lv); if (!cv) continue;
      for (const bin of [true, false]) {
        const text = await ocrSource(cv, cv.width, cv.height, 'plate', { line: true, bin });
        let cs = candidates('plate', text, true, true); const costs = candidates.costs;
        cs = cs.filter(v => !cs.some(x => x !== v && x.includes(v)));
        cs.forEach(v => { const c = (costs.get(v) ?? 0) - 0.3; if (!(res.get(v) <= c)) res.set(v, c); });
      }
    }
  }
  if (!res.size) { // no plate-shaped blob (e.g. coloured / dirty plate): generic text-line regions
    let n = 0;
    for (const r of findTextRegions(bmp, 2.2, 6.5, 5)) {
      const cv = document.createElement('canvas'); cv.width = Math.round(r.w); cv.height = Math.round(r.h);
      cv.getContext('2d').drawImage(bmp, r.x, r.y, r.w, r.h, 0, 0, cv.width, cv.height);
      const text = await ocrSource(cv, cv.width, cv.height, 'plate', { line: true });
      let cs = candidates('plate', text, true, true); const costs = candidates.costs;
      cs = cs.filter(v => !cs.some(x => x !== v && x.includes(v)));
      cs.forEach(v => { const c = (costs.get(v) ?? 0) + 0.3; if (!(res.get(v) <= c)) res.set(v, c); });
      if (++n >= 5) break;
    }
  }
  return res;
}
async function vinCandidatesFromBitmap(bmp) {
  const res = new Map();
  let i = 0;
  for (const r of [...findTextBands(bmp, 5, 3), ...findTextRegions(bmp, 5, 16, 3, 0.6)]) {
    const cv = document.createElement('canvas'); cv.width = Math.round(r.w); cv.height = Math.round(r.h);
    cv.getContext('2d').drawImage(bmp, r.x, r.y, r.w, r.h, 0, 0, cv.width, cv.height);
    for (const invert of ++i <= 3 ? [false, true] : [false]) {
      const text = await ocrSource(cv, cv.width, cv.height, 'vin', { line: true, invert });
      console.debug('region auto-vin', i, Math.round(r.x), Math.round(r.y), Math.round(r.w), Math.round(r.h), JSON.stringify(text));
      const cs = candidates('vin', text, true, true);
      cs.forEach(v => { const c = vinCheckOk(v) ? -0.5 : 0; if (!(res.get(v) <= c)) res.set(v, c); });
      if (cs.length) break;
    }
  }
  if (!res.size) { // nothing in the located lines: read the whole frame once (small cost penalty)
    const full = await ocrSource(bmp, bmp.width, bmp.height, 'vin', {});
    candidates('vin', full, true, true).forEach(v => res.set(v, (vinCheckOk(v) ? -0.5 : 0) + 0.3));
  }
  return res;
}

async function locateAndRead(field, blob) {
  const bmp = await createImageBitmap(blob, { imageOrientation: 'from-image' });
  try {
    const [aMin, aMax] = field === 'vin' ? [5, 16] : [2.2, 6.5];
    let i = 0; const found = new Map(), votes = new Map();
    if (field === 'plate') { // 1) bright plate-shaped blobs (levelled, binarised), 2) generic text-line regions below
      const rects = findPlateRects(bmp); let k = 0;
      for (const r of rects) {
        toast(t('lookingPlate', { label: LABEL[field], k: ++k, n: rects.length }), 60000);
        for (const lv of ['warp', true, false]) {
          const cv = lv === 'warp' ? warpQuad(bmp, r.quad, 1400) : cropRect(bmp, r, lv);
          if (!cv) continue;
          for (const o of [{ bin: true }, { bin: false }]) {
            const text = await ocrSource(cv, cv.width, cv.height, field, { line: true, ...o });
            console.debug('region plate', k, lv, o.bin, JSON.stringify(text));
            let cs = candidates(field, text, true, true); const costs = candidates.costs;
            cs = cs.filter(v => !cs.some(x => x !== v && x.includes(v)));
            cs.forEach(v => { const c = (costs.get(v) ?? 0) - 0.3; votes.set(v, (votes.get(v) || 0) + 1); if (!(found.get(v) <= c)) found.set(v, c); });
          }
        }
      }
    }
    const regs = field === 'vin' ? [...findTextBands(bmp, 5, 4), ...findTextRegions(bmp, aMin, aMax, 12, 0.6)] : findTextRegions(bmp, aMin, aMax, 10, 0.3);
    for (const r of regs) {
      toast(t('lookingGeneric', { label: LABEL[field], i: ++i, n: regs.length }), 60000);
      const c = document.createElement('canvas'); c.width = Math.round(r.w); c.height = Math.round(r.h);
      c.getContext('2d').drawImage(bmp, r.x, r.y, r.w, r.h, 0, 0, c.width, c.height);
      for (const invert of i <= 3 ? [false, true] : [false]) {
        const text = await ocrSource(c, c.width, c.height, field, { line: true, invert });
        console.debug('region', i, Math.round(r.x), Math.round(r.y), Math.round(r.w), Math.round(r.h), invert, JSON.stringify(text));
        let cs = candidates(field, text, true, true);
        const costs = candidates.costs;
        cs = cs.filter(v => !cs.some(o => o !== v && o.includes(v))); // fragments of a longer reading are not separate candidates
        if (cs.length) { cs.forEach(v => { const c = costs.get(v) ?? 0; votes.set(v, (votes.get(v) || 0) + 1); if (!(found.get(v) <= c)) found.set(v, c); }); break; }
      }
    }
    if (![...found.values()].some(c => c === 0)) { // nothing certain from the located lines: also read the whole picture
      toast(t('readingAll'), 60000);
      const full = await ocrSource(bmp, bmp.width, bmp.height, field, {});
      console.debug('region full', JSON.stringify(full));
      const cs = candidates(field, full, true, false);
      cs.forEach(v => { const c = (candidates.costs.get(v) ?? 0) + 0.5; if (!(found.get(v) <= c)) found.set(v, c); });
    }
    if (found.size) {
      hideToast();
      // lower cost first; a value read in several regions is more trustworthy
      const lev = (a, b) => { const d = Array.from({ length: a.length + 1 }, (_, i) => [i, ...Array(b.length).fill(0)]); for (let j = 1; j <= b.length; j++) d[0][j] = j; for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); return d[a.length][b.length]; };
      // support = same reading in several regions + near-identical readings (1 character apart) from other regions
      const support = v => (votes.get(v) || 1) - 1 + [...found.keys()].filter(u => u !== v && lev(u, v) <= 1).length;
      const truncated = v => [...found.keys()].some(u => u !== v && u.includes(v)); // part of a longer reading
      const rk = ([v, c]) => c - 0.3 * Math.min(support(v), 3) + (truncated(v) ? 0.6 : 0);
      const ranked = [...found.entries()].sort((a, b) => rk(a) - rk(b));
      const best = ranked[0];
      let v = best[0];
      if (ranked.length > 1 && !(best[1] === 0 && ranked[1][1] > 0 && (votes.get(best[0]) || 0) >= 1 && rk(ranked[1]) - rk(best) >= 0.5)) v = await chooser(t('chooseVal', { label: LABEL[field] }), ranked.slice(0, 8).map(r => r[0]));
      if (v) setField(field, v, t('ocrNote'));
      return true;
    }
  } finally { bmp.close?.(); }
  return false;
}

/* ----------------------------------------------------------- scan UI flow */
let scanState = null;
function chooser(title, values) {
  return new Promise(res => {
    $('#chooserTitle').textContent = title;
    $('#chooserList').innerHTML = values.map((v, i) => `<li><button data-i="${i}">${esc(v)}</button></li>`).join('');
    const box = $('#chooser'); box.classList.remove('hidden');
    const done = v => { box.classList.add('hidden'); $('#chooserList').onclick = null; $('#chooserCancel').onclick = null; res(v); };
    $('#chooserList').onclick = e => { const b = e.target.closest('button'); if (b) done(values[+b.dataset.i]); };
    $('#chooserCancel').onclick = () => done(null);
  });
}
function setField(field, value, note) {
  const el = F[field](); el.value = field === 'vin' ? normVin(value) : field === 'plate' ? normPlate(value) : value; el.dispatchEvent(new Event('input'));
  if (note) toast(note);
}

async function resolveValue(field, texts, fromOcr, strict = false) {
  // texts: array of strings (barcode payloads, or [ocrText])
  let cands = [];
  texts.forEach(t => candidates(field, t, fromOcr, strict).forEach(c => !cands.includes(c) && cands.push(c)));
  if (!cands.length && !fromOcr) { // barcode without matching pattern -> use raw payload
    cands = texts.map(t => t.trim()).filter(Boolean);
  }
  if (!cands.length && fromOcr) {
    const words = [...new Set((texts[0] || '').toUpperCase().split(/[^A-Z0-9\-/]+/).filter(w => w.length >= 4))].slice(0, 20);
    if (!words.length) { toast(t('nothingRecog')); return; }
    const pick = await chooser(t('pickText', { label: LABEL[field] }), words);
    if (pick) setField(field, pick);
    return;
  }
  let v = cands[0];
  if (cands.length > 1) v = await chooser(t('chooseVal', { label: LABEL[field] }), cands);
  if (v) setField(field, v, fromOcr ? t('ocrNote') : t('codeScanned'));
}

async function handleImageForField(field, blob, opts = {}) {
  if (field === 'auto') { for (const f of ['vin', 'plate']) await handleImageForField(f, blob, opts); return; }
  try {
    toast(t('readingPic'), 60000);
    let texts = [];
    try { texts = await decodeBarcodeBlob(blob); } catch (e) { console.warn('barcode', e); }
    if (texts.length) { hideToast(); await resolveValue(field, texts, false); return; }
    if (!CFG.ocr.enabled) { toast(t('noCode')); return; }
    if (field === 'vin' || field === 'plate') { toast(t('searchingPic', { label: LABEL[field] }), 60000); if (await locateAndRead(field, blob)) return; }
    toast(t('readingAll'), 60000);
    let text = await ocrBlob(blob, field, opts);
    if (!candidates(field, text, true).length) { const t2 = await ocrBlob(blob, field, { ...opts, invert: true }); if (candidates(field, t2, true).length) text = t2; } // light text on dark background
    hideToast();
    await resolveValue(field, [text], true);
    if (field === 'serviceOrder' && !F.serviceOrderDate().value) {
      const d = findDate(text);
      if (d) { F.serviceOrderDate().value = d; toast(t('dateTaken'), 5000); }
    }
  } catch (e) { toast(t('recogFail', { m: e.message }), 6000); }
}

const NATIVE_FMT = { QRCode: 'qr_code', Code128: 'code_128', Code39: 'code_39', Code93: 'code_93', DataMatrix: 'data_matrix', EAN13: 'ean_13', EAN8: 'ean_8', ITF: 'itf', PDF417: 'pdf417', Aztec: 'aztec' };
async function startScan(field) {
  const ov = $('#scanner'), video = $('#scanVideo'), msg = $('#scanMsg');
  $('.scanframe').classList.add('hidden');
  ov.classList.remove('hidden'); msg.textContent = t('pointCam');
  scanState = { field, stop: false, stream: null, video, paused: false };
  const close = () => {
    scanState.stop = true; scanState.stream?.getTracks().forEach(t => t.stop()); video.srcObject = null; ov.classList.add('hidden');
  };
  scanState.close = close;
  try {
    if (!navigator.mediaDevices?.getUserMedia) throw new Error(t('noCamApi'));
    const Z = await zx();
    // native detector (Android Chrome etc.) is fast and good with 1D codes; zxing is the fallback / iOS
    let native = null;
    if ('BarcodeDetector' in window) {
      try { const sup = await BarcodeDetector.getSupportedFormats(); const f = CFG.scan.barcodeFormats.map(x => NATIVE_FMT[x]).filter(x => x && sup.includes(x)); if (f.length) native = new BarcodeDetector({ formats: f }); } catch { /* ignore */ }
    }
    scanState.stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: { ideal: 'environment' }, width: { ideal: 2560 }, height: { ideal: 1440 } }, audio: false });
    video.srcObject = scanState.stream; await video.play();
    const track = scanState.stream.getVideoTracks()[0];
    try { await track.applyConstraints({ advanced: [{ focusMode: 'continuous' }] }); } catch { /* not supported */ }
    // torch and zoom (Android Chrome) - helpful for windshield VIN plates
    const caps = track.getCapabilities?.() || {};
    $('#scanTorch').classList.toggle('hidden', !caps.torch);
    $('#scanZoom').classList.toggle('hidden', !caps.zoom);
    if (caps.zoom) { const z = $('#scanZoom'); z.min = caps.zoom.min; z.max = Math.min(caps.zoom.max, 8); z.step = caps.zoom.step || 0.1; z.value = caps.zoom.min; z.oninput = () => track.applyConstraints({ advanced: [{ zoom: +z.value }] }).catch(() => {}); }
    let torchOn = false; $('#scanTorch').onclick = () => { torchOn = !torchOn; track.applyConstraints({ advanced: [{ torch: torchOn }] }).catch(() => {}); };
    const c = document.createElement('canvas'), g = c.getContext('2d', { willReadFrequently: true });
    let frames = 0;
    const want = field === 'auto' ? ['vin', 'plate'] : (field === 'vin' || field === 'plate') ? [field] : [];
    const done = {}, agg = { vin: new Map(), plate: new Map() }, asked = {};
    let rounds = 0, busy = false;
    const label = () => want.length ? t('lookingFor', { list: want.map(f => `${LABEL[f]} ${done[f] ? '✓ ' + F[f]().value : '…'}`).join(' · ') }) : t('scanningCode');
    const finishIfDone = () => { if (want.length && want.every(f => done[f])) close(); };
    const found = async texts => {
      if (field === 'auto') { // route a barcode to the VIN field; keep scanning for the plate
        const vc = texts.flatMap(t => candidates('vin', t, false));
        if (vc.length && !done.vin) { done.vin = true; setField('vin', vc[0], 'VIN from barcode'); navigator.vibrate?.(60); finishIfDone(); }
        return;
      }
      const f = scanState.field; close(); navigator.vibrate?.(60); await resolveValue(f, texts, false);
    };
    // automatic text reading (no button): plate / VIN found in the live picture, filled when the same value is read twice
    const round = async () => {
      if (busy || scanState?.stop || scanState?.paused || !video.videoWidth || !want.length || CFG.scan.autoText === false) return;
      busy = true; rounds++;
      try {
        const bmp = await createImageBitmap(video);
        for (const f of want) {
          if (done[f] || scanState.stop) continue;
          const res = f === 'plate' ? await plateCandidatesFromBitmap(bmp) : await vinCandidatesFromBitmap(bmp);
          for (const [v, c] of res) { const a = agg[f].get(v) || { cost: c, hits: 0 }; a.hits++; a.cost = Math.min(a.cost, c); agg[f].set(v, a); }
          const ranked = [...agg[f].entries()].map(([v, a]) => ({ v, a, rk: a.cost - 0.4 * Math.min(a.hits, 4) })).sort((x, y) => x.rk - y.rk);
          if (!ranked.length) continue;
          const b = ranked[0], second = ranked[1];
          const stable = (b.a.hits >= 2 || (f === 'vin' && vinCheckOk(b.v))) && (!second || second.rk - b.rk >= 0.5);
          if (stable) { done[f] = true; setField(f, b.v, t('recogAuto', { label: LABEL[f] })); navigator.vibrate?.(60); }
          else if (!asked[f] && rounds >= 3 && (b.a.hits >= 2 || rounds >= 5)) { // several plausible readings: let the user pick
            asked[f] = true; scanState.paused = true;
            const v = await chooser(t('chooseVal', { label: LABEL[f] }), ranked.slice(0, 6).map(x => x.v));
            scanState.paused = false; if (v) { done[f] = true; setField(f, v); }
          }
        }
        bmp.close?.(); finishIfDone();
        if (field === 'auto' && Object.values(done).some(Boolean) && !scanState.closeTimer) scanState.closeTimer = setTimeout(() => { if (!scanState?.stop) close(); }, 8000); // one of them found, the other not in view: stop after a while
      } catch (e) { console.warn('auto', e); } finally { busy = false; }
    };
    const autoLoop = async () => { if (scanState?.stop) return; await round(); setTimeout(autoLoop, 300); };
    autoLoop();
    const tick = async () => {
      if (scanState?.stop) return;
      if (video.videoWidth && !scanState.paused) {
        frames++;
        msg.textContent = `${label()}  (${video.videoWidth}×${video.videoHeight}, ${frames})`;
        try {
          let texts = [];
          if (native) texts = (await native.detect(video)).map(x => x.rawValue).filter(Boolean);
          if (!texts.length) {
            const k = Math.min(1, 1600 / video.videoWidth); c.width = Math.round(video.videoWidth * k); c.height = Math.round(video.videoHeight * k);
            g.drawImage(video, 0, 0, c.width, c.height);
            texts = (await Z.readBarcodes(g.getImageData(0, 0, c.width, c.height), { formats: CFG.scan.barcodeFormats, tryHarder: true, maxNumberOfSymbols: 3 })).map(x => x.text).filter(Boolean);
          }
          if (texts.length && !scanState.stop) { await found(texts); if (field !== 'auto') return; }
        } catch (e) { console.warn(e); }
      }
      setTimeout(tick, CFG.scan.scanIntervalMs || 250);
    };
    tick();
  } catch (e) {
    msg.textContent = t('liveUnavail', { m: e.message || e });
  }
}
// OCR of the part of the live picture inside the white frame (e.g. licence plate)
async function snapText() {
  if (!scanState?.video?.videoWidth) return toast(t('camNotReady'));
  const v = scanState.video;
  const c = document.createElement('canvas'); c.width = v.videoWidth; c.height = v.videoHeight;
  c.getContext('2d').drawImage(v, 0, 0);
  const blob = await new Promise(r => c.toBlob(r, 'image/png'));
  const f = scanState.field; scanState.close(); scanState = null;
  await handleImageForField(f, blob); // finds the plate / VIN anywhere in the frame
}
function pickImageForScan(input) {
  if (!scanState) return;
  const f = scanState.field; scanState.pendingField = f; input.value = ''; input.click();
}
async function onScanImage(e) {
  const file = e.target.files[0]; e.target.value = '';
  const f = scanState?.pendingField; if (!file || !f) return;
  scanState.close(); scanState = null;
  await handleImageForField(f, file);
}

/* ------------------------------------------------------------------ search */
const sq = s => s.replace(/'/g, "''");
// Server-side filter (exact/prefix on indexed columns) + client-side "contains" for VIN / plate / service order (full-text).
function buildQuery() {
  const C = CFG.columns, parts = [], contains = [];
  const full = CFG.search.fulltext !== false;
  const vin = normVin($('#sVin').value), plate = normPlate($('#sPlate').value), so = normSo($('#sSo').value);
  if (vin) { if (vin.length === 17 || !full) parts.push(vin.length === 17 ? `fields/${C.vin} eq '${sq(vin)}'` : `startswith(fields/${C.vin},'${sq(vin)}')`); else contains.push([C.vin, vin]); }
  if (plate) { if (!full) parts.push(`startswith(fields/${C.plate},'${sq(plate)}')`); else contains.push([C.plate, plate]); }
  const ft = $('#sType').value; if (ft) parts.push(`fields/${C.fileType} eq '${sq(ft)}'`);
  if (so) { if (!full) parts.push(`startswith(fields/${C.serviceOrder},'${sq(so)}')`); else contains.push([C.serviceOrder, so]); }
  const from = $('#sFrom').value, to = $('#sTo').value;
  if (from && !to) parts.push(`fields/${C.serviceOrderDateKey} eq '${from}'`);
  else { if (from) parts.push(`fields/${C.serviceOrderDateKey} ge '${from}'`); if (to) parts.push(`fields/${C.serviceOrderDateKey} le '${to}'`); }
  return { filter: parts.join(' and '), contains };
}
async function doSearch(e) {
  e?.preventDefault();
  const st = $('#searchStatus'), out = $('#results');
  const { filter, contains } = buildQuery();
  if (!filter && !contains.length) { st.textContent = t('searchNeed'); return; }
  if (!navigator.onLine) { st.textContent = t('searchOnline'); return; }
  if (!account) { st.textContent = t('searchSignIn'); return; }
  st.textContent = t('searching'); out.innerHTML = ''; $('#searchBtn').disabled = true;
  try {
    if (DEMO()) { renderResults((await demoSearch()).slice(0, CFG.search.maxResults), false); return; }
    const driveId = await getDriveId(), C = CFG.columns, S = CFG.search;
    const sel = [C.vin, C.plate, C.serviceOrder, C.serviceOrderDateKey, C.uploadDate, C.fileType].filter(Boolean).join(',');
    let url = `/drives/${driveId}/list/items?$expand=fields($select=${sel}),driveItem($select=id,name,webUrl,size,file)` + (filter ? `&$filter=${encodeURIComponent(filter)}` : '') + `&$top=${S.pageSize}`;
    const rows = []; let scanned = 0, truncated = false;
    const maxScan = S.maxScanItems || 20000;
    while (url) {
      const r = await graph(url, { headers: { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' } });
      scanned += r.value.length;
      for (const x of r.value) {
        if (!x.driveItem?.file) continue;
        const f = x.fields || {};
        if (contains.every(([col, v]) => String(f[col] || '').toUpperCase().includes(v))) rows.push(x);
      }
      url = r['@odata.nextLink'] || '';
      if (contains.length) st.textContent = t('searchingProg', { s: scanned, f: rows.length });
      if (rows.length >= S.maxResults) { truncated = !!url; break; }
      if (scanned >= maxScan && url) { truncated = true; break; }
    }
    renderResults(rows.slice(0, S.maxResults), truncated);
  } catch (ex) {
    st.textContent = ex.isAuth ? t('sessionExpSearch') : isNetErr(ex) ? t('netErr') : t('searchFail', { m: ex.message });
  } finally { $('#searchBtn').disabled = false; }
}
let lastResults = null;
function renderResults(rows, more) {
  lastResults = [rows, more];
  const C = CFG.columns, groups = new Map();
  for (const r of rows) {
    const f = r.fields || {};
    const g = { vin: f[C.vin] || '', plate: f[C.plate] || '', so: f[C.serviceOrder] || '', date: f[C.serviceOrderDateKey] || '' };
    const k = [g.vin, g.plate, g.so, g.date].join('|');
    if (!groups.has(k)) groups.set(k, { ...g, files: [] });
    groups.get(k).files.push({ ...r.driveItem, ftype: f[C.fileType] || '' });
  }
  const list = [...groups.values()].sort((a, b) => b.date.localeCompare(a.date) || a.so.localeCompare(b.so));
  $('#searchStatus').textContent = rows.length ? t('resultSummary', { n: rows.length, g: list.length }) + (more ? t('moreResults') : '') : t('noFiles');
  const chip = (t, v, f) => v ? `<span class="chip" data-f="${f}" data-v="${esc(v)}">${t} ${esc(f === 'date' ? fmtDate(v) : v)}</span>` : '';
  $('#results').innerHTML = list.map(g =>
    `<div class="group"><h3>${chip(t('chipSo'), g.so, 'so')}${chip('VIN', g.vin, 'vin')}${chip(t('chipPlate'), g.plate, 'plate')}${chip('', g.date, 'date')}</h3><ul class="files">` +
    g.files.sort((a, b) => a.name.localeCompare(b.name)).map(d =>
      `<li><a href="${esc(d.webUrl)}" target="_blank" rel="noopener"><div class="ico">${fileIcon(d.file?.mimeType, d.name)}</div><div class="meta"><b>${esc(d.name)}</b><span>${d.ftype ? esc(d.ftype) + ' · ' : ''}${fmtSize(d.size || 0)}</span></div></a></li>`).join('') +
    '</ul></div>').join('');
}

/* ----------------------------------------------------------------- startup */
function showTab(t) {
  $$('.tab').forEach(s => s.classList.toggle('hidden', s.id !== 'tab-' + t));
  $$('nav button').forEach(b => b.classList.toggle('active', b.dataset.tab === t));
  if (t === 'queue') renderQueue();
}
function langOptions() {
  const sel = $('#langSel'); if (!sel) return;
  if (!sel.options.length) sel.innerHTML = I18N.LANGS.map(l => `<option value="${l.code}">${l.short}</option>`).join('');
  sel.value = I18N.lang;   // options are built once, so the native picker is never disturbed
}
function relang() {
  I18N.apply(); langOptions();
  renderAuth(); netState(); vinHint();
  if (CFG) {
    document.title = CFG.ui.appTitle;
    const bs = $('#batchType').value, ss = $('#sType').value;
    $('#batchType').innerHTML = typeOptions(bs, t('typeChoose')); $('#sType').innerHTML = typeOptions(ss, t('typeAny'));
    $('#uploadDateView').value = fmtDate(ymd());
    if (DEMO()) banner(t('demoBanner'));
    renderPending(); renderQueue();
    if (lastResults && $('#results').innerHTML) renderResults(...lastResults);
  }
}
function netState() {
  const b = $('#netBadge'); const on = navigator.onLine;
  b.textContent = on ? t('online') : t('offline'); b.className = 'badge ' + (on ? 'online' : 'offline');
}

function wire() {
  langOptions();
  $('#langSel').onchange = e => { I18N.set(e.target.value); relang(); };
  $$('nav button').forEach(b => b.onclick = () => showTab(b.dataset.tab));
  $('#authBtn').onclick = () => (account ? signOut() : signIn()).catch(e => toast(e.message));
  $('#form').onsubmit = onSave;
  $('#clearBtn').onclick = resetForm;
  $('#vin').oninput = e => { const p = e.target.selectionStart; e.target.value = normVin(e.target.value); vinHint(); };
  $('#plate').oninput = e => { e.target.value = e.target.value.toUpperCase(); };
  $('#serviceOrder').oninput = e => { e.target.value = e.target.value.toUpperCase(); };
  const autoBtn = $('#autoScanBtn'); if (autoBtn) autoBtn.onclick = () => startScan('auto'); // button is commented out in index.html
  $$('.scanbtn').forEach(b => b.onclick = () => startScan(b.dataset.field));
  $('#scanCancel').onclick = () => { scanState?.close(); scanState = null; };
  $('#scanSnap').onclick = snapText;
  $('#scanOcrCam').onclick = () => pickImageForScan($('#inOcrCamera'));
  $('#scanOcrGal').onclick = () => pickImageForScan($('#inOcrGallery'));
  $('#inOcrCamera').onchange = onScanImage; $('#inOcrGallery').onchange = onScanImage;

  $('#btnCamera').onclick = () => $('#inCamera').click();
  $('#btnGallery').onclick = () => $('#inGallery').click();
  $('#btnFiles').onclick = () => $('#inFiles').click();
  $('#inCamera').onchange = async e => { await addFiles([...e.target.files], true); e.target.value = ''; };
  $('#inGallery').onchange = async e => { await addFiles([...e.target.files]); e.target.value = ''; };
  $('#inFiles').onchange = async e => { await addFiles([...e.target.files]); e.target.value = ''; };
  $('#batchType').innerHTML = typeOptions('', t('typeChoose'));
  $('#sType').innerHTML = typeOptions('', t('typeAny'));
  $('#batchType').onchange = e => { batchDefault = e.target.value; if (batchDefault) { pending.forEach(p => p.fileType = batchDefault); renderPending(); } };
  $('#pending').onchange = e => { const s = e.target.closest('.ftype'); if (s) pending[+s.dataset.i].fileType = s.value; };
  $('#pending').onclick = e => { const li = e.target.closest('li'); if (e.target.closest('[data-act=rm]') && li) { const [p] = pending.splice(+li.dataset.i, 1); p.url && URL.revokeObjectURL(p.url); renderPending(); } };

  $('#queueList').onclick = async e => {
    const li = e.target.closest('li'), act = e.target.closest('button')?.dataset.act; if (!li || !act) return;
    const id = +li.dataset.id;
    if (act === 'del') { if (confirm(t('confirmRemove'))) { await DB.del(id); renderQueue(); } }
    if (act === 'retry') { const it = (await DB.all()).find(x => x.id === id); if (it) { it.retry = true; it.status = 'pending'; await DB.put(it); processQueue(); } }
  };
  $('#uploadNowBtn').onclick = async () => {
    for (const it of await DB.all()) if (it.status === 'error') { it.retry = true; it.status = 'pending'; await DB.put(it); }
    if (!account && msalApp) return signIn();
    processQueue();
  };

  $('#demoClear').onclick = async () => { if (confirm(t('confirmDemo'))) { await DB.demoClear(); toast(t('demoCleared')); } };
  $('#searchForm').onsubmit = doSearch;
  $('#searchClear').onclick = () => { $('#searchForm').reset(); $('#results').innerHTML = ''; $('#searchStatus').textContent = ''; };
  $('#results').onclick = e => {
    const c = e.target.closest('.chip'); if (!c) return;
    $('#searchForm').reset(); const v = c.dataset.v;
    ({ so: () => $('#sSo').value = v, vin: () => $('#sVin').value = v, plate: () => $('#sPlate').value = v, date: () => $('#sFrom').value = v })[c.dataset.f]();
    doSearch();
  };
  window.addEventListener('online', () => { netState(); processQueue(); refreshFileTypes(); });
  window.addEventListener('offline', netState);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) processQueue(); });
}

async function main() {
  I18N.init(); netState();
  try { CFG = await loadConfig(); } catch (e) { banner(t('cfgLoadErr', { m: e.message })); return; }
  I18N.init(CFG.ui.defaultLanguage); relang(); document.title = CFG.ui.appTitle; $('#appTitle').textContent = CFG.ui.appTitle;
  $('meta[name=theme-color]').content = CFG.ui.themeColor;
  try { const t = JSON.parse(localStorage.getItem(TYPES_KEY) || 'null'); if (t?.length) { CFG.fileTypes.values = withFallback(t); typesFromSP = true; } else CFG.fileTypes.values = withFallback(CFG.fileTypes.values); } catch { /* ignore */ }
  $('#inFiles').accept = CFG.files.accept || '*/*';
  $('#uploadDateView').value = fmtDate(ymd());
  wire(); renderPending();
  navigator.storage?.persist?.();
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('sw.js').then(() => navigator.serviceWorker.ready).then(reg => {
      if (navigator.onLine) reg.active?.postMessage('warm-offline');
    }).catch(console.warn);
  }
  await initAuth();
  refreshFileTypes();
  await renderQueue();
  if (CFG.offline.autoUploadOnStart) processQueue();
}
main();
window.CarFilesDebug = { findPlateRects, warpQuad, cropRect, ocrSource, findTextRegions, getOcr }; // test hook

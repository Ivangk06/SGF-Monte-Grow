/* Monte Growshop · sincronización y respaldos en Google Drive.
   Carpeta "Monte Growshop" en el Drive de la cuenta vinculada:
   - datos.json.gz ........ base completa (se compacta una vez por día)
   - cambios-AAAA-MM-DD-<dispositivo>.json ... cambios del día de cada dispositivo
   - Respaldos/respaldo-AAAA-MM-DD.json.gz ... copia diaria (se guardan 90 días)
   - Respaldos/respaldo-mensual-AAAA-MM.xlsx ... Excel completo al iniciar cada mes */
(function () {
  'use strict';
  const ST = window.MGStore, LS = ST.LS;
  const SCOPE = 'https://www.googleapis.com/auth/drive.file';
  const API = 'https://www.googleapis.com/drive/v3', UP = 'https://www.googleapis.com/upload/drive/v3';
  const FOLDER = 'Monte Growshop', BKF = 'Respaldos', SNAP = 'datos.json.gz', KEEP_DAYS = 90, JOURNAL_DAYS = 3;
  const POLL = 20000;

  const S = { status: 'off', msg: '', busy: false, cur: null, next: null, token: LS.get('tok', null), reqP: null, lastAuto: 0 };
  const listeners = new Set(), backupL = new Set();
  const today = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  const clientId = () => String(LS.get('clientId', '') || (window.MG_CONFIG || {}).googleClientId || '').trim();
  const pendMap = () => LS.get('pend', {});
  function info() {
    return {
      linked: !!LS.get('linked'), email: LS.get('email', ''), status: S.status, msg: S.msg,
      lastSync: LS.get('lastSync', 0), lastBackup: LS.get('lastBackup', ''), pending: Object.keys(pendMap()).length,
      clientId: clientId(), online: navigator.onLine, busy: S.busy, dev: ST.DEV
    };
  }
  function emit() { const i = info(); listeners.forEach(f => { try { f(i); } catch (e) { console.error(e); } }); }
  function setStatus(s, m) { S.status = s; S.msg = m || ''; emit(); }

  /* cambios locales pendientes de subir: {clave: contador} */
  let seq = LS.get('seq', 0);
  ST.onWrite((c, id) => { const p = pendMap(); p[c + '/' + id] = ++seq; LS.set('seq', seq); LS.set('pend', p); emit(); kick(4000); });

  /* ---------- acceso a Google ---------- */
  let gisP = null, tc = null, tcCid = '';
  const waiters = [];
  function loadGIS() {
    if (window.google && google.accounts && google.accounts.oauth2) return Promise.resolve();
    return gisP || (gisP = new Promise((res, rej) => {
      const s = document.createElement('script'); s.src = 'https://accounts.google.com/gsi/client'; s.async = true;
      s.onload = () => res(); s.onerror = () => { gisP = null; rej(new Error('No se pudo cargar el acceso de Google. Revisá la conexión a internet.')); };
      document.head.appendChild(s);
    }));
  }
  function tokenClient() {
    if (tc && tcCid === clientId()) return tc;
    tcCid = clientId();
    tc = google.accounts.oauth2.initTokenClient({
      client_id: tcCid, scope: SCOPE,
      callback: r => {
        const w = waiters.splice(0);
        if (r.error) { w.forEach(x => x.rej(new Error(r.error_description || r.error))); return; }
        S.token = { t: r.access_token, exp: Date.now() + (+r.expires_in || 3600) * 1000 }; LS.set('tok', S.token);
        w.forEach(x => x.res(S.token.t));
      },
      error_callback: e => {
        const w = waiters.splice(0), type = e && e.type;
        const m = type === 'popup_closed' ? 'Se cerró la ventana de Google antes de terminar.' : type === 'popup_failed_to_open' ? 'El navegador bloqueó la ventana de Google. Tocá el botón de nuevo.' : 'No se pudo completar el acceso a Google.';
        w.forEach(x => x.rej(Object.assign(new Error(m), { code: type })));
      }
    });
    return tc;
  }
  function requestToken(prompt) {
    if (S.reqP) return S.reqP;
    S.reqP = new Promise((res, rej) => {
      if (!(window.google && google.accounts && google.accounts.oauth2)) return rej(new Error('El acceso de Google todavía está cargando. Probá de nuevo en unos segundos.'));
      waiters.push({ res, rej });
      try { tokenClient().requestAccessToken({ prompt, login_hint: LS.get('email', '') || undefined }); }
      catch (e) { waiters.pop(); rej(e); }
    }).finally(() => { S.reqP = null; });
    return S.reqP;
  }
  const tokOk = () => !!(S.token && S.token.exp - 60000 > Date.now());

  async function g(url, opt = {}) {
    if (!tokOk()) throw Object.assign(new Error('auth'), { code: 'auth' });
    let r;
    try { r = await fetch(url, { ...opt, headers: { ...(opt.headers || {}), Authorization: 'Bearer ' + S.token.t } }); }
    catch (e) { throw Object.assign(new Error('Sin conexión con Google Drive.'), { code: 'net' }); }
    if (r.status === 401) { S.token = null; LS.set('tok', null); throw Object.assign(new Error('auth'), { code: 'auth' }); }
    if (!r.ok) { let m = ''; try { m = (await r.json()).error.message; } catch (e) { } throw Object.assign(new Error('Google Drive respondió ' + r.status + (m ? ': ' + m : '')), { code: r.status }); }
    return r;
  }
  const gj = async (u, o) => (await g(u, o)).json();
  const enc = encodeURIComponent;
  const esc = s => String(s).replace(/\\/g, '\\\\').replace(/'/g, "\\'");
  async function list(qs, fields = 'id,name,modifiedTime,createdTime,version,size') {
    let page = '', out = [];
    do {
      const r = await gj(`${API}/files?q=${enc(qs)}&fields=${enc('nextPageToken,files(' + fields + ')')}&pageSize=200&spaces=drive${page ? '&pageToken=' + enc(page) : ''}`);
      out = out.concat(r.files || []); page = r.nextPageToken;
    } while (page);
    return out;
  }
  async function findOne(name, parent, folder) {
    const qs = `name='${esc(name)}' and trashed=false` + (parent ? ` and '${parent}' in parents` : '') + (folder ? " and mimeType='application/vnd.google-apps.folder'" : '');
    const r = await gj(`${API}/files?q=${enc(qs)}&fields=${enc('files(id,name,version,modifiedTime)')}&orderBy=createdTime&pageSize=5&spaces=drive`);
    return (r.files || [])[0] || null;
  }
  const mkFolder = (name, parent) => gj(`${API}/files?fields=id`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name, mimeType: 'application/vnd.google-apps.folder', ...(parent ? { parents: [parent] } : {}) }) });
  async function upload({ id, name, parent, blob, mime }) {
    const meta = id ? {} : { name, parents: [parent], mimeType: mime };
    const boundary = 'mg' + Math.random().toString(36).slice(2);
    const head = `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(meta)}\r\n--${boundary}\r\nContent-Type: ${mime}\r\n\r\n`;
    const body = new Blob([head, blob, `\r\n--${boundary}--`]);
    return gj(`${UP}/files${id ? '/' + id : ''}?uploadType=multipart&fields=id,version,modifiedTime`, { method: id ? 'PATCH' : 'POST', headers: { 'Content-Type': 'multipart/related; boundary=' + boundary }, body });
  }
  const del = id => g(`${API}/files/${id}`, { method: 'DELETE' }).catch(e => { if (e.code !== 404) throw e; });
  async function download(id) { return (await g(`${API}/files/${id}?alt=media`)).arrayBuffer(); }

  async function gz(str) {
    if (!window.CompressionStream) return new Blob([str], { type: 'application/json' });
    const s = new Blob([str]).stream().pipeThrough(new CompressionStream('gzip'));
    return new Blob([await new Response(s).arrayBuffer()], { type: 'application/gzip' });
  }
  async function ungz(buf) {
    const u = new Uint8Array(buf);
    if (u[0] === 0x1f && u[1] === 0x8b) {
      if (!window.DecompressionStream) throw new Error('Este navegador es muy antiguo para leer los datos. Actualizalo.');
      return new Response(new Blob([buf]).stream().pipeThrough(new DecompressionStream('gzip'))).text();
    }
    return new TextDecoder().decode(u);
  }

  /* ---------- pasos de sincronización ---------- */
  async function folders() {
    let f = LS.get('fid'), b = LS.get('bid');
    if (f && b) return { f, b };
    let fo = await findOne(FOLDER, null, true); if (!fo) fo = await mkFolder(FOLDER);
    let bo = await findOne(BKF, fo.id, true); if (!bo) bo = await mkFolder(BKF, fo.id);
    LS.set('fid', fo.id); LS.set('bid', bo.id);
    return { f: fo.id, b: bo.id };
  }
  function notice(m) { listeners.forEach(f => { try { f({ ...info(), notice: m }); } catch (e) { } }); }

  async function pullSnapshot(f) {
    let meta = null, id = LS.get('snapId');
    if (id) { try { meta = await gj(`${API}/files/${id}?fields=id,version,trashed`); if (meta.trashed) meta = null; } catch (e) { if (e.code === 404) meta = null; else throw e; } }
    if (!meta) { meta = await findOne(SNAP, f); if (meta) { LS.set('snapId', meta.id); LS.set('snapVer', null); } }
    if (!meta) {
      // primer dispositivo: crea la base en Drive con lo que hay acá
      if (!ST.epoch()) ST.setEpoch(ST.newEpoch());
      const r = await upload({ name: SNAP, parent: f, blob: await gz(ST.exportJSON()), mime: 'application/gzip' });
      LS.set('snapId', r.id); LS.set('snapVer', String(r.version)); LS.set('pend', {}); LS.set('everSynced', true);
      return 'created';
    }
    if (String(meta.version) === String(LS.get('snapVer'))) return 'same';
    const data = JSON.parse(await ungz(await download(meta.id)));
    if (LS.get('everSynced') && ST.epoch() && data.epoch && data.epoch !== ST.epoch()) {
      const n = Object.keys(pendMap()).length;
      ST.replace(data); LS.set('pend', {}); LS.set('jkeys', null); LS.set('jSeen', {}); LS.set('jSince', null);
      notice('Se restauró un respaldo desde otro dispositivo. Los datos se actualizaron' + (n ? ` y se descartaron ${n} cambio(s) sin subir.` : '.'));
    } else {
      const first = !LS.get('everSynced'), before = first ? ST.allKeys() : [];
      const changed = ST.merge(data);
      if (first) {
        // primera vez: lo que este dispositivo tenía y Drive no, se sube
        const remote = new Set(); for (const c in data.colls) for (const id in data.colls[c]) remote.add(c + '/' + id);
        const p = pendMap(); changed.concat(before.filter(k => !remote.has(k))).forEach(k => { p[k] = ++seq; }); LS.set('seq', seq); LS.set('pend', p);
      }
      if (!ST.epoch() || !LS.get('everSynced')) ST.setEpoch(data.epoch);
    }
    LS.set('snapVer', String(meta.version));
    return 'pulled';
  }

  async function pullJournals(f) {
    const since = LS.get('jSince');
    const from = since ? new Date(Date.parse(since) - 120000).toISOString() : '1970-01-01T00:00:00Z';
    const files = await list(`'${f}' in parents and trashed=false and name contains 'cambios-' and modifiedTime > '${from}'`);
    const seen = LS.get('jSeen', {}); let max = since || '';
    for (const fl of files) {
      if (fl.modifiedTime > max) max = fl.modifiedTime;
      if (fl.name.indexOf(ST.DEV) >= 0 || seen[fl.id] === fl.modifiedTime) continue;
      const data = JSON.parse(await ungz(await download(fl.id)));
      if (data.epoch === ST.epoch() && data.recs) ST.merge({ app: 'monte-growshop', colls: data.recs });
      seen[fl.id] = fl.modifiedTime;
    }
    const ids = Object.keys(seen); if (ids.length > 400) ids.slice(0, ids.length - 400).forEach(k => delete seen[k]);
    LS.set('jSeen', seen); if (max) LS.set('jSince', max);
  }

  async function push(f) {
    const p = pendMap(), keys = Object.keys(p);
    if (!keys.length) return;
    const d = today();
    let jk = LS.get('jkeys'); if (!jk || jk.date !== d || jk.epoch !== ST.epoch()) jk = { date: d, epoch: ST.epoch(), keys: [], id: null };
    const all = [...new Set([...jk.keys, ...keys])];
    const body = JSON.stringify({ app: 'monte-growshop', epoch: ST.epoch(), dev: ST.DEV, date: d, recs: ST.records(all) });
    const name = `cambios-${d}-${ST.DEV}.json`, blob = new Blob([body], { type: 'application/json' });
    let r;
    try { r = await upload({ id: jk.id, name, parent: f, blob, mime: 'application/json' }); }
    catch (e) { if (e.code === 404 && jk.id) r = await upload({ name, parent: f, blob, mime: 'application/json' }); else throw e; }
    jk.id = r.id; jk.keys = all; LS.set('jkeys', jk);
    const now = pendMap(); keys.forEach(k => { if (now[k] === p[k]) delete now[k]; }); LS.set('pend', now);
  }

  async function compactAndBackup(f, b, force) {
    const d = today();
    if (!force && LS.get('lastCompact') === d) return;
    const r = await upload({ id: LS.get('snapId'), blob: await gz(ST.exportJSON()), mime: 'application/gzip' });
    LS.set('snapVer', String(r.version));
    const name = `respaldo-${d}.json.gz`;
    const ex = await findOne(name, b);
    if (ex && force) await upload({ id: ex.id, blob: await gz(ST.exportJSON()), mime: 'application/gzip' });
    else if (!ex) { await gj(`${API}/files/${LS.get('snapId')}/copy?fields=id`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name, parents: [b] }) }); backupL.forEach(fn => fn({ archivo: name, tipo: 'diario' })); }
    LS.set('lastBackup', d); LS.set('lastCompact', d);
    // limpieza: respaldos diarios de más de 90 días y archivos de cambios ya incorporados
    const lim = new Date(Date.now() - KEEP_DAYS * 864e5).toISOString();
    for (const fl of await list(`'${b}' in parents and trashed=false and name contains 'respaldo-' and createdTime < '${lim}'`)) if (!/mensual/.test(fl.name)) await del(fl.id);
    const jl = new Date(Date.now() - JOURNAL_DAYS * 864e5).toISOString();
    for (const fl of await list(`'${f}' in parents and trashed=false and name contains 'cambios-' and modifiedTime < '${jl}'`)) await del(fl.id);
  }

  async function monthly(b) {
    const ym = today().slice(0, 7);
    if (LS.get('lastXlsx') === ym || !(window.MGApp && MGApp.buildXlsxBlob)) return;
    const name = `respaldo-mensual-${ym}.xlsx`;
    if (!(await findOne(name, b))) {
      const blob = MGApp.buildXlsxBlob(); if (!blob) return;
      await upload({ name, parent: b, blob, mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      backupL.forEach(fn => fn({ archivo: name, tipo: 'mensual' }));
    }
    LS.set('lastXlsx', ym);
  }

  function syncNow(opts = {}) {
    if (S.cur) { if (S.next) return S.next; return (S.next = S.cur.then(() => { S.next = null; return syncNow(opts); })); }
    S.cur = runSync(opts).finally(() => { S.cur = null; });
    return S.cur;
  }
  async function runSync(opts) {
    if (!LS.get('linked')) return setStatus('off');
    if (!navigator.onLine) return setStatus('offline', 'Sin conexión. Los cambios quedan guardados en este dispositivo.');
    if (!tokOk()) return setStatus('auth', 'La sesión de Google venció. Tocá para reconectar.');
    S.busy = true; setStatus('sync');
    try {
      await ST.ready;
      const { f, b } = await folders();
      const s = await pullSnapshot(f);
      if (s !== 'created') await pullJournals(f);
      await push(f);
      await compactAndBackup(f, b, !!opts.forceBackup);
      await monthly(b);
      LS.set('lastSync', Date.now()); LS.set('everSynced', true); LS.set('lastErr', null);
      setStatus('ok');
    } catch (e) {
      if (e.code === 'auth') setStatus('auth', 'La sesión de Google venció. Tocá para reconectar.');
      else if (e.code === 'net') setStatus('offline', 'Sin conexión con Google Drive. Se reintenta solo.');
      else if (e.code === 404) { ['fid', 'bid', 'snapId', 'snapVer'].forEach(k => LS.set(k, null)); setStatus('error', 'No se encontró la carpeta en Drive. Se vuelve a buscar en el próximo intento.'); }
      else { console.error(e); LS.set('lastErr', String(e.message || e)); setStatus('error', e.message || 'Error de sincronización.'); }
    } finally {
      S.busy = false;
      if (Object.keys(pendMap()).length && S.status === 'ok') kick(3000);
    }
  }
  let kT = null;
  function kick(ms) { clearTimeout(kT); kT = setTimeout(() => syncNow(), ms); }

  /* ---------- acciones ---------- */
  async function link() {
    if (!clientId()) throw new Error('Falta el ID de cliente de Google. Cargalo primero.');
    await loadGIS();
    await requestToken(LS.get('everLinked') ? '' : 'consent');
    const ab = await gj(`${API}/about?fields=user(emailAddress,displayName)`);
    LS.set('email', ab.user.emailAddress || ''); LS.set('linked', true); LS.set('everLinked', true);
    await syncNow();
    if (S.status === 'error') throw new Error(S.msg);
  }
  async function reconnect() {
    await loadGIS(); await requestToken(''); await syncNow();
  }
  function unlink() {
    try { if (S.token && window.google && google.accounts) google.accounts.oauth2.revoke(S.token.t, () => { }); } catch (e) { }
    S.token = null;
    ['tok', 'linked', 'email', 'fid', 'bid', 'snapId', 'snapVer', 'jSince', 'jSeen', 'jkeys', 'lastCompact', 'everSynced', 'lastXlsx'].forEach(k => LS.set(k, null));
    setStatus('off');
  }
  async function listBackups() {
    const { b } = await folders();
    const fs = await list(`'${b}' in parents and trashed=false and name contains 'respaldo-'`);
    return fs.sort((x, y) => (y.createdTime || '').localeCompare(x.createdTime || ''));
  }
  async function readBackup(id) { return JSON.parse(await ungz(await download(id))); }
  // Reemplaza todos los datos (en este dispositivo y en Drive). Los demás dispositivos lo adoptan al sincronizar.
  async function restore(data) {
    const nd = { ...data, epoch: ST.newEpoch() };
    ST.replace(nd); LS.set('pend', {}); LS.set('jkeys', null); LS.set('jSeen', {}); LS.set('jSince', null);
    if (!LS.get('linked') || !tokOk()) return 'local';
    if (S.cur) await S.cur.catch(() => { });
    S.busy = true; setStatus('sync');
    try {
      const { f } = await folders();
      let id = LS.get('snapId'); if (!id) { const m = await findOne(SNAP, f); id = m && m.id; }
      const blob = await gz(ST.exportJSON());
      const r = id ? await upload({ id, blob, mime: 'application/gzip' }) : await upload({ name: SNAP, parent: f, blob, mime: 'application/gzip' });
      LS.set('snapId', r.id); LS.set('snapVer', String(r.version));
      for (const fl of await list(`'${f}' in parents and trashed=false and name contains 'cambios-'`)) await del(fl.id);
      LS.set('lastSync', Date.now()); setStatus('ok');
      return 'drive';
    } finally { S.busy = false; }
  }
  // Marca todo lo local como pendiente (después de importar datos).
  function markAllDirty(keys) { const p = pendMap(); (keys || ST.allKeys()).forEach(k => { p[k] = ++seq; }); LS.set('seq', seq); LS.set('pend', p); emit(); kick(1500); }

  /* ---------- ciclo automático ---------- */
  setInterval(() => { if (document.visibilityState === 'visible') syncNow(); }, POLL);
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') kick(300); else if (Object.keys(pendMap()).length) syncNow(); });
  addEventListener('online', () => kick(500));
  addEventListener('offline', () => { if (LS.get('linked')) setStatus('offline', 'Sin conexión. Los cambios quedan guardados en este dispositivo.'); });
  // La sesión de Google dura 1 hora: se renueva con el siguiente toque en pantalla (máx. 1 intento cada 10 min).
  document.addEventListener('click', () => {
    if (!LS.get('linked') || tokOk() || S.reqP || !navigator.onLine || Date.now() - S.lastAuto < 600000) return;
    if (!(window.google && google.accounts && google.accounts.oauth2)) { loadGIS().catch(() => { }); return; }
    S.lastAuto = Date.now();
    requestToken('').then(() => syncNow()).catch(() => setStatus('auth', 'La sesión de Google venció. Tocá para reconectar.'));
  }, true);
  ST.ready.then(() => {
    if (clientId() && navigator.onLine) loadGIS().catch(() => { });
    if (LS.get('linked')) syncNow(); else setStatus('off');
  });

  window.MGSync = {
    info, on: f => { listeners.add(f); return () => listeners.delete(f); }, onBackup: f => backupL.add(f),
    syncNow, link, reconnect, unlink, listBackups, readBackup, restore, markAllDirty, loadGIS,
    setClientId: v => { LS.set('clientId', String(v || '').trim() || null); tc = null; if (clientId()) loadGIS().catch(() => { }); emit(); },
    backupNow: () => syncNow({ forceBackup: true }), today
  };
})();

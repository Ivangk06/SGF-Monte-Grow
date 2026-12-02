/* Monte Growshop · almacenamiento local (IndexedDB) con marcas de tiempo por campo.
   Cada registro: {v:{campos}, t:{campo:ms}, d:ms_borrado}. Dos dispositivos pueden
   editar campos distintos del mismo registro sin pisarse: al combinar gana el más reciente. */
(function () {
  'use strict';
  const LSP = 'mg.';
  const LS = {
    get(k, d) { try { const v = localStorage.getItem(LSP + k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
    set(k, v) { try { if (v === undefined || v === null) localStorage.removeItem(LSP + k); else localStorage.setItem(LSP + k, JSON.stringify(v)); } catch (e) { } }
  };
  const rnd = n => Array.from(crypto.getRandomValues(new Uint8Array(n)), b => (b % 36).toString(36)).join('');
  const DEV = LS.get('dev') || (() => { const id = 'd' + rnd(9); LS.set('dev', id); return id; })();
  let last = 0;
  const ts = () => { let t = Date.now(); if (t <= last) t = last + 1; last = t; return t; };
  const rid = () => Date.now().toString(36) + rnd(8);

  /* ---------- IndexedDB ---------- */
  const DBN = 'monte-growshop', OS = 'kv';
  let dbp = null;
  function idb() {
    return dbp || (dbp = new Promise((res, rej) => {
      const r = indexedDB.open(DBN, 1);
      r.onupgradeneeded = () => r.result.createObjectStore(OS);
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    }));
  }
  async function kv(mode, fn) { const db = await idb(); return new Promise((res, rej) => { const tx = db.transaction(OS, mode); const q = fn(tx.objectStore(OS)); tx.oncomplete = () => res(q && q.result); tx.onerror = () => rej(tx.error); }); }
  const kvGet = k => kv('readonly', s => s.get(k));
  const kvSet = (k, v) => kv('readwrite', s => s.put(v, k));

  /* ---------- estado ---------- */
  let state = { epoch: null, colls: {} };
  let storageOk = true;
  const ready = kvGet('state').then(s => { if (s && s.colls) state = s; }).catch(e => { storageOk = false; console.error(e); });
  let saveT = null;
  function persist() { clearTimeout(saveT); saveT = setTimeout(() => kvSet('state', state).catch(e => { storageOk = false; console.error(e); }), 200); }
  function flushNow() { clearTimeout(saveT); return kvSet('state', state).catch(() => { }); }
  addEventListener('pagehide', flushNow);
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') flushNow(); });

  const maxT = r => { let m = 0; for (const k in r.t) if (r.t[k] > m) m = r.t[k]; return m; };
  const alive = r => !!r && !(r.d && r.d >= maxT(r));
  const coll = c => state.colls[c] || (state.colls[c] = {});

  function mergeRec(a, b) {
    if (!a) return b; if (!b) return a;
    const out = { v: {}, t: {} };
    const keys = new Set([...Object.keys(a.t || {}), ...Object.keys(b.t || {})]);
    for (const k of keys) {
      const ta = (a.t || {})[k] || 0, tb = (b.t || {})[k] || 0;
      let w;
      if (ta !== tb) w = ta > tb ? a : b;
      else w = JSON.stringify(a.v[k]) >= JSON.stringify(b.v[k]) ? a : b;
      out.t[k] = Math.max(ta, tb);
      if (k in w.v) out.v[k] = w.v[k];
    }
    const d = Math.max(a.d || 0, b.d || 0); if (d) out.d = d;
    return out;
  }
  const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

  /* ---------- suscripciones ---------- */
  const subs = {}, dsubs = {}, writeL = new Set(), changeL = new Set();
  const pend = new Set(); let flT = null;
  const strip = r => ({ ...r.v });
  const snap = c => { const docs = Object.entries(coll(c)).filter(([, r]) => alive(r)).map(([id, r]) => ({ id, exists: true, data: () => strip(r) })); return { docs, size: docs.length, empty: !docs.length }; };
  const dsnap = (c, id) => { const r = coll(c)[id]; const ex = alive(r); return { id, exists: ex, data: () => ex ? strip(r) : undefined }; };
  function notify(c, id) { pend.add(c + '\u0001' + id); clearTimeout(flT); flT = setTimeout(flush, 0); }
  function flush() {
    const cs = new Set();
    pend.forEach(k => { const [c, id] = k.split('\u0001'); cs.add(c); (dsubs[c + '/' + id] || []).forEach(f => f(dsnap(c, id))); });
    pend.clear(); cs.forEach(c => (subs[c] || []).forEach(f => f(snap(c))));
  }
  function notifyAll() {
    Object.keys(subs).forEach(c => (subs[c] || []).forEach(f => f(snap(c))));
    Object.keys(dsubs).forEach(k => { const [c, id] = k.split('/'); dsubs[k].forEach(f => f(dsnap(c, id))); });
  }

  function write(c, id, fn) {
    const old = coll(c)[id];
    const r = old ? { v: { ...old.v }, t: { ...old.t }, ...(old.d ? { d: old.d } : {}) } : { v: {}, t: {} };
    fn(r, ts());
    coll(c)[id] = r; persist(); notify(c, id);
    writeL.forEach(f => { try { f(c, id); } catch (e) { console.error(e); } });
  }
  const setFields = (r, t, d) => { for (const k in d) { if (d[k] === undefined) continue; r.v[k] = d[k]; r.t[k] = t; } };

  function docRef(c, id) {
    return {
      id, path: c + '/' + id,
      get: async () => { await ready; return dsnap(c, id); },
      set: async d => { await ready; write(c, id, (r, t) => { for (const k in r.v) if (!(k in d)) { delete r.v[k]; r.t[k] = t; } setFields(r, t, d); if (r.d && r.d >= t) delete r.d; }); },
      update: async d => { await ready; if (!alive(coll(c)[id])) throw { code: 'not_found', message: 'El registro ya no existe.' }; write(c, id, (r, t) => setFields(r, t, d)); },
      delete: async () => { await ready; write(c, id, (r, t) => { r.d = t; }); },
      onSnapshot: f => { (dsubs[c + '/' + id] = dsubs[c + '/' + id] || []).push(f); ready.then(() => f(dsnap(c, id))); return () => { dsubs[c + '/' + id] = dsubs[c + '/' + id].filter(x => x !== f); }; }
    };
  }
  const api = {
    collection(c) {
      const q = {
        path: c, doc: id => docRef(c, id || rid()),
        add: async d => { await ready; const id = rid(); write(c, id, (r, t) => setFields(r, t, d)); return docRef(c, id); },
        where: () => q, orderBy: () => q, limit: () => q, get: async () => { await ready; return snap(c); },
        onSnapshot: (f) => { (subs[c] = subs[c] || []).push(f); ready.then(() => f(snap(c))); return () => { subs[c] = subs[c].filter(x => x !== f); }; }
      };
      return q;
    },
    doc(p) { const [c, id] = p.split('/'); return docRef(c, id); }
  };

  /* ---------- combinar / exportar ---------- */
  function validate(data) {
    if (!data || data.app !== 'monte-growshop' || !data.colls || typeof data.colls !== 'object') throw new Error('El archivo no es un respaldo de Monte Growshop.');
    return data;
  }
  // Combina datos externos. markDirty: devuelve las claves que cambiaron para subirlas.
  function merge(data) {
    validate(data);
    const changed = [];
    for (const c in data.colls) {
      const src = data.colls[c] || {}, dst = coll(c);
      for (const id in src) {
        const m = mergeRec(dst[id], src[id]);
        if (!same(m, dst[id])) { dst[id] = m; notify(c, id); }
        if (!same(m, src[id])) changed.push(c + '/' + id);
      }
    }
    persist();
    changeL.forEach(f => f('merge'));
    return changed;
  }
  function replace(data) {
    validate(data);
    state = { epoch: data.epoch || null, colls: JSON.parse(JSON.stringify(data.colls)) };
    persist(); notifyAll(); changeL.forEach(f => f('replace'));
  }
  function records(keys) {
    const out = {};
    for (const k of keys) { const i = k.indexOf('/'); const c = k.slice(0, i), id = k.slice(i + 1); const r = coll(c)[id]; if (r) (out[c] = out[c] || {})[id] = r; }
    return out;
  }
  const exportObj = () => ({ app: 'monte-growshop', format: 2, epoch: state.epoch, exported: new Date().toISOString(), colls: state.colls });
  // Registros base con marca de tiempo mínima: cualquier dato real los reemplaza.
  function seed(c, id, data) { if (coll(c)[id]) return; const t = {}; for (const k in data) t[k] = 1; coll(c)[id] = { v: { ...data }, t }; persist(); notify(c, id); }
  function allKeys() { const out = []; for (const c in state.colls) for (const id in state.colls[c]) out.push(c + '/' + id); return out; }
  function isEmpty() { return !Object.values(state.colls).some(o => Object.values(o).some(alive)); }

  window.MGStore = {
    api, ready, LS, DEV, rid,
    epoch: () => state.epoch, setEpoch: e => { state.epoch = e; persist(); },
    newEpoch: () => 'e' + Date.now().toString(36) + rnd(6),
    merge, replace, records, seed, allKeys, isEmpty, exportObj, flushNow,
    exportJSON: () => JSON.stringify(exportObj()),
    storageOk: () => storageOk,
    onWrite: f => writeL.add(f), onChange: f => changeL.add(f),
    _mergeRec: mergeRec
  };
})();

/*
 * Restaurant POS - web runtime (no Google Sheets).
 * ------------------------------------------------------------------
 * The business logic is the same Code.gs; it runs inside the browser on top of this store.
 *  - Every table lives in memory, so every screen opens instantly.
 *  - Rows are saved in "chunk" documents (about 48 KB each) in Firebase Firestore (free Spark plan).
 *    Big tables (orders, stock moves, ...) get new chunks every day, so a save only uploads a small piece.
 *  - A copy of all chunks is kept in the device (IndexedDB). Opening the app downloads only what changed.
 *  - Every save is one Firestore transaction guarded by a sequence number (meta/seq): if another device
 *    saved first, this device downloads the change and runs the action again. So stock and order numbers
 *    never clash, even with many cashiers in many branches.
 *  - Without firebase-config.js the app runs in DEMO mode: data only in this browser.
 */
(function (G) {
  'use strict';
  const CFG = G.FIREBASE_CONFIG && G.FIREBASE_CONFIG.apiKey && G.FIREBASE_CONFIG.projectId ? G.FIREBASE_CONFIG : null;
  const MODE = CFG ? 'cloud' : 'demo';
  const FB_VER = '10.14.1';
  const FB_BASE = G.RPOS_FIREBASE_BASE || ('https://www.gstatic.com/firebasejs/' + FB_VER + '/');
  const EMAIL_DOMAIN = G.RPOS_EMAIL_DOMAIN || 'restaurant-pos.app';
  const CHUNK_LIMIT = 48 * 1024;
  const MASTER_DAY = '0000-00-00';
  const GROWING = { Orders: 1, Order_Details: 1, Stock_Moves: 1, Purchase_Bills: 1, Purchase_Lines: 1, Vendor_Payments: 1,
    Expenses: 1, Capital_Entries: 1, Cash_Sessions: 1, Cash_Moves: 1, Staff_Ledger: 1 };

  /* ------------------------------------------------------------ helpers */
  const pad = n => String(n).padStart(2, '0');
  const today = () => { const d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); };
  const clone = v => v === undefined ? null : JSON.parse(JSON.stringify(v));
  function uuid() {
    if (G.crypto && G.crypto.randomUUID) return G.crypto.randomUUID();
    return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); });
  }
  const newKey = () => uuid().replace(/-/g, '').slice(0, 16);
  function slug(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '') || 'user'; }
  function loginKey(username) { return String(username || '').trim().toLowerCase().replace(/[\/.#$\[\]]/g, '_'); }
  function err(msg, code) { const e = new Error(msg); if (code) e.code = code; return e; }

  // SHA-256 (synchronous, same result as Apps Script Utilities.computeDigest) -> array of 32 bytes
  function sha256(str) {
    const K = [0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5, 0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3,
      0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174, 0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
      0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967, 0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13,
      0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85, 0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
      0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3, 0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208,
      0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2];
    const bytes = Array.from(new TextEncoder().encode(str));
    const bitLen = bytes.length * 8;
    bytes.push(0x80);
    while (bytes.length % 64 !== 56) bytes.push(0);
    for (let i = 7; i >= 0; i--) bytes.push(i >= 4 ? 0 : (bitLen >>> (i * 8)) & 0xff);
    const H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
    const W = new Array(64);
    const rotr = (x, n) => (x >>> n) | (x << (32 - n));
    for (let o = 0; o < bytes.length; o += 64) {
      for (let i = 0; i < 16; i++) W[i] = (bytes[o + i * 4] << 24) | (bytes[o + i * 4 + 1] << 16) | (bytes[o + i * 4 + 2] << 8) | bytes[o + i * 4 + 3];
      for (let i = 16; i < 64; i++) {
        const s0 = rotr(W[i - 15], 7) ^ rotr(W[i - 15], 18) ^ (W[i - 15] >>> 3);
        const s1 = rotr(W[i - 2], 17) ^ rotr(W[i - 2], 19) ^ (W[i - 2] >>> 10);
        W[i] = (W[i - 16] + s0 + W[i - 7] + s1) | 0;
      }
      let [a, b, c, d, e, f, g, h] = H;
      for (let i = 0; i < 64; i++) {
        const t1 = (h + (rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25)) + ((e & f) ^ (~e & g)) + K[i] + W[i]) | 0;
        const t2 = ((rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22)) + ((a & b) ^ (a & c) ^ (b & c))) | 0;
        h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
      }
      H[0] = (H[0] + a) | 0; H[1] = (H[1] + b) | 0; H[2] = (H[2] + c) | 0; H[3] = (H[3] + d) | 0;
      H[4] = (H[4] + e) | 0; H[5] = (H[5] + f) | 0; H[6] = (H[6] + g) | 0; H[7] = (H[7] + h) | 0;
    }
    const out = [];
    H.forEach(x => { for (let i = 3; i >= 0; i--) { const b = (x >>> (i * 8)) & 0xff; out.push(b > 127 ? b - 256 : b); } });
    return out;
  }

  /* --------------------------------------- Apps Script services used by Code.gs */
  G.Utilities = {
    formatDate: function (d, tz, f) {
      return f.replace('yyyy', d.getFullYear()).replace('MM', pad(d.getMonth() + 1)).replace('dd', pad(d.getDate()))
        .replace('HH', pad(d.getHours())).replace('mm', pad(d.getMinutes())).replace('ss', pad(d.getSeconds()));
    },
    getUuid: uuid,
    computeDigest: function (alg, s) { return sha256(String(s)); },
    DigestAlgorithm: { SHA_256: 'SHA_256' }, Charset: { UTF_8: 'UTF_8' }
  };
  const TOK_KEY = 'rpos_sessions_' + (CFG ? CFG.projectId : 'demo');
  function toks() { try { return JSON.parse(localStorage.getItem(TOK_KEY) || '{}'); } catch (e) { return {}; } }
  G.CacheService = {
    getScriptCache: () => ({
      get: k => { const t = toks()[k]; return t && t.x > Date.now() ? t.v : null; },
      put: (k, v, sec) => { const t = toks(); const n = Date.now(); Object.keys(t).forEach(x => { if (t[x].x < n) delete t[x]; }); t[k] = { v: v, x: n + (sec || 600) * 1000 }; localStorage.setItem(TOK_KEY, JSON.stringify(t)); },
      remove: k => { const t = toks(); delete t[k]; localStorage.setItem(TOK_KEY, JSON.stringify(t)); }
    })
  };
  G.LockService = { getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} }) };
  const props = {};
  G.PropertiesService = { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = v; } }) };
  // old v2 import: the page passes the uploaded workbook (sheet name -> rows)
  G.SpreadsheetApp = {
    getActiveSpreadsheet: () => null,
    openById: function () {
      const book = G.__oldBook;
      if (!book) throw new Error('No file');
      return { getSheetByName: n => { const v = book[n]; return v ? { getLastRow: () => v.length, getDataRange: () => ({ getValues: () => v }) } : null; } };
    }
  };

  /* ------------------------------------------------------------ the store */
  const S = {
    seq: 0,
    chunks: {},        // id -> { t, h:[headers], r:[[key, ...values]], seq }
    byTable: {},       // table -> Set(chunk ids)
    size: {},          // chunk id -> approx bytes
    tables: {},        // table -> { h, rows:[{__k, __c, ...}], idx: Map }
    schema: {},
    dirty: new Set(),
    touched: new Set()
  };
  function chunkTable(id) { return id.split('~')[0]; }
  function table(name) {
    let T = S.tables[name];
    if (!T) T = S.tables[name] = { h: (S.schema[name] || []).slice(), rows: [], idx: new Map() };
    return T;
  }
  function rebuild(name) {
    const T = table(name);
    T.h = (S.schema[name] || T.h).slice();
    T.rows = []; T.idx = new Map();
    const ids = Array.from(S.byTable[name] || []).sort();
    ids.forEach(id => {
      const c = S.chunks[id];
      c.h.forEach(h => { if (T.h.indexOf(h) === -1) T.h.push(h); });
      c.r.forEach(a => {
        const o = { __k: a[0], __c: id };
        for (let j = 0; j < c.h.length; j++) o[c.h[j]] = a[j + 1];
        T.rows.push(o); T.idx.set(a[0], o);
      });
      S.size[id] = JSON.stringify(c.r).length;
    });
  }
  function putChunk(id, c) {
    S.chunks[id] = c;
    const t = c.t || chunkTable(id);
    (S.byTable[t] = S.byTable[t] || new Set()).add(id);
  }
  function cell(v) {
    if (v === undefined || v === null) return '';
    if (v instanceof Date) return G.Utilities.formatDate(v, '', 'yyyy-MM-dd HH:mm:ss');
    return v;
  }
  function openChunk(name, add) {
    const day = GROWING[name] ? today() : MASTER_DAY;
    const prefix = name + '~' + day + '~';
    const ids = Array.from(S.byTable[name] || []).filter(id => id.indexOf(prefix) === 0).sort();
    let id = ids[ids.length - 1];
    if (!id || (S.size[id] || 0) + add > CHUNK_LIMIT) {
      const n = id ? Number(id.slice(prefix.length)) + 1 : 0;
      id = prefix + String(n).padStart(4, '0');
      putChunk(id, { t: name, h: table(name).h.slice(), r: [], seq: 0 });
      S.size[id] = 0;
    }
    return id;
  }
  function mark(id, name) { S.dirty.add(id); S.touched.add(name); }
  const store = {
    has: name => !!S.schema[name] || !!S.byTable[name],
    schema: function (sc) { S.schema = sc; Object.keys(sc).forEach(n => { const T = table(n); sc[n].forEach(h => { if (T.h.indexOf(h) === -1) T.h.push(h); }); }); },
    headers: name => table(name).h.slice(),
    read: function (name) {
      const T = table(name), h = T.h;
      return T.rows.map(r => { const o = { _row: r.__k }; for (let j = 0; j < h.length; j++) { const v = r[h[j]]; o[h[j]] = v === undefined ? '' : v; } return o; });
    },
    append: function (name, objs) {
      const T = table(name);
      objs.forEach(o => {
        const row = { __k: newKey() };
        T.h.forEach(h => { row[h] = cell(o[h]); });
        const est = JSON.stringify(T.h.map(h => row[h])).length + 20;
        row.__c = openChunk(name, est);
        S.size[row.__c] = (S.size[row.__c] || 0) + est;
        T.rows.push(row); T.idx.set(row.__k, row);
        mark(row.__c, name);
      });
    },
    update: function (name, key, changes) {
      const T = table(name), row = T.idx.get(key);
      if (!row) throw new Error('Row not found in ' + name + '. Please refresh and try again.');
      Object.keys(changes).forEach(k => {
        if (T.h.indexOf(k) === -1) throw new Error('Column ' + k + ' missing in ' + name);
        row[k] = cell(changes[k]);
      });
      mark(row.__c, name);
    },
    del: function (name, keys) {
      const T = table(name), set = new Set(keys);
      T.rows = T.rows.filter(r => {
        if (!set.has(r.__k)) return true;
        T.idx.delete(r.__k); mark(r.__c, name); return false;
      });
    }
  };
  function serialize(id) {
    const c = S.chunks[id], name = c.t, T = table(name);
    return { id: id, t: name, h: T.h.slice(), r: T.rows.filter(r => r.__c === id).map(r => [r.__k].concat(T.h.map(h => r[h] === undefined ? '' : r[h]))) };
  }
  function begin() { S.dirty = new Set(); S.touched = new Set(); }
  function rollback() {
    S.dirty.forEach(id => { const c = S.chunks[id]; if (c && !c.seq && !c.r.length) { S.byTable[c.t].delete(id); delete S.chunks[id]; delete S.size[id]; } });
    S.touched.forEach(rebuild);
    begin();
  }
  // apply chunk docs that came from the server
  function applyDocs(docs) {
    const changed = new Set(), saved = [];
    docs.forEach(d => {
      const have = S.chunks[d.id];
      if (have && have.seq >= d.seq) return;
      const c = { t: d.t, h: d.h, r: d.r, seq: d.seq };
      putChunk(d.id, c); changed.add(d.t); saved.push(d.id);
      if (d.seq > S.seq) S.seq = d.seq;
    });
    changed.forEach(rebuild);
    if (saved.length) cache.save(saved);
    if (changed.size && G.dispatchEvent && G.CustomEvent) G.dispatchEvent(new G.CustomEvent('rpos-sync', { detail: Array.from(changed) }));
    return changed.size;
  }

  /* --------------------------------------------- device cache (IndexedDB) */
  const DBNAME = 'rpos_' + (CFG ? CFG.projectId : 'demo');
  const cache = {
    db: null,
    open: function () {
      return new Promise(ok => {
        if (!G.indexedDB) return ok(null);
        let req;
        try { req = G.indexedDB.open(DBNAME, 1); } catch (e) { return ok(null); }
        req.onupgradeneeded = () => { const db = req.result; db.createObjectStore('chunks', { keyPath: 'id' }); db.createObjectStore('meta'); };
        req.onsuccess = () => { cache.db = req.result; ok(cache.db); };
        req.onerror = () => ok(null);
      });
    },
    load: function () {
      return new Promise(ok => {
        if (!cache.db) return ok({ seq: 0, chunks: [] });
        const tx = cache.db.transaction(['chunks', 'meta'], 'readonly');
        const out = { seq: 0, chunks: [] };
        tx.objectStore('chunks').getAll().onsuccess = e => { out.chunks = e.target.result || []; };
        tx.objectStore('meta').get('seq').onsuccess = e => { out.seq = e.target.result || 0; };
        tx.oncomplete = () => ok(out);
        tx.onerror = () => ok({ seq: 0, chunks: [] });
      });
    },
    save: function (ids) {
      if (!cache.db) return;
      try {
        const tx = cache.db.transaction(['chunks', 'meta'], 'readwrite');
        const cs = tx.objectStore('chunks');
        ids.forEach(id => { const c = S.chunks[id]; if (c) cs.put({ id: id, t: c.t, h: c.h, r: c.r, seq: c.seq }); });
        tx.objectStore('meta').put(S.seq, 'seq');
      } catch (e) { console.warn('cache save', e); }
    },
    clear: function () {
      return new Promise(ok => {
        if (!cache.db) return ok();
        const tx = cache.db.transaction(['chunks', 'meta'], 'readwrite');
        tx.objectStore('chunks').clear(); tx.objectStore('meta').clear();
        tx.oncomplete = () => ok(); tx.onerror = () => ok();
      });
    }
  };
  function resetMemory() {
    S.seq = 0; S.chunks = {}; S.byTable = {}; S.size = {};
    Object.keys(S.tables).forEach(rebuild);
  }

  /* ------------------------------------------------- Firebase backend */
  let FB = null;
  async function firebase() {
    if (FB) return FB;
    const [A, U, F] = await Promise.all([import(FB_BASE + 'firebase-app.js'), import(FB_BASE + 'firebase-auth.js'), import(FB_BASE + 'firebase-firestore.js')]);
    const emu = G.RPOS_EMULATOR;   // tests only: { host, auth, firestore }
    function auth_(app) { const a = U.getAuth(app); if (emu) U.connectAuthEmulator(a, 'http://' + emu.host + ':' + emu.auth, { disableWarnings: true }); return a; }
    const app = A.initializeApp(CFG);
    const auth = auth_(app);
    const db = F.initializeFirestore(app, { experimentalAutoDetectLongPolling: true });
    if (emu) F.connectFirestoreEmulator(db, emu.host, emu.firestore);
    const seqRef = F.doc(db, 'meta', 'seq');
    let unlisten = null;
    const email = u => slug(u) + '.' + newKey().slice(0, 6) + '@' + EMAIL_DOMAIN;
    function friendly(e) {
      const c = (e && e.code) || '';
      if (/network|unavailable|offline|deadline/.test(c) || /offline/i.test(e && e.message)) return err('No internet connection. Nothing was saved. Please try again.', 'OFFLINE');
      if (/permission-denied/.test(c)) return err('Your login is not allowed to use this system (inactive or removed). Please contact the admin.');
      return e;
    }
    FB = {
      auth: auth,
      user: () => auth.currentUser,
      ready: () => auth.authStateReady(),
      isSetup: async () => (await F.getDoc(F.doc(db, 'meta', 'setup'))).exists(),
      signIn: async function (username, password) {
        const lg = await F.getDoc(F.doc(db, 'logins', loginKey(username)));
        if (!lg.exists()) throw err('Wrong username or password.');
        try { await U.signInWithEmailAndPassword(auth, lg.data().email, password); }
        catch (e) {
          if (/network/.test(e.code || '')) throw friendly(e);
          throw err('Wrong username or password.');
        }
        const m = await F.getDoc(F.doc(db, 'members', auth.currentUser.uid)).catch(() => null);
        if (!m || !m.exists() || !m.data().active) { await U.signOut(auth); throw err('This user is inactive. Please contact the admin.'); }
      },
      firstSetup: async function (username, password) {
        if (String(password).length < 6) throw err('First admin: choose a password of at least 6 characters.');
        const em = email(username);
        const cred = await U.createUserWithEmailAndPassword(auth, em, password);
        const b = F.writeBatch(db);
        b.set(F.doc(db, 'meta', 'setup'), { at: F.serverTimestamp(), by: username });
        b.set(F.doc(db, 'members', cred.user.uid), { username: username, role: 'Admin', active: true });
        b.set(F.doc(db, 'logins', loginKey(username)), { email: em, uid: cred.user.uid });
        b.set(seqRef, { seq: 0 });
        await b.commit();
      },
      // Admin creates (or resets) a login: a new Firebase account with the new password.
      setLogin: async function (username, password, role, active, oldUsername) {
        if (String(password).length < 6) throw err('Password must be at least 6 characters.');
        const sec = A.initializeApp(CFG, 'sec' + Date.now());
        const sa = auth_(sec);
        const em = email(username);
        let uid;
        try { uid = (await U.createUserWithEmailAndPassword(sa, em, password)).user.uid; await U.signOut(sa); }
        catch (e) { throw friendly(e); }
        finally { A.deleteApp(sec).catch(() => {}); }
        const b = F.writeBatch(db);
        for (const n of [oldUsername, username]) {
          if (!n) continue;
          const old = await F.getDoc(F.doc(db, 'logins', loginKey(n)));
          if (old.exists() && old.data().uid) b.set(F.doc(db, 'members', old.data().uid), { active: false }, { merge: true });
        }
        if (oldUsername && loginKey(oldUsername) !== loginKey(username)) b.delete(F.doc(db, 'logins', loginKey(oldUsername)));
        b.set(F.doc(db, 'members', uid), { username: username, role: role, active: !!active });
        b.set(F.doc(db, 'logins', loginKey(username)), { email: em, uid: uid });
        await b.commit().catch(e => { throw friendly(e); });
      },
      updateMember: async function (username, role, active, oldUsername) {
        const from = oldUsername || username;
        const lg = await F.getDoc(F.doc(db, 'logins', loginKey(from)));
        if (!lg.exists()) return false;
        const b = F.writeBatch(db);
        b.set(F.doc(db, 'members', lg.data().uid), { username: username, role: role, active: !!active }, { merge: true });
        if (loginKey(from) !== loginKey(username)) { b.delete(F.doc(db, 'logins', loginKey(from))); b.set(F.doc(db, 'logins', loginKey(username)), lg.data()); }
        await b.commit().catch(e => { throw friendly(e); });
        return true;
      },
      hasLogin: async username => (await F.getDoc(F.doc(db, 'logins', loginKey(username)))).exists(),
      changeOwnPassword: async function (oldPw, newPw) {
        if (String(newPw).length < 6) throw err('New password must be at least 6 characters.');
        const u = auth.currentUser;
        try { await U.reauthenticateWithCredential(u, U.EmailAuthProvider.credential(u.email, oldPw)); }
        catch (e) { throw /network/.test(e.code || '') ? friendly(e) : err('Current password is wrong.'); }
        await U.updatePassword(u, newPw);
      },
      signOut: async function () { if (unlisten) { unlisten(); unlisten = null; } await U.signOut(auth); },
      getSeq: async () => { const s = await F.getDoc(seqRef); return s.exists() ? Number(s.data().seq) || 0 : 0; },
      pull: async function (since) {
        const snap = await F.getDocs(F.query(F.collection(db, 'chunks'), F.where('seq', '>', since)));
        return snap.docs.map(d => fromDoc(d.id, d.data()));
      },
      listen: function (since, cb) {
        if (unlisten) unlisten();
        unlisten = F.onSnapshot(F.query(F.collection(db, 'chunks'), F.where('seq', '>', since)), snap => {
          const docs = snap.docChanges().filter(c => c.type !== 'removed').map(c => fromDoc(c.doc.id, c.doc.data()));
          if (docs.length) cb(docs);
        }, e => console.warn('sync', e));
      },
      commit: async function (base, docs) {
        try {
          await F.runTransaction(db, async tx => {
            const s = await tx.get(seqRef);
            const cur = s.exists() ? Number(s.data().seq) || 0 : 0;
            if (cur !== base) throw err('stale', 'STALE');
            docs.forEach(d => tx.set(F.doc(db, 'chunks', d.id), { t: d.t, h: d.h, d: JSON.stringify(d.r), seq: base + 1, at: F.serverTimestamp() }));
            tx.set(seqRef, { seq: base + 1, at: F.serverTimestamp() });
          }, { maxAttempts: 1 });
        } catch (e) {
          if (e.code === 'STALE' || e.code === 'aborted' || e.code === 'failed-precondition') throw err('stale', 'STALE');
          throw friendly(e);
        }
      }
    };
    function fromDoc(id, x) { let r = []; try { r = JSON.parse(x.d || '[]'); } catch (e) {} return { id: id, t: x.t || chunkTable(id), h: x.h || [], r: r, seq: Number(x.seq) || 0 }; }
    return FB;
  }

  /* ---------------------------------- serial queue: one action at a time */
  let Q = Promise.resolve();
  function enqueue(fn) { const p = Q.then(fn); Q = p.catch(() => {}); return p; }

  let syncing = false;
  async function startSync() {
    const fb = await firebase();
    const remote = await fb.getSeq();
    if (remote < S.seq) { await cache.clear(); resetMemory(); }       // the database was reset
    applyDocs(await fb.pull(S.seq));
    fb.listen(S.seq, docs => enqueue(() => applyDocs(docs)));
    syncing = true;
  }
  // run an action; save what it changed; if another device saved first, refresh and run again
  async function transact(fn) {
    for (let attempt = 0; attempt < 8; attempt++) {
      begin();
      let res;
      try { res = fn(); } catch (e) { rollback(); throw e; }
      if (!S.dirty.size) { begin(); return res; }
      const ids = Array.from(S.dirty), docs = ids.map(serialize), base = S.seq;
      try {
        if (MODE === 'cloud') await FB.commit(base, docs);
      } catch (e) {
        rollback();
        if (e.code === 'STALE') { applyDocs(await FB.pull(S.seq)); continue; }
        throw e;
      }
      S.seq = base + 1;
      docs.forEach(d => putChunk(d.id, { t: d.t, h: d.h, r: d.r, seq: S.seq }));
      cache.save(ids);
      begin();
      return res;
    }
    throw new Error('The system is busy (many saves at the same time). Please try again.');
  }

  /* ------------------------------------------------------------ start */
  let READY = null, B = null;
  function start(backend) {
    B = backend;
    store.schema(B.SCHEMA);
    READY = (async () => {
      await cache.open();
      const saved = await cache.load();
      saved.chunks.forEach(c => putChunk(c.id, { t: c.t, h: c.h, r: c.r, seq: c.seq }));
      S.seq = saved.seq || 0;
      Object.keys(S.byTable).forEach(rebuild);
      if (MODE === 'demo') {
        if (!saved.chunks.length) await transact(() => seedDemo(B));
        return;
      }
      try {
        const fb = await firebase();
        await fb.ready();
        if (fb.user()) await startSync();
      } catch (e) { console.warn('start', e); STARTERR = e; }
    })();
    return READY;
  }
  let STARTERR = null;

  function seedDemo(A) {
    A.setup();
    const t = A.login('admin', 'admin123').token;
    A.api(t, 'saveSettings', { Opening_Cash: '150000', Opening_Bank: '50000' });
    const lib = A.api(t, 'getLibrary', {});
    const b = A.api(t, 'importLibrary', { items: lib.items.map(i => i.name), deals: lib.deals.map(d => d.name) }).boot;
    const v = A.api(t, 'saveVendor', { name: 'City Wholesale', phone: '0300-0000000', opening: 15000 }).id;
    const lines = b.materials.map(m => m.unit === 'GRM' ? { materialId: m.id, qty: 20, unit: 'KG', amount: 20 * 600 }
      : m.unit === 'ML' ? { materialId: m.id, qty: 20, unit: 'L', amount: 20 * 450 } : { materialId: m.id, qty: 200, unit: 'PCS', amount: 200 * 25 });
    A.api(t, 'saveBill', { vendorId: v, billNo: 'DEMO-1', date: today(), lines: lines, paidNow: 100000, payMethod: 'Cash' });
    A.api(t, 'saveUser', { username: 'cashier', name: 'Demo Cashier', password: '1234', role: 'Cashier', userBranch: b.branchId });
    A.logout(t);
  }

  /* ------------------------------- what the page calls (google.script.run) */
  function userRow(id) { return store.read('Users').find(u => u.User_ID === id); }
  function tokenUser(token) { const id = G.CacheService.getScriptCache().get('tok_' + token); return id ? userRow(id) : null; }
  const H = {
    api: async function (token, action, p) {
      await READY;
      if (MODE === 'cloud' && (!FB || !FB.user() || !syncing)) throw err('SESSION_EXPIRED');
      p = p || {};
      if (MODE === 'cloud' && action === 'saveUser') {
        // check the form first (no save), then create / update the Firebase login, then save
        await transact(() => { B.api(token, action, clone(p)); throw err('dry', 'DRY'); }).catch(e => { if (e.code !== 'DRY') throw e; });
        const before = p.id ? userRow(p.id) : null;
        const oldName = before ? before.Username : '';
        if (p.password) await FB.setLogin(p.username, p.password, p.role, p.active !== false, oldName);
        else if (before && !(await FB.updateMember(p.username, p.role, p.active !== false, oldName)))
          throw err('This user has no login yet (imported from the old system). Type a new password for them and save.');
      }
      if (MODE === 'cloud' && action === 'changePassword') {
        await transact(() => { B.api(token, action, clone(p)); throw err('dry', 'DRY'); }).catch(e => { if (e.code !== 'DRY') throw e; });
        await FB.changeOwnPassword(p.oldPassword, p.newPassword);
      }
      if (action === 'backup') {
        const u = tokenUser(token);
        if (!u || u.Role !== 'Admin') throw new Error('Only the Admin can download a backup.');
        const out = { app: 'Restaurant POS', at: new Date().toISOString(), seq: S.seq, tables: {} };
        Object.keys(S.tables).forEach(n => { out.tables[n] = store.read(n).map(r => { delete r._row; return r; }); });
        return out;
      }
      return transact(() => B.api(token, action, p));
    },
    login: async function (username, password) {
      await READY;
      if (MODE === 'demo') return transact(() => B.login(username, password));
      const fb = await firebase();
      username = String(username || '').trim();
      if (!username || !password) throw err('Enter username and password.');
      if (!(await fb.isSetup())) {
        await fb.firstSetup(username, password);
        await startSync();
        await transact(() => B.setup(username, password));
      } else {
        await fb.signIn(username, password);
        await startSync();
      }
      return transact(() => B.webLogin(username, password));
    },
    logout: async function (token) {
      await READY;
      try { B.logout(token); } catch (e) {}
      if (MODE === 'cloud' && FB) { syncing = false; await FB.signOut(); }
      return true;
    }
  };
  function runner(okFn, failFn) {
    const r = { withSuccessHandler: fn => runner(fn, failFn), withFailureHandler: fn => runner(okFn, fn) };
    Object.keys(H).forEach(name => {
      r[name] = function () {
        const args = clone(Array.from(arguments));
        enqueue(() => H[name].apply(null, args)).then(
          res => setTimeout(() => okFn && okFn(clone(res)), 0),
          e => setTimeout(() => failFn && failFn(e), 0));
      };
    });
    return r;
  }
  G.google = { script: { get run() { return runner(null, null); } } };

  // first-time / mode notes on the login screen
  async function loginNote() {
    await READY;
    const box = G.document && G.document.querySelector('#login .box');
    if (!box) return;
    const div = G.document.createElement('div');
    div.className = 'alert small py-2 mt-3 mb-0';
    if (MODE === 'demo') {
      div.className += ' alert-warning';
      div.innerHTML = 'Demo mode: login <b>admin / admin123</b> or cashier <b>cashier / 1234</b>. Data stays only in this browser until the Firebase database is connected.';
    } else if (STARTERR) {
      div.className += ' alert-danger';
      div.textContent = 'Could not reach the database: ' + (STARTERR.message || STARTERR) + '. Check the internet and reload.';
    } else {
      let setup = true;
      try { setup = await FB.isSetup(); } catch (e) {}
      if (setup) return;
      div.className += ' alert-info';
      div.innerHTML = '<b>First time setup.</b> Type the username and password you want for the <b>Admin</b> (password 6+ characters) and press Login. That becomes the Admin account.';
    }
    box.appendChild(div);
  }
  if (G.document) G.document.addEventListener('DOMContentLoaded', () => { loginNote(); });

  G.RPOS = Object.assign(store, {
    MODE: MODE, start: start, enqueue: enqueue, ready: () => READY, sha256: sha256,
    _S: S, _H: H, _transact: transact, _applyDocs: applyDocs
  });
})(typeof window !== 'undefined' ? window : globalThis);

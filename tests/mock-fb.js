/* Firebase simulado para os testes: mesma interface que o app usa (window.FB).
   Fala com tools/teste/servidor.py, que guarda os dados e aplica as mesmas regras.
   Cada aba tem a sua cópia local (espelho + fila de gravações), como o Firestore:
   gravação aparece na hora na tela e sobe para o servidor quando há conexão. */
(function () {
  'use strict';
  const espera = ms => new Promise(r => setTimeout(r, ms));
  const clone = o => (o === undefined ? undefined : JSON.parse(JSON.stringify(o)));
  function erro(code, msg) { const e = new Error(msg || code); e.code = code; return e; }
  class FieldPath { constructor(...segs) { this.segs = segs; } }
  const deleteField = () => ({ __op: 'delete' });
  const serverTimestamp = () => ({ __op: 'ts' });

  /* ---------------- login ---------------- */
  const auth = { currentUser: null, ouvintes: [], pronto: false, languageCode: '' };
  async function post(url, body) {
    try {
      const r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
      return await r.json();
    } catch (e) { throw erro('auth/network-request-failed'); }
  }
  function fazUser(u) {
    return { uid: u.uid, email: u.email, emailVerified: !!u.verificado, displayName: u.nome || '', getIdToken: async () => 'token' };
  }
  function guardar() {
    if (auth.currentUser) localStorage.setItem('mock-user', JSON.stringify({ uid: auth.currentUser.uid, email: auth.currentUser.email, verificado: auth.currentUser.emailVerified, nome: auth.currentUser.displayName }));
    else localStorage.removeItem('mock-user');
  }
  function avisarAuth() { for (const f of auth.ouvintes) setTimeout(() => f(auth.currentUser), 0); }
  function initializeAuth() {
    const salvo = localStorage.getItem('mock-user');
    auth.currentUser = salvo ? fazUser(JSON.parse(salvo)) : null;
    auth.pronto = true;
    setTimeout(avisarAuth, 30);
    return auth;
  }
  function onAuthStateChanged(a, cb) {
    a.ouvintes.push(cb);
    return () => { a.ouvintes = a.ouvintes.filter(x => x !== cb); };
  }
  async function signInWithEmailAndPassword(a, email, senha) {
    const j = await post('/api/auth/login', { email, senha });
    if (!j.ok) throw erro(j.code);
    a.currentUser = fazUser(j.user); guardar(); avisarAuth();
    return { user: a.currentUser };
  }
  async function createUserWithEmailAndPassword(a, email, senha) {
    const j = await post('/api/auth/signup', { email, senha });
    if (!j.ok) throw erro(j.code);
    a.currentUser = fazUser(j.user); guardar(); avisarAuth();
    return { user: a.currentUser };
  }
  async function sendEmailVerification(u, cfg) { await post('/api/auth/enviar', { tipo: 'confirmar', email: u.email, url: cfg && cfg.url }); }
  async function sendPasswordResetEmail(a, email) { await post('/api/auth/enviar', { tipo: 'senha', email }); }
  async function signOut(a) { a.currentUser = null; guardar(); avisarAuth(); }
  async function updateProfile(u, p) { await post('/api/auth/profile', { email: u.email, nome: p.displayName }); u.displayName = p.displayName; guardar(); }
  async function reload(u) {
    let j;
    try { j = await (await fetch('/api/auth/user?email=' + encodeURIComponent(u.email))).json(); } catch (e) { throw erro('auth/network-request-failed'); }
    if (j.ok) { u.emailVerified = !!j.user.verificado; u.displayName = j.user.nome || u.displayName; guardar(); }
  }

  /* ---------------- banco ---------------- */
  const db = { espelho: {}, sincronizado: false, online: false, fila: [], ouvintes: new Set(), terminado: false, negadas: [], acordar: null, polls: 0 };
  const usuario = () => (auth.currentUser ? auth.currentUser.email : '');
  function doc(d, ...segs) { const path = segs.join('/'); return { tipo: 'doc', path, id: segs[segs.length - 1], col: segs[0] }; }
  function collection(d, path) { return { tipo: 'col', path }; }
  function valorLocal(v) {
    if (Array.isArray(v)) return v.map(valorLocal);
    if (v && typeof v === 'object') {
      if (v.__op === 'ts') return { __ts: Date.now() };
      const o = {};
      for (const [k, x] of Object.entries(v)) { if (x && x.__op === 'delete') continue; o[k] = valorLocal(x); }
      return o;
    }
    return v;
  }
  function hidratar(v) {
    if (Array.isArray(v)) return v.map(hidratar);
    if (v && typeof v === 'object') {
      if (typeof v.__ts === 'number') { const ms = v.__ts; return { seconds: Math.floor(ms / 1000), nanoseconds: 0, toMillis: () => ms, toDate: () => new Date(ms) }; }
      const o = {};
      for (const [k, x] of Object.entries(v)) o[k] = hidratar(x);
      return o;
    }
    return v;
  }
  function aplicarLocal(vista, w) {
    if (w.op === 'delete') { delete vista[w.path]; return; }
    if (w.op === 'set') { const base = w.merge && vista[w.path] ? vista[w.path] : {}; vista[w.path] = { ...base, ...valorLocal(w.data) }; return; }
    const d = vista[w.path];
    if (!d) return; // update num documento que não existe: não aplica (o servidor recusa)
    for (const [segs, val] of w.fields) {
      let alvo = d;
      for (const s of segs.slice(0, -1)) { if (!alvo[s] || typeof alvo[s] !== 'object') alvo[s] = {}; alvo = alvo[s]; }
      if (val && val.__op === 'delete') delete alvo[segs[segs.length - 1]];
      else alvo[segs[segs.length - 1]] = valorLocal(val);
    }
  }
  function vista() {
    const v = clone(db.espelho);
    const pend = new Set();
    for (const m of db.fila) for (const w of m.writes) { aplicarLocal(v, w); pend.add(w.path); }
    return { v, pend };
  }
  const negada = path => {
    const c = path.split('/')[0];
    if (c === 'membros' && path === 'membros/' + usuario()) return false;
    return db.negadas.includes(c);
  };
  function emitir(L, v, pend) {
    if (L.errado) return;
    // como no Firestore: o primeiro retrato vem da cópia local; a resposta do servidor vem depois
    const doServidor = db.online && db.polls > L.desde;
    const fromCache = !doServidor;
    if (L.ref.tipo === 'doc') {
      if (doServidor && negada(L.ref.path)) { L.errado = true; setTimeout(() => L.err && L.err(erro('permission-denied')), 0); return; }
      const d = v[L.ref.path];
      const json = d ? JSON.stringify(d) : '';
      const hp = pend.has(L.ref.path);
      if (L.primeiro && json === L.json && (!L.opts.includeMetadataChanges || (hp === L.hp && fromCache === L.fc))) return;
      L.primeiro = true; L.json = json; L.hp = hp; L.fc = fromCache;
      const snap = { id: L.ref.id, exists: () => !!d, data: () => (d ? hidratar(clone(d)) : undefined), metadata: { fromCache, hasPendingWrites: hp } };
      try { L.next(snap); } catch (e) { console.error(e); }
      return;
    }
    const col = L.ref.path;
    if (doServidor && db.negadas.includes(col)) { L.errado = true; setTimeout(() => L.err && L.err(erro('permission-denied')), 0); return; }
    const atuais = new Map();
    for (const [p, d] of Object.entries(v)) {
      const i = p.indexOf('/');
      if (p.slice(0, i) === col) atuais.set(p.slice(i + 1), { d, json: JSON.stringify(d), hp: pend.has(p) });
    }
    const mud = [];
    for (const [id, x] of atuais) {
      const a = L.docs.get(id);
      if (!a) mud.push({ type: 'added', id, x });
      else if (a.json !== x.json) mud.push({ type: 'modified', id, x });
      else if (a.hp !== x.hp) mud.push({ type: 'modified', id, x, meta: true });
    }
    for (const [id, a] of L.docs) if (!atuais.has(id)) mud.push({ type: 'removed', id, x: a });
    const metaMudou = L.fc !== fromCache;
    const dadosMudaram = mud.some(m => !m.meta);
    if (L.primeiro && !dadosMudaram && (!L.opts.includeMetadataChanges || (!mud.length && !metaMudou))) { L.docs = atuais; L.fc = fromCache; return; }
    L.primeiro = true; L.docs = atuais; L.fc = fromCache;
    const fazDoc = (id, x) => ({ id, exists: () => true, data: () => hidratar(clone(x.d)), metadata: { fromCache, hasPendingWrites: x.hp } });
    const docs = Array.from(atuais.entries()).map(([id, x]) => fazDoc(id, x));
    const changes = mud.map(m => ({ type: m.type, doc: fazDoc(m.id, m.x), meta: !!m.meta }));
    const snap = { docs, size: docs.length, metadata: { fromCache, hasPendingWrites: [...atuais.values()].some(x => x.hp) },
      docChanges: o => changes.filter(c => !c.meta || (o && o.includeMetadataChanges)) };
    try { L.next(snap); } catch (e) { console.error(e); }
  }
  function emitirTodos() { const { v, pend } = vista(); for (const L of Array.from(db.ouvintes)) emitir(L, v, pend); }
  let agendado = false;
  function agendarEmissao() { if (agendado) return; agendado = true; setTimeout(() => { agendado = false; emitirTodos(); }, 0); }
  function onSnapshot(ref, a, b, c) {
    let opts = {}, next, err;
    if (typeof a === 'function') { next = a; err = b; } else { opts = a || {}; next = b; err = c; }
    const L = { ref, opts, next, err, docs: new Map(), primeiro: false, desde: db.polls };
    db.ouvintes.add(L);
    setTimeout(() => { if (db.ouvintes.has(L)) { const { v, pend } = vista(); emitir(L, v, pend); } }, 0);
    return () => db.ouvintes.delete(L);
  }
  function enfileirar(writes) {
    return new Promise((ok, falha) => {
      db.fila.push({ writes, ok, falha });
      agendarEmissao();
      if (db.acordar) db.acordar();
    });
  }
  const serial = v => clone(v);
  function setDoc(ref, data, o) { return enfileirar([{ op: 'set', path: ref.path, data: serial(data), merge: !!(o && o.merge) }]); }
  function campos(args) {
    if (args.length === 1 && args[0] && typeof args[0] === 'object' && !(args[0] instanceof FieldPath)) return Object.entries(args[0]).map(([k, v]) => [k.split('.'), serial(v)]);
    const out = [];
    for (let i = 0; i < args.length; i += 2) out.push([args[i] instanceof FieldPath ? args[i].segs : String(args[i]).split('.'), serial(args[i + 1])]);
    return out;
  }
  function updateDoc(ref, ...args) { return enfileirar([{ op: 'update', path: ref.path, fields: campos(args) }]); }
  function deleteDoc(ref) { return enfileirar([{ op: 'delete', path: ref.path }]); }
  async function getDoc(ref) { const { v } = vista(); const d = v[ref.path]; return { id: ref.id, exists: () => !!d, data: () => (d ? hidratar(clone(d)) : undefined), metadata: { fromCache: !db.online } }; }
  async function commitServidor(writes) {
    let j;
    try {
      const r = await fetch('/api/db/commit', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ email: usuario(), writes }) });
      j = await r.json();
    } catch (e) { throw erro('unavailable'); }
    return j;
  }
  async function enviarFila() {
    while (db.fila.length) {
      const m = db.fila[0];
      const j = await commitServidor(m.writes); // sem conexão: lança e a gravação fica na fila
      db.fila.shift();
      if (j.ok) { for (const w of m.writes) aplicarLocal(db.espelho, w); m.ok(); }
      else m.falha(erro(j.code));
      emitirTodos();
    }
  }
  async function laco() {
    while (!db.terminado) {
      try {
        await enviarFila();
        const r = await fetch('/api/db/estado?email=' + encodeURIComponent(usuario()), { cache: 'no-store' });
        const j = await r.json();
        db.espelho = j.docs; db.negadas = j.negadas; db.online = true; db.sincronizado = true; db.polls++;
      } catch (e) { db.online = false; }
      emitirTodos();
      await new Promise(r => { db.acordar = r; setTimeout(r, 200); });
      db.acordar = null;
    }
  }
  async function runTransaction(d, fn) {
    const writes = [];
    const tx = {
      get: async ref => {
        let j;
        try { j = await (await fetch('/api/db/doc?path=' + encodeURIComponent(ref.path) + '&email=' + encodeURIComponent(usuario()))).json(); } catch (e) { throw erro('unavailable'); }
        if (!j.ok) throw erro(j.code);
        const dd = j.data;
        return { id: ref.id, exists: () => !!dd, data: () => (dd ? hidratar(dd) : undefined) };
      },
      set: (ref, data, o) => { writes.push({ op: 'set', path: ref.path, data: serial(data), merge: !!(o && o.merge) }); return tx; },
      update: (ref, ...args) => { writes.push({ op: 'update', path: ref.path, fields: campos(args) }); return tx; },
      delete: ref => { writes.push({ op: 'delete', path: ref.path }); return tx; }
    };
    const res = await fn(tx);
    if (writes.length) {
      const j = await commitServidor(writes);
      if (!j.ok) throw erro(j.code);
      for (const w of writes) aplicarLocal(db.espelho, w);
      emitirTodos();
    }
    return res;
  }
  async function waitForPendingWrites() { while (db.fila.length) await espera(50); }
  async function terminate() { db.terminado = true; }
  async function clearIndexedDbPersistence() { /* nada a apagar no simulado */ }
  function initializeFirestore() { laco(); return db; }
  const nada = () => ({});

  window.FB = {
    initializeApp: cfg => ({ options: cfg }),
    initializeAuth, getAuth: () => auth, indexedDBLocalPersistence: {}, browserLocalPersistence: {}, onAuthStateChanged,
    signInWithEmailAndPassword, createUserWithEmailAndPassword, sendEmailVerification, sendPasswordResetEmail, signOut, updateProfile, reload,
    initializeFirestore, persistentLocalCache: nada, persistentMultipleTabManager: nada, memoryLocalCache: nada,
    doc, collection, onSnapshot, setDoc, updateDoc, deleteDoc, writeBatch: null, deleteField, FieldPath,
    serverTimestamp, getDoc, terminate, clearIndexedDbPersistence, waitForPendingWrites, runTransaction,
    __estado: () => ({ fila: db.fila.length, online: db.online, sincronizado: db.sincronizado })
  };
})();

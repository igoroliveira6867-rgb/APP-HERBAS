/* Herbas diárias — service worker (gerado por scripts/gerar-sw.mjs; não edite à mão)
   Guarda o app no aparelho para abrir rápido e sem internet.
   Os dados (Firebase) não passam por aqui: o próprio Firebase guarda a cópia deles. */
const VERSAO = 'herbas-b6e28f2e83';
const ARQUIVOS = [
  "./",
  "./index.html",
  "./app.css",
  "./app.js",
  "./firebase-config.js",
  "./manifest.webmanifest",
  "./vendor/firebase.js",
  "./vendor/xlsx.full.min.js",
  "./fonts/inter-latin-400-normal.woff2",
  "./fonts/inter-latin-500-normal.woff2",
  "./fonts/inter-latin-600-normal.woff2",
  "./fonts/inter-latin-700-normal.woff2",
  "./fonts/space-grotesk-latin-500-normal.woff2",
  "./fonts/space-grotesk-latin-600-normal.woff2",
  "./fonts/space-grotesk-latin-700-normal.woff2",
  "./icons/apple-touch-icon.png",
  "./icons/favicon-32.png",
  "./icons/favicon.svg",
  "./icons/icon-192.png",
  "./icons/icon-512.png",
  "./icons/icon-maskable-192.png",
  "./icons/icon-maskable-512.png"
];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSAO).then(c => c.addAll(ARQUIVOS.map(u => new Request(u, { cache: 'reload' })))));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(ks => Promise.all(ks.filter(k => k.startsWith('herbas-') && k !== VERSAO).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('message', e => { if (e.data === 'pular') self.skipWaiting(); });

const comPrazo = (p, ms) => new Promise((ok, falha) => {
  const t = setTimeout(() => falha(new Error('prazo')), ms);
  p.then(v => { clearTimeout(t); ok(v); }, err => { clearTimeout(t); falha(err); });
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return; // Firebase e outros sites: direto pela rede
  // A configuração do Firebase pode ser trocada: tenta a rede primeiro.
  if (url.pathname.endsWith('/firebase-config.js')) {
    e.respondWith((async () => {
      const cache = await caches.open(VERSAO);
      try {
        const r = await comPrazo(fetch(req, { cache: 'no-cache' }), 3500);
        if (r.ok) cache.put(req, r.clone());
        return r;
      } catch (err) {
        return (await cache.match(req, { ignoreSearch: true })) || fetch(req);
      }
    })());
    return;
  }
  // Abrir o app: usa a cópia guardada (as atualizações chegam pelo aviso "versão nova").
  if (req.mode === 'navigate') {
    e.respondWith(caches.match('./index.html').then(r => r || fetch(req)));
    return;
  }
  e.respondWith(caches.match(req, { ignoreSearch: true }).then(r => r || fetch(req)));
});

// Gera app/sw.js com a lista de arquivos do app e uma versão tirada do conteúdo deles.
// Quando qualquer arquivo do app muda, a versão muda e quem estiver com o app aberto
// vê o aviso "Há uma versão nova". O firebase-config.js fica fora da versão:
// o service worker busca ele na rede primeiro.
// Uso: node scripts/gerar-sw.mjs   (a publicação no GitHub Pages roda isto sozinha)
import { createHash } from 'node:crypto';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const RAIZ = join(dirname(fileURLToPath(import.meta.url)), '..', 'app');
const FIXOS = ['index.html', 'app.css', 'app.js', 'firebase-config.js', 'manifest.webmanifest',
  'vendor/firebase.js', 'vendor/xlsx.full.min.js'];
const arquivos = [...FIXOS];
for (const pasta of ['fonts', 'icons']) {
  for (const nome of readdirSync(join(RAIZ, pasta)).sort()) arquivos.push(`${pasta}/${nome}`);
}

const h = createHash('sha256');
for (const rel of arquivos) {
  if (rel === 'firebase-config.js') continue;
  h.update(rel + '\0');
  h.update(readFileSync(join(RAIZ, rel)));
}
const versao = h.digest('hex').slice(0, 10);
const lista = JSON.stringify(['./', ...arquivos.map(a => './' + a)], null, 2);

const sw = `/* Herbas diárias — service worker (gerado por scripts/gerar-sw.mjs; não edite à mão)
   Guarda o app no aparelho para abrir rápido e sem internet.
   Os dados (Firebase) não passam por aqui: o próprio Firebase guarda a cópia deles. */
const VERSAO = 'herbas-${versao}';
const ARQUIVOS = ${lista};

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
`;
writeFileSync(join(RAIZ, 'sw.js'), sw);
console.log(`app/sw.js: versão ${versao}, ${arquivos.length + 1} arquivos`);

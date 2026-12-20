// Servidor local para abrir o app no computador: http://localhost:8080
// (sem dependências; o service worker funciona em localhost).
// Uso: npm run serve   ou   node scripts/servir.mjs 8080
import { createServer } from 'node:http';
import { readFile, stat } from 'node:fs/promises';
import { join, dirname, extname, normalize } from 'node:path';
import { fileURLToPath } from 'node:url';

const APP = join(dirname(fileURLToPath(import.meta.url)), '..', 'app');
const PORTA = Number(process.argv[2]) || 8080;
const TIPOS = {
  '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8',
  '.webmanifest': 'application/manifest+json', '.json': 'application/json', '.svg': 'image/svg+xml',
  '.png': 'image/png', '.woff2': 'font/woff2', '.txt': 'text/plain; charset=utf-8'
};

createServer(async (req, res) => {
  try {
    let rel = decodeURIComponent(new URL(req.url, 'http://x').pathname);
    if (rel.endsWith('/')) rel += 'index.html';
    const arq = normalize(join(APP, rel));
    if (!arq.startsWith(APP)) { res.writeHead(403).end(); return; }
    const info = await stat(arq);
    if (!info.isFile()) { res.writeHead(404).end(); return; }
    res.writeHead(200, { 'Content-Type': TIPOS[extname(arq)] || 'application/octet-stream', 'Cache-Control': 'no-cache' });
    res.end(await readFile(arq));
  } catch (e) {
    res.writeHead(404).end('não encontrado');
  }
}).listen(PORTA, '127.0.0.1', () => console.log(`Herbas diárias em http://localhost:${PORTA}`));

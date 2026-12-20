// Refaz as bibliotecas de terceiros do app (pasta app/vendor e app/fonts).
// Só precisa rodar ao trocar a versão do Firebase, do SheetJS ou das fontes.
// Uso: npm install  &&  npm run vendor
//
// - Firebase: o app usa só as funções listadas em scripts/fb-entry.mjs.
//   O esbuild junta tudo num arquivo só, que expõe o objeto global FB
//   (window.FB.initializeApp, FB.onSnapshot…). Se o app passar a usar outra
//   função do Firebase, acrescente ela em fb-entry.mjs e rode de novo.
// - SheetJS (Excel): copiado como está; o app carrega só quando alguém abre as planilhas.
// - Fontes Inter e Space Grotesk (latin), para o app funcionar sem internet.
import { build } from 'esbuild';
import { copyFileSync, mkdirSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const RAIZ = join(dirname(fileURLToPath(import.meta.url)), '..');
const APP = join(RAIZ, 'app');
const NM = join(RAIZ, 'node_modules');
mkdirSync(join(APP, 'vendor'), { recursive: true });
mkdirSync(join(APP, 'fonts'), { recursive: true });

await build({
  entryPoints: [join(RAIZ, 'scripts', 'fb-entry.mjs')],
  bundle: true, format: 'iife', globalName: 'FB', minify: true,
  target: 'es2020', platform: 'browser', legalComments: 'eof',
  outfile: join(APP, 'vendor', 'firebase.js'), logLevel: 'info'
});

copyFileSync(join(NM, 'xlsx', 'dist', 'xlsx.full.min.js'), join(APP, 'vendor', 'xlsx.full.min.js'));

const fontes = [
  ['@fontsource/inter', 'inter', [400, 500, 600, 700]],
  ['@fontsource/space-grotesk', 'space-grotesk', [500, 600, 700]]
];
for (const [pacote, nome, pesos] of fontes) {
  for (const p of pesos) {
    const arq = `${nome}-latin-${p}-normal.woff2`;
    copyFileSync(join(NM, ...pacote.split('/'), 'files', arq), join(APP, 'fonts', arq));
  }
}
console.log('vendor e fontes prontos. Rode "npm run sw" para atualizar a versão do app.');

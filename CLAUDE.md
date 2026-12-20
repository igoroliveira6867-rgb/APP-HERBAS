# CLAUDE.md — Herbas diárias

App (PWA) de controle de mão de obra de uma pequena construtora: diárias, salários e produção
separados por obra, calendário de presenças (dia inteiro, meio período, falta), vales, descontos e
pagamentos, recibo para WhatsApp, planilhas Excel/CSV e backup JSON. A equipe inteira usa os mesmos
dados, guardados no Firebase (Auth + Firestore) do dono. Funciona sem internet e instala na tela
inicial do Android, do iPhone e do computador.

Nasceu como um artifact do Claude (cópia em `referencia/`) e foi convertido para PWA + Firebase.
Tudo (interface, comentários, mensagens de commit, documentação) é em **português do Brasil**.

## Estrutura

```
app/                    o que vai para o ar (GitHub Pages publica esta pasta)
  index.html            casca: cabeçalho, menu, <main id="view">; carrega os 3 scripts com defer
  app.js                o app inteiro (uma IIFE, ~2.900 linhas, sem framework)
  app.css               estilos (tema azul-gelo/tinta/rosa, modo escuro automático, celular primeiro)
  firebase-config.js    const firebaseConfig = {…} do app da Web do Firebase (não é segredo)
  sw.js                 GERADO por scripts/gerar-sw.mjs — não editar à mão
  manifest.webmanifest  nome, cores e ícones do PWA
  vendor/               firebase.js (bundle IIFE → window.FB) e xlsx.full.min.js (SheetJS)
  fonts/ icons/         fontes locais (funcionam offline) e ícones
firebase/firestore.rules  regras de segurança (e-mail do dono em emailDono())
firebase.json           aponta as regras para a CLI do Firebase
scripts/                gerar-sw.mjs · build-vendor.mjs (+ fb-entry.mjs) · servir.mjs · icones/
tests/                  Firebase simulado (servidor.py + mock-fb.js) e testes com Playwright
docs/                   CONFIGURAR.md (Firebase + publicação) · PENDENCIAS.md (próximos passos)
referencia/             versão original do Claude, só para consulta
.github/workflows/pages.yml  push na main → gera sw.js → publica app/ no GitHub Pages
```

## Comandos

- `npm run serve` → http://localhost:8080 (o service worker funciona em localhost).
- `npm run sw` → regenera `app/sw.js`. A publicação já roda isso; rode localmente se for testar o cache.
- `npm install && npm run vendor` → refaz `app/vendor/firebase.js` e copia SheetJS e fontes.
  Só ao trocar versões ou ao usar uma função nova do Firebase (acrescente em `scripts/fb-entry.mjs`).
- `npm run regras` → publica `firebase/firestore.rules` (precisa de `npx firebase-tools login` e `firebase use`).
- Testes (Python 3 + Playwright): `pip install playwright` e `python -m playwright install chromium`, depois
  `npm test` (ou `python tests/cenario.py` e `python tests/extra.py`) e `npm run test:sdk`.
  Detalhes em `tests/README.md`. Rode os testes antes de cada push que mexa em `app/app.js` ou nas regras.
  Na sessão do Claude Code na nuvem: `pip install playwright` e `CHROME_PATH=/opt/pw-browsers/chromium`
  (o Chromium já vem instalado; não rode `playwright install`).

Repositório: `igoroliveira6867-rgb/APP-HERBAS`. Publicação: https://igoroliveira6867-rgb.github.io/APP-HERBAS/
(só a `main` publica).

## Como o app.js está organizado

Seções, na ordem do arquivo (procure pelos comentários `/* ---- … */`):
constantes → utilidades (`esc`, `parseNum`, `brl`, `r2`) → datas (sempre texto local `AAAA-MM-DD`,
competência `AAAA-MM`, nunca `Date` em UTC) → estado `S` (config, obras, pessoas, vinculos) e `UI`
→ cálculos (`calcular`/`calc`, memo por `REV`; `mudou()` invalida) → **armazenamento Firebase**
→ **login e acesso** → backup (`normalizarBackup`, `limparVinculo`) → exemplo → telas
(`render`, `vHome`, `vObra`, `vCadastros`, `vExtrato`, `vConfig`, `vPresencas`, `vAcesso`) → modais (`abrirObra`,
`abrirPessoa`, `abrirVinc`, `abrirLanc`, `abrirRecibo`…) → planilhas (CSV PT-BR e XLSX) → entrega de
arquivos → navegação por `#hash` → presenças → ações → início.

Eventos por delegação: `data-act` → objeto `A`, `data-ch` (change) → `CH`, `data-in` (input) → `IN`,
`<form data-form>` → mapa no listener de `submit`. Novos botões seguem esse padrão.

Regras de código:
- Todo texto vindo de dado (nome, observação, e-mail…) entra no HTML por `esc()`.
- Alterar dados só por `gravarItem(col, obj, atraso)`, `apagarItem(col, id)` e `gravarConfig(cfg)`,
  sempre depois de `podeEditar()` (ou `exigirAdmin()` para ações que afetam a equipe toda).
- Redesenhar: `renderManter()` (mantém foco e rolagem). O que chega da nuvem usa `agendarRender()`,
  que espera o campo em foco perder o foco. O que foi digitado e não salvo em `form[data-form=empresa]`
  e `form[data-form=membro]` fica em `VSUJO` e volta depois do redesenho.
- Nada de `alert/confirm/prompt`: use `confirmar()`, `abrirModal()` e `toast()`.
- Dinheiro: `r2()` para arredondar; mostrar com `brl()`; ler com `parseNum()` (aceita 180,50 e 1.500,00).

## Dados no Firestore

`config/empresa` · `obras/{id}` · `pessoas/{id}` · `vinculos/{id}` · `membros/{email}` · `publico/{codigo}`

- `publico/{codigo}`: link das presenças de uma pessoa, lido **sem login** (regras: `get` livre, `list` proibido).
  O código (24 caracteres aleatórios, `novoToken()`) fica em `pessoas/{id}.link`; o link é `#ver-<nome>-<codigo>`.
  Conteúdo: nome, empresa e, por mês, obra + função + presenças (sem valores). `sincronizarPublicos()` refaz e
  grava se mudou, 1,5 s depois de cada gravação feita neste aparelho (só admin/editor). Pessoa excluída ou link
  trocado/desativado → `apagarLinkAntigo()` apaga o documento velho. Sem as regras novas publicadas, o app avisa
  uma vez e não insiste (`Store.pubSemRegra`).

- Vínculo = pessoa + obra + mês (`comp`), com `presencas` (mapa por data `{p: 1|0.5|0, obs?, ig?}`) e
  lançamentos. **Na nuvem os lançamentos ficam no mapa `lanc.{id}`; no app, na lista `lancamentos`**
  (`paraNuvem`/`daNuvem` convertem). O backup JSON continua usando a lista.
- Gravação por diferença: `BASE` guarda o último estado conhecido de cada documento; `diferencas()`
  gera `updateDoc` com `FieldPath(campo, subchave)` para `presencas` e `lanc`, e campo inteiro para o
  resto. Documento novo vai com `setDoc`. Assim duas pessoas lançam no mesmo vínculo sem se apagar.
- `T`: atrasos por documento (calendário espera 700 ms para juntar toques). `REMOTO`: o que chegou da
  nuvem enquanto havia alteração local esperando; é aplicado depois do envio. `LOTE`: importação,
  exemplo e "apagar tudo" (`gravarLote`, um `setDoc`/`deleteDoc` por documento, sem `writeBatch`).
- Offline: `persistentLocalCache`. O app libera edição depois do primeiro retrato (do aparelho ou da
  nuvem). `textoStatus()` explica a situação no topo. Ao fechar ou esconder o app, `descarregarPendentes()`
  manda o que estava esperando para a fila do Firestore.
- Ao sair (`sair()`), o app espera as gravações pendentes, faz `signOut`, `terminate` e
  `clearIndexedDbPersistence` (apaga a cópia local) e recarrega.

## Acesso

- Firebase Auth e-mail/senha; só vale com e-mail confirmado (`email_verified` nas regras).
- Papéis em `membros/{email}`: `admin` (tudo + equipe), `editor` (lança e edita), `leitor` (só consulta).
- `leitor` vê só as abas Presenças e Config enxuta (conta, instalar, conexão). `render()` manda qualquer outra
  aba para `presencas` (`soConsulta()`, `ABAS_CONSULTA`). Na aba Presenças vê só a pessoa ligada à conta
  (`membros/{email}.pessoaId`, escolhida pelo admin em Config › Equipe; `vMinhasPresencas`). Admin e editor
  abrem o painel da equipe toda por `#presencas`. Isso é só na tela (decisão da dona): as regras deixam o
  `leitor` ler os vínculos inteiros.
- Link das presenças (`#ver-…`, `Store.fase = 'publico'`, `vPublico`): abre sem login, mesmo com alguém logado no
  aparelho. Sem ninguém logado, o app lembra o código (`localStorage`), e o ícone da tela inicial abre as
  presenças; "Sou da equipe" esquece o código e volta para a tela de entrar.
- Dono: o e-mail em `emailDono()` nas regras. No primeiro acesso ele vira admin por `runTransaction`
  (`tentarComoDono`). Os outros ficam em "Acesso aguardando liberação" até um admin liberar o e-mail
  em Config › Equipe; o app entra sozinho quando o cadastro aparece (`vigiarMembro`).
- Acesso retirado → o app apaga a cópia local e volta para a tela de espera.
- **As regras estão duplicadas no simulador `tests/servidor.py`. Mudou `firebase/firestore.rules`,
  mude o simulador também, e vice-versa.**

## PWA

`manifest.webmanifest` + `sw.js` (lista de arquivos e versão pelo hash do conteúdo; `firebase-config.js`
é buscado na rede primeiro, com 3,5 s de prazo). Versão nova → aviso "Há uma versão nova" → `atualizarApp()`
salva a tela em `sessionStorage` e recarrega. Instalação: `beforeinstallprompt` no Android/computador
e instruções no iPhone (`instalarApp`). Downloads: no iPhone vão pela tela de compartilhar.

## Cuidados

- O repositório é público: **nunca** colocar dados da empresa (backups, planilhas) aqui. Os dados
  ficam só no Firebase. O `.gitignore` já bloqueia `*backup*.json`, `.xlsx` e `.csv` do app.
- `firebase-config.js` não é segredo, mas confira que aponta para o projeto certo antes do push.
- Depois de mudar qualquer arquivo de `app/`, a versão do `sw.js` muda na publicação; para testar
  localmente o aviso de versão nova, rode `npm run sw`.
- O simulador não cobre tudo do Firestore real (ex.: fila de gravações que sobrevive a recarregar a
  página). Mudança na camada de armazenamento pede teste em celular de verdade, com e sem internet.

Próximos passos e ideias: `docs/PENDENCIAS.md`. Configuração do zero: `docs/CONFIGURAR.md`.

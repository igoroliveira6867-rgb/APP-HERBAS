# Pendências e próximos passos

## Para colocar no ar (fazer primeiro)

- [x] Código no repositório `igoroliveira6867-rgb/APP-HERBAS` (20/12/2026), testes do simulador passando.
- [x] Repositório público, Pages com origem "GitHub Actions" e publicação funcionando em
      https://igoroliveira6867-rgb.github.io/APP-HERBAS/.
- [x] Projeto Firebase `app-herbas` criado e configuração do app da Web em `app/firebase-config.js`.
- [x] E-mail do dono em `firebase/firestore.rules`.
- [x] Login por e-mail/senha ligado e `igoroliveira6867-rgb.github.io` nos domínios autorizados.
- [x] Firestore criado (modo produção) e `firebase/firestore.rules` publicado pelo console.
- [x] Primeiro acesso da dona (mariaherbas60@gmail.com) no celular: conta criada, e-mail confirmado e
      entrada como Administrador (20/12/2026). Isso confirma que as regras publicadas estão valendo.
- [ ] Publicar de novo as regras do Firestore (entrou `publico/{codigo}`, para o link das presenças).
- [ ] Liberar a equipe em Config › Equipe e instalar o app na tela inicial dos celulares.
      Para cada "Só consulta", escolher em "Vê as presenças de" o nome da pessoa no cadastro.
- [ ] Teste real: dono cria a conta e confirma o e-mail; libera um editor; os dois lançam no mesmo vínculo
      ao mesmo tempo, um deles sem internet; conferir que tudo se junta.
- [ ] Importar o backup da versão do Claude, se houver dados lá.

Passo a passo em `docs/CONFIGURAR.md`.

## O que já foi feito (dez/2026)

- Conversão do artifact do Claude (`referencia/`) para PWA: manifest, service worker com aviso de versão
  nova, ícones, fontes locais, instalação no Android/iPhone/computador, downloads pela tela de compartilhar
  no iPhone.
- Armazenamento trocado do banco do Claude pelo Firestore, com cópia offline e gravação só dos campos que
  mudaram (dia do calendário, lançamento).
- Login (entrar, criar conta, esqueci a senha, confirmar e-mail), tela de espera para quem não foi
  liberado, tela Equipe com papéis (Administrador, Editor, Só consulta) e convite pelo WhatsApp.
- Painel de Presenças para a "Só consulta" (20/12/2026): calendário do mês, por obra, com verde (dia
  inteiro), amarelo (meio período) e vermelho (falta), sem valores e sem botões de editar. A pessoa vê só
  as próprias presenças (o administrador liga a conta a um nome em Config › Equipe). Administradores e
  editores veem a equipe toda em `#presencas`, com filtro por obra e busca pelo nome.
- Link das presenças (20/12/2026): na ficha da pessoa, o administrador cria um link com o nome dela e manda
  pelo WhatsApp; quem abre vê o calendário sem conta e sem ser liberado. Precisa das regras novas
  (`publico/{codigo}`) publicadas no console.
  Decisão da dona: basta esconder os valores na tela. As regras continuam deixando a "Só consulta" ler
  os vínculos inteiros, e isso não precisa mudar.
- "Lançado por" em cada vale, desconto e pagamento (tela, extrato, planilhas).
- Ações que mexem nos dados de todos (exemplo, importar backup, apagar tudo) só para administradores.
- Testes com Firebase simulado: 20 conferências em `tests/cenario.py` (4 pessoas ao mesmo tempo, uma sem
  internet), `tests/extra.py` (login e sair) e `tests/sdk-real.py` (SDK real e reabrir sem internet).
  No projeto Firebase de verdade (`app-herbas`), já testado: criar a conta da dona e entrar como
  Administrador. Falta o teste com a equipe (ver acima).

## Ideias e melhorias (não começar sem combinar)

- Botão "Presenças" no menu também para administradores e editores (hoje abrem por `#presencas`).
- Recibo em PDF para imprimir e assinar, além do texto do WhatsApp.
- Foto do comprovante de pagamento (Firebase Storage), com limite de tamanho.
- Validação mínima do formato dos documentos nas regras do Firestore.
- Firebase App Check, se aparecer uso indevido.
- Dividir `app/app.js` em módulos ES (`<script type="module">`) se ficar grande demais, mantendo sem
  etapa de build obrigatória.
- Testes no simulador para gravações pendentes que sobrevivem a recarregar a página (o Firestore real
  cobre isso, o simulador não).

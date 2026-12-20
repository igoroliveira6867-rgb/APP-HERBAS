# Configurar o Firebase e publicar o app

Passo a passo para colocar o Herbas diárias no ar pela primeira vez. Leva uns 20 minutos no computador.
Onde dá para fazer pela linha de comando (Claude Code), o comando vem junto.

## 1. Projeto no Firebase

1. Entre em https://console.firebase.google.com com a conta Google do dono e clique em **Criar um projeto**
   (ex.: `herbas-diarias`). Pode desligar o Google Analytics. Plano **Spark** (gratuito, sem cartão).
   - CLI: `npx firebase-tools login` e `npx firebase-tools projects:create herbas-diarias-<sufixo>`
     (o id precisa ser único no mundo).
2. Registre um **app da Web** (ícone `</>`), apelido "Herbas diárias", **sem** marcar Firebase Hosting.
   - CLI: `npx firebase-tools apps:create web "Herbas diárias" --project <id>`
3. Copie o bloco `const firebaseConfig = { … };` para `app/firebase-config.js`, no lugar do exemplo
   (sem as linhas `import`).
   - CLI: `npx firebase-tools apps:sdkconfig web <appId> --project <id>`
   - Se perder a tela: engrenagem › Configurações do projeto › Geral › Seus apps › Config.

## 2. Login por e-mail e senha

Console › **Authentication** › Vamos começar › **Método de login** (Sign-in method) › **E-mail/senha** ›
ligue só a primeira chave › Salvar. (Não existe comando simples na CLI para isso; é um clique no console.)

## 3. Banco de dados e regras

1. Console › **Firestore Database** › Criar banco de dados. Edição **Standard**, local
   **southamerica-east1 (São Paulo)**, modo **produção**.
   - CLI: `npx firebase-tools firestore:databases:create "(default)" --location southamerica-east1 --project <id>`
2. Em `firebase/firestore.rules`, troque `seu-email@exemplo.com` pelo e-mail do dono, **em minúsculas**.
   É com esse e-mail que o dono vai criar a conta no app; ele vira administrador no primeiro acesso.
3. Publique as regras:
   - CLI: `npx firebase-tools use --add` (escolha o projeto) e `npm run regras`
   - Ou cole o arquivo inteiro em Firestore Database › Regras › Publicar.
   - Sempre que `firebase/firestore.rules` mudar no repositório, publique de novo. Em 20/12/2026 entrou
     `publico/{codigo}` (link das presenças sem login): sem essa parte, o link não é criado e o app avisa.

## 4. Publicar no GitHub Pages

O código já está no repositório `igoroliveira6867-rgb/APP-HERBAS`.

1. O GitHub Pages gratuito só publica repositório **público**. Uma vez só:
   **Settings › General › Danger Zone › Change visibility › Public**.
   - CLI: `gh repo edit igoroliveira6867-rgb/APP-HERBAS --visibility public --accept-visibility-change-consequences`
2. Uma vez só: **Settings › Pages › Build and deployment › Source: GitHub Actions**.
   - CLI: `gh api -X POST repos/igoroliveira6867-rgb/APP-HERBAS/pages -f build_type=workflow`
3. Cada push na `main` roda `.github/workflows/pages.yml`: gera o `sw.js` e publica a pasta `app/`.
   O endereço fica **https://igoroliveira6867-rgb.github.io/APP-HERBAS/** (aparece em Settings › Pages e na
   aba Actions). As branches de trabalho (`claude/…`) não publicam: só o que entra na `main`.
4. Console › Authentication › **Configurações** (Settings) › **Domínios autorizados** › Adicionar domínio ›
   `igoroliveira6867-rgb.github.io`. Assim o e-mail de confirmação tem o botão que volta direto para o app.

O código fica público, e isso é normal: os dados **não** ficam no GitHub, ficam no Firebase, protegidos
pelas regras.

## 5. Primeiro acesso

1. Abra o endereço no celular, toque em **Criar conta** com o e-mail do dono, confirme pelo link que chega
   no e-mail (olhe o Spam) e toque em **Já confirmei**. Entra como Administrador.
2. Dados da versão do Claude: lá, Config › Backup › Exportar backup (.json); aqui, Obras › Importar backup
   (ou Config › Backup › Importar).
3. Config › **Equipe** › Liberar uma pessoa (e-mail + acesso) › **Convidar pelo WhatsApp**. A pessoa cria a
   conta com o mesmo e-mail e confirma pelo e-mail.
4. Instalar: Android (Chrome) menu ⋮ › Instalar app; iPhone (Safari) Compartilhar › Adicionar à Tela de Início;
   computador, ícone de instalar na barra de endereço.

## Limites do plano gratuito

50 mil leituras e 20 mil gravações por dia e 1 GB guardado. Para uma empresa pequena sobra muito. Sem cartão
cadastrado, nada é cobrado: se um dia passar do limite, as gravações param até o dia seguinte e o app avisa.

## Se aparecer…

| Mensagem no app | O que fazer |
|---|---|
| Falta configurar o Firebase | `app/firebase-config.js` ainda com o exemplo, ou colado com `import` (passo 1.3) |
| O login por e-mail e senha não está ativado | Passo 2 |
| Falta criar o banco de dados | Passo 3.1 |
| Sem acesso aos dados (para o dono) | Regras não publicadas, ou e-mail nelas diferente do da conta (passo 3) |
| Acesso aguardando liberação | Liberar o e-mail em Config › Equipe; para o dono, conferir o e-mail nas regras |
| E-mail de confirmação não chegou | Olhar o Spam e tocar em "Reenviar e-mail" |
| O link das presenças não pôde ser salvo | Publicar as regras de novo (passo 3), com a parte `publico/{codigo}` |
| Falta ligar o seu acesso ao seu nome (Só consulta) | Config › Equipe › ao lado do e-mail, escolher em "Vê as presenças de" |

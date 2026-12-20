# Herbas diárias

Controle de mão de obra por obra para construtora: **diárias, salários e produção**, calendário de
presenças com meio período, vales, descontos e pagamentos, **recibo para WhatsApp** e **planilhas
Excel/CSV**. A equipe toda usa os **mesmos dados**, com login e níveis de acesso, e o app funciona
**sem internet** (sincroniza quando a conexão volta).

É um PWA: abre pelo navegador e instala na tela inicial do **Android**, do **iPhone** e do computador.

## Como funciona

- O código fica aqui no GitHub e é publicado no **GitHub Pages** a cada push na `main`, em
  https://igoroliveira6867-rgb.github.io/APP-HERBAS/.
- Os **dados ficam no Firebase** (Firestore) do dono, no plano gratuito, nunca no repositório.
- Cada pessoa entra com e-mail e senha. Um administrador libera quem pode entrar, em Config › Equipe:

| Acesso | Pode |
|---|---|
| Administrador | tudo, inclusive liberar, mudar e tirar acessos |
| Editor | lançar e editar obras, pessoas, vínculos, presenças e lançamentos |
| Só consulta | só as **próprias presenças**: o calendário do mês, por obra, com dia inteiro em verde, meio período em amarelo e falta em vermelho (sem valores). O administrador escolhe de quem são as presenças em Config › Equipe |

**Link das presenças:** em Cadastros › Pessoas › Editar, o administrador cria um link com o nome da pessoa
e manda pelo WhatsApp. Quem abre o link vê o mesmo calendário, **sem precisar de conta** nem de ser
liberado. Dá para desativar o link a qualquer momento.

## Primeira configuração

Siga [docs/CONFIGURAR.md](docs/CONFIGURAR.md): projeto no Firebase, login por e-mail, Firestore com as
regras de [firebase/firestore.rules](firebase/firestore.rules), GitHub Pages e primeiro acesso do dono.

## Desenvolvimento

```
npm run serve        # http://localhost:8080
npm test             # testes com Firebase simulado (ver tests/README.md)
npm run sw           # regenera app/sw.js (a publicação também faz)
npm run regras       # publica as regras do Firestore (CLI do Firebase)
```

Arquitetura, convenções e cuidados: [CLAUDE.md](CLAUDE.md). Próximos passos: [docs/PENDENCIAS.md](docs/PENDENCIAS.md).

Bibliotecas de terceiros: [app/vendor/LICENCAS.txt](app/vendor/LICENCAS.txt).

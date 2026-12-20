# Testes

Os testes rodam o app num Chromium controlado pelo Playwright, contra um **Firebase simulado**
(`servidor.py` + `mock-fb.js`). O simulador tem login, banco com cópia local por aba (como o Firestore)
e as **mesmas regras** de `firebase/firestore.rules`. Não precisa de projeto Firebase nem de internet.

## Preparar (uma vez)

```
pip install playwright
python -m playwright install chromium
```

Para usar o Chrome instalado no computador em vez do Chromium do Playwright, defina `CHROME_PATH`
com o caminho do executável.

## Rodar (na raiz do repositório)

| Comando | O que confere |
|---|---|
| `python tests/cenario.py` | Dono vira admin; libera editor e só consulta; exemplo; editor e dono lançando no mesmo vínculo ao mesmo tempo; editor sem internet e tudo se juntando depois; só consulta vê só as próprias presenças (cores, sem valores) e não altera; link das presenças sem login (cria, atualiza sozinho, lembra no aparelho, desativa); pessoa não liberada espera e entra sozinha; tirar acesso; CSV e Excel; recibo |
| `python tests/extra.py` | Senha errada, esqueci a senha, senhas diferentes, e-mail não confirmado, dados da empresa, sair e entrar de novo |
| `python tests/sdk-real.py` | SDK real do Firebase: tela "Falta configurar", tela de entrar com configuração inventada e app reabrindo sem internet pelo service worker |

`npm test` roda os dois primeiros. Cada um termina listando as conferências e os erros de console
(os `ERR_INTERNET_DISCONNECTED` do editor no `cenario.py` são esperados: ele fica sem internet de propósito).

## Simulador à mão

`python tests/servidor.py app 8765 dono@teste.com` e abra http://127.0.0.1:8765. Contas novas ficam
"sem e-mail confirmado" até você chamar
`curl -X POST localhost:8765/api/teste/verificar -H "Content-Type: application/json" -d "{\"email\":\"dono@teste.com\"}"`.
`GET /api/teste/db` mostra o banco, o registro de gravações e os e-mails "enviados".

Mudou as regras do Firestore? Mude `pode_ler`/`pode_gravar` em `servidor.py` do mesmo jeito.

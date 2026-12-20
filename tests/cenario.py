"""Cenário completo com o Firebase simulado: dono, editor, só consulta e pessoa não liberada,
duas pessoas lançando no mesmo vínculo, uma delas sem internet."""
import os, sys, subprocess, time, json, urllib.request
AQUI = os.path.dirname(os.path.abspath(__file__))
APP = os.path.join(AQUI, '..', 'app')
CHROME = os.environ.get('CHROME_PATH') or None   # vazio: usa o Chromium do Playwright
def abrir_navegador(p):
    return p.chromium.launch(executable_path=CHROME, args=['--no-sandbox'])
def subir_servidor(porta, dono='dono@teste.com'):
    srv = subprocess.Popen([sys.executable, os.path.join(AQUI, 'servidor.py'), APP, str(porta), dono])
    time.sleep(1.0)
    return srv
from playwright.sync_api import sync_playwright

PORTA = 8766
BASE = f'http://127.0.0.1:{PORTA}'
srv = subir_servidor(PORTA)

def api(path, body=None):
    req = urllib.request.Request(BASE + path, data=json.dumps(body).encode() if body is not None else None, headers={'Content-Type': 'application/json'})
    return json.loads(urllib.request.urlopen(req).read())
def db(): return api('/api/teste/db')['db']
def esperar(cond, desc, t=10):
    t0 = time.time()
    while time.time() - t0 < t:
        try:
            if cond(): return True
        except Exception:
            pass
        time.sleep(0.15)
    raise AssertionError('não aconteceu: ' + desc)

ok = []
def confere(cond, desc):
    if not cond: raise AssertionError('falhou: ' + desc)
    ok.append(desc); print('  ✓', desc)

erros = []
def nova_pagina(nav, nome, largura=390, altura=844):
    ctx = nav.new_context(viewport={'width': largura, 'height': altura}, device_scale_factor=1, service_workers='block', accept_downloads=True)
    pg = ctx.new_page()
    pg.on('console', lambda m: erros.append(f'{nome} [{m.type}] {m.text}') if m.type == 'error' else None)
    pg.on('pageerror', lambda e: erros.append(f'{nome} [pageerror] {e}'))
    return ctx, pg

def criar_conta(pg, nome, email, senha='segredo1'):
    pg.goto(BASE + '/')
    pg.wait_for_selector('form[data-form=entrar]', timeout=8000)
    pg.click('button[data-k=criar]')
    pg.fill('#ac-nome', nome); pg.fill('#ac-email', email); pg.fill('#ac-senha', senha); pg.fill('#ac-senha2', senha)
    pg.click('form[data-form=criar] button[type=submit]')
    pg.wait_for_selector('button[data-act=ja-confirmei]', timeout=8000)
    api('/api/teste/verificar', {'email': email})
    pg.click('button[data-act=ja-confirmei]')

def status(pg): return pg.evaluate('document.querySelector("#st-txt").textContent')
def toast(pg): return pg.evaluate('document.querySelector("#toast").textContent')
VJ = 'v-ex-joao-alpha'
def vinc(): return db().get('vinculos/' + VJ, {})

try:
    with sync_playwright() as p:
        nav = abrir_navegador(p)
        print('1. Dono cria a conta e vira administrador')
        ca, A = nova_pagina(nav, 'dono')
        criar_conta(A, 'Igor', 'dono@teste.com')
        A.wait_for_selector('.welcome', timeout=10000)
        confere(db()['membros/dono@teste.com']['papel'] == 'admin', 'dono virou administrador')

        print('2. Libera editor e só consulta na tela Equipe')
        A.click('.tabs [data-tab=config]')
        A.wait_for_selector('form[data-form=membro]')
        for email, papel in (('editor@teste.com', 'editor'), ('leitor@teste.com', 'leitor')):
            A.fill('#eq-email', email); A.select_option('#eq-papel', papel)
            A.click('form[data-form=membro] button[type=submit]')
        esperar(lambda: 'membros/editor@teste.com' in db() and 'membros/leitor@teste.com' in db(), 'membros gravados')
        esperar(lambda: A.locator('.eq-list li').count() == 3, 'lista da equipe com 3 pessoas')
        confere(db()['membros/leitor@teste.com']['papel'] == 'leitor', 'papéis gravados')
        

        print('3. Carrega os dados de exemplo')
        A.click('.tabs [data-tab=obras]')
        A.click('.welcome [data-act=exemplo-carregar]')
        esperar(lambda: len([k for k in db() if k.startswith('vinculos/')]) == 7, '7 vínculos de exemplo no servidor')
        v = vinc()
        confere('lanc' in v and isinstance(v['lanc'], dict) and 'lancamentos' not in v, 'lançamentos guardados como mapa por id')
        A.wait_for_selector('.grid-obras', timeout=8000)

        print('4. Editor entra e vê os mesmos dados')
        cb, B = nova_pagina(nav, 'editor')
        criar_conta(B, 'Maria', 'editor@teste.com')
        B.wait_for_selector('.grid-obras', timeout=10000)
        confere(B.locator('.obra').count() == 2, 'editor vê as 2 obras')

        print('5. Duas pessoas no mesmo vínculo ao mesmo tempo')
        for pg in (A, B):
            pg.goto(BASE + '/#obra-o-ex-alpha'); pg.wait_for_selector(f'[data-vcard="{VJ}"]')
            pg.click(f'button[data-act=tog][data-v="{VJ}"][data-s=pres]')
            pg.click(f'button[data-act=tog][data-v="{VJ}"][data-s=lanc]')
        A.click(f'button.day[data-v="{VJ}"][data-d="2026-12-28"]')
        B.click(f'button[data-act=novo-lanc][data-v="{VJ}"][data-t=vale]')
        B.fill('#lf-valor', '75,00'); B.fill('#lf-obs', 'vale do editor')
        B.click('button[form=f-lanc]')
        esperar(lambda: vinc()['presencas'].get('2026-12-28', {}).get('p') == 1 and any(l.get('obs') == 'vale do editor' for l in vinc()['lanc'].values()), 'dia do dono e vale do editor juntos no servidor')
        confere(len(vinc()['lanc']) == 3, 'os 2 vales antigos continuam lá (3 no total)')
        esperar(lambda: A.locator('.llist li', has_text='vale do editor').count() == 1, 'dono vê o vale do editor')
        esperar(lambda: 'por Maria' in A.locator('.llist').inner_text(), 'vale mostra quem lançou')
        esperar(lambda: 'p1' in B.get_attribute(f'button.day[data-v="{VJ}"][data-d="2026-12-28"]', 'class'), 'editor vê o dia marcado pelo dono')
        upd = [w for e in api('/api/teste/db')['log'] for w in e['writes'] if w['path'] == 'vinculos/' + VJ and w['op'] == 'update']
        confere(all(len(w['fields']) <= 2 for w in upd), 'cada gravação manda só os campos mudados')

        print('6. Editor sem internet continua lançando')
        cb.set_offline(True)
        B.click(f'button.day[data-v="{VJ}"][data-d="2026-12-29"]')
        B.click(f'button[data-act=novo-lanc][data-v="{VJ}"][data-t=desconto]')
        B.fill('#lf-valor', '20'); B.fill('#lf-obs', 'desconto offline')
        B.click('button[form=f-lanc]')
        A.click(f'button.day[data-v="{VJ}"][data-d="2026-12-30"]')
        time.sleep(1.2)
        confere('Sem internet' in status(B), 'status do editor mostra “Sem internet”: ' + status(B))
        confere('2026-12-29' not in vinc()['presencas'], 'nada do editor chegou ao servidor enquanto offline')
        confere(B.locator('.llist li', has_text='desconto offline').count() == 1, 'o desconto aparece na tela do editor mesmo offline')
        cb.set_offline(False)
        esperar(lambda: '2026-12-29' in vinc()['presencas'] and '2026-12-30' in vinc()['presencas'] and any(l.get('obs') == 'desconto offline' for l in vinc()['lanc'].values()), 'ao voltar a internet, tudo se junta no servidor')
        confere(vinc()['presencas'].get('2026-12-28', {}).get('p') == 1 and len(vinc()['lanc']) == 4, 'nada se perdeu (dia 28 e 4 lançamentos)')
        esperar(lambda: status(B) == 'Sincronizado com a equipe', 'editor volta a “Sincronizado”')
        esperar(lambda: 'p1' in A.get_attribute(f'button.day[data-v="{VJ}"][data-d="2026-12-29"]', 'class'), 'dono vê o dia marcado offline')

        print('7. Só consulta vê só as próprias presenças e não altera nada')
        cc, C = nova_pagina(nav, 'leitor')
        criar_conta(C, 'Contador', 'leitor@teste.com')
        C.wait_for_selector('.pres-painel', timeout=10000)
        visiveis = C.evaluate('[...document.querySelectorAll(".tabs [data-tab]")].filter(b => !b.hidden).map(b => b.dataset.tab)')
        confere(visiveis == ['presencas', 'config'], 'só consulta tem só as abas Presenças e Config: ' + ', '.join(visiveis))
        confere('Falta ligar o seu acesso' in C.locator('.pres-painel').inner_text() and C.locator('.pres-card').count() == 0, 'sem nome ligado, não vê presença de ninguém')
        A.click('.tabs [data-tab=config]'); A.wait_for_selector('select[data-ch=membro-pessoa][data-email="leitor@teste.com"]')
        A.select_option('select[data-ch=membro-pessoa][data-email="leitor@teste.com"]', 'p-ex-joao')
        esperar(lambda: db()['membros/leitor@teste.com'].get('pessoaId') == 'p-ex-joao', 'administrador liga a conta ao João')
        esperar(lambda: C.locator(f'[data-pres-v="{VJ}"] .pday').count() > 0, 'calendário do João aparece sozinho para a só consulta')
        confere(C.locator('.pres-card').count() == 2 and C.locator('[data-pres-v="v-ex-marcos-centro"]').count() == 0 and 'João Batista Ferreira' in C.locator('h1').inner_text(),
                'só consulta vê só as presenças do João (2 obras), não as dos outros')
        cor = lambda pg, sel, d: pg.get_attribute(f'{sel} .pday[data-d="{d}"]', 'class')
        pres = vinc()['presencas']
        d1 = next(d for d, e in sorted(pres.items()) if e.get('p') == 1)
        dm = next(d for d, e in sorted(pres.items()) if e.get('p') == 0.5)
        df = next(d for d, e in sorted(pres.items()) if e.get('p') == 0)
        sel = f'[data-pres-v="{VJ}"]'
        confere('v1' in cor(C, sel, d1) and 'v05' in cor(C, sel, dm) and 'v0' in cor(C, sel, df), f'cores: {d1} verde, {dm} amarelo, {df} vermelho')
        confere(not any(x in cor(C, sel, '2026-12-31') for x in ('v1', 'v05', 'v0')), 'dia sem registro fica sem cor')
        txt = C.locator('.pres-painel').inner_text()
        confere('R$' not in txt and C.locator('.pres-painel button').count() == 0, 'painel sem valores em dinheiro e sem botões de editar')
        antes = json.dumps(vinc(), sort_keys=True)
        C.goto(BASE + '/#obra-o-ex-alpha'); time.sleep(0.6)
        confere(C.locator('.pres-painel').count() == 1 and C.locator('[data-vcard]').count() == 0 and C.evaluate('location.hash') == '#presencas', 'endereço de uma obra volta para o painel')
        C.click(f'{sel} .pday[data-d="{d1}"]')
        time.sleep(0.6)
        confere(json.dumps(vinc(), sort_keys=True) == antes, 'nada mudou no servidor')
        C.click('.tabs [data-tab=config]')
        confere(C.locator('form[data-form=membro]').count() == 0 and C.locator('#equipe').count() == 0, 'só consulta não vê a equipe nem o formulário de liberar pessoas')
        confere(C.locator('[data-act=bk-exportar]').count() == 0 and C.locator('form[data-form=empresa]').count() == 0, 'só consulta não exporta backup nem vê os dados da empresa')
        A.goto(BASE + '/#presencas'); A.wait_for_selector('.pres-painel .pres-card')
        confere(A.locator('.tabs [data-tab=obras]').is_visible() and A.locator('.tabs [data-tab=presencas]').is_hidden() and A.locator('.pres-card').count() == 6,
                'administrador continua com as abas de sempre e vê a equipe toda em #presencas')
        A.select_option('#pres-obra', 'o-ex-centro')
        confere(A.locator('.pres-obra').count() == 1 and A.locator(f'[data-pres-v="{VJ}"]').count() == 0, 'filtro por obra mostra só a obra escolhida')
        A.select_option('#pres-obra', '')
        A.fill('#pres-q', 'marcos'); time.sleep(0.4)
        confere(A.locator('.pres-card').count() == 1 and 'Marcos' in A.locator('.pres-card').inner_text(), 'busca pelo nome')
        A.fill('#pres-q', ''); time.sleep(0.3)

        print('7b. Link das presenças: a pessoa vê o próprio calendário sem entrar no app')
        A.goto(BASE + '/#cadastros'); A.click('button[data-act=cad-tab][data-k=pessoas]')
        A.click('button[data-act=editar-pessoa][data-id=p-ex-joao]'); A.wait_for_selector('#pe-link')
        A.click('#pe-link [data-act=pub-criar]')
        esperar(lambda: len(db().get('pessoas/p-ex-joao', {}).get('link', '')) == 24, 'código do link guardado na pessoa')
        tk = db()['pessoas/p-ex-joao']['link']
        esperar(lambda: ('publico/' + tk) in db(), 'documento do link criado na nuvem')
        pub = db()['publico/' + tk]
        confere(pub['nome'] == 'João Batista Ferreira' and 'R$' not in json.dumps(pub, ensure_ascii=False) and 'lanc' not in json.dumps(pub) and 'valorDiaria' not in json.dumps(pub),
                'documento do link tem nome e dias, sem valores nem lançamentos')
        url = A.locator('#pe-link .pe-url').inner_text()
        confere(url.endswith('#ver-joao-batista-ferreira-' + tk), 'link com o nome da pessoa: ' + url.split('#')[1][:40] + '…')
        A.keyboard.press('Escape')
        cp, P = nova_pagina(nav, 'link')
        P.goto(BASE + '/#ver-joao-batista-ferreira-' + tk)
        P.wait_for_selector('.pub-painel .pres-card', timeout=10000)
        alpha = '.pres-card:has-text("Residencial Alpha")'
        confere('João Batista Ferreira' in P.locator('h1').inner_text() and P.locator('.pres-card').count() == 2 and P.locator('form[data-form=entrar]').count() == 0,
                'sem login, o link mostra as presenças do João nas 2 obras')
        confere('v1' in cor(P, alpha, d1) and 'v05' in cor(P, alpha, dm) and 'v0' in cor(P, alpha, df), 'link com as mesmas cores')
        confere('R$' not in P.locator('.pub-painel').inner_text(), 'link sem valores em dinheiro')
        A.goto(BASE + '/#obra-o-ex-alpha'); A.wait_for_selector(f'[data-vcard="{VJ}"]')
        if A.locator(f'button.day[data-v="{VJ}"]').count() == 0: A.click(f'button[data-act=tog][data-v="{VJ}"][data-s=pres]')
        A.click(f'button.day[data-v="{VJ}"][data-d="2026-12-31"]')
        esperar(lambda: 'v1' in (cor(P, alpha, '2026-12-31') or ''), 'dia marcado pelo dono aparece sozinho no link', t=15)
        confere(not any(e['quem'] == '' for e in api('/api/teste/db')['log']), 'quem abre o link não grava nada')
        P.goto(BASE + '/'); P.wait_for_selector('.pub-painel .pres-card', timeout=10000)
        confere(True, 'o app lembra o link no aparelho de quem recebeu (ícone da tela inicial)')
        P.click('button[data-act=pub-sair]'); P.wait_for_selector('form[data-form=entrar]', timeout=10000)
        confere(True, '“Sou da equipe” volta para a tela de entrar')
        A.goto(BASE + '/#cadastros'); A.click('button[data-act=cad-tab][data-k=pessoas]')
        A.click('button[data-act=editar-pessoa][data-id=p-ex-joao]'); A.wait_for_selector('#pe-link [data-act=pub-desativar]')
        A.click('#pe-link [data-act=pub-desativar]'); A.click('.modal [data-ok]')
        esperar(lambda: ('publico/' + tk) not in db() and 'link' not in db()['pessoas/p-ex-joao'], 'link desativado: documento apagado da nuvem')
        A.keyboard.press('Escape')
        cq, Q = nova_pagina(nav, 'link-velho')
        Q.goto(BASE + '/#ver-joao-batista-ferreira-' + tk)
        Q.wait_for_selector('.pub-painel', timeout=10000)
        esperar(lambda: 'não está ativo' in Q.locator('.pub-painel').inner_text(), 'link desativado avisa que não está ativo')

        print('8. Pessoa não liberada fica aguardando e entra sozinha quando é liberada')
        cd, D = nova_pagina(nav, 'nova')
        criar_conta(D, 'Zé', 'ze@teste.com')
        D.wait_for_selector('button[data-act=copiar-email]', timeout=10000)
        confere('membros/ze@teste.com' not in db(), 'quem não é dono não consegue se liberar sozinho')
        A.click('.tabs [data-tab=config]'); A.wait_for_selector('form[data-form=membro]')
        A.fill('#eq-email', 'ze@teste.com'); A.select_option('#eq-papel', 'editor')
        A.click('form[data-form=membro] button[type=submit]')
        D.wait_for_selector('.grid-obras', timeout=10000)
        confere(True, 'Zé entrou sozinho depois de liberado')

        print('9. Administrador tira o acesso do editor')
        A.once('dialog', lambda d: d.dismiss())
        A.click('button[data-act=membro-remover][data-email="editor@teste.com"]')
        A.click('.modal [data-ok]')
        B.wait_for_selector('button[data-act=copiar-email]', timeout=10000)
        confere('membros/editor@teste.com' not in db(), 'acesso retirado no servidor')
        confere(True, 'editor caiu na tela de acesso pendente')

        print('10. Planilha CSV com a coluna “Lançado por”')
        A.click('.tabs [data-tab=extrato]')
        A.click('button[data-act=ext-tab][data-k=plan]')
        with A.expect_download() as dl:
            A.click('button[data-act=dl-csv][data-k=lancamentos]')
        txt = open(dl.value.path(), encoding='utf-8-sig').read()
        confere('Lançado por' in txt.splitlines()[0] and 'Maria' in txt, 'CSV tem “Lançado por” e o nome de quem lançou')
        esperar(lambda: A.locator('button[data-act=dl-xlsx]:not([disabled])').count() == 1, 'gerador de Excel carregou do arquivo local')
        with A.expect_download() as dl2:
            A.click('button[data-act=dl-xlsx]')
        confere(dl2.value.suggested_filename.endswith('.xlsx'), 'Excel baixado: ' + dl2.value.suggested_filename)

        print('11. Recibo')
        A.goto(BASE + '/#obra-o-ex-alpha'); A.wait_for_selector(f'[data-vcard="{VJ}"]')
        A.click(f'button[data-act=recibo][data-v="{VJ}"]')
        A.wait_for_selector('#rc-texto')
        confere('RECIBO DE PAGAMENTO' in A.input_value('#rc-texto'), 'recibo gerado')
        A.keyboard.press('Escape')

        print('12. Mesma conta no computador')
        ce, E = nova_pagina(nav, 'pc', 1280, 860)
        E.goto(BASE + '/'); E.wait_for_selector('form[data-form=entrar]')
        E.fill('#ac-email', 'dono@teste.com'); E.fill('#ac-senha', 'segredo1'); E.click('form[data-form=entrar] button[type=submit]')
        E.wait_for_selector('.grid-obras', timeout=10000)
        E.click('.tabs [data-tab=config]'); E.wait_for_selector('#equipe')
        confere(E.locator('.eq-list li').count() == 3, 'no computador, a Equipe lista dono, leitor e Zé')
        A.goto(BASE + '/#obra-o-ex-alpha'); A.wait_for_selector(f'[data-vcard="{VJ}"]')
        nav.close()
finally:
    srv.terminate()

print(f'\n{len(ok)} conferências ok')
erros = [e for e in erros if 'permission-denied' not in e or 'editor' not in e]
print('\n'.join(erros) if erros else 'sem erros no console')

"""Login: senha errada, esqueci a senha, conta nova, dados da empresa, sair e entrar de novo."""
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
PORTA=8768; BASE=f'http://127.0.0.1:{PORTA}'
srv=subir_servidor(PORTA)
def api(path, body=None):
    req=urllib.request.Request(BASE+path, data=json.dumps(body).encode() if body is not None else None, headers={'Content-Type':'application/json'})
    return json.loads(urllib.request.urlopen(req).read())
erros=[]
try:
  with sync_playwright() as p:
    nav=abrir_navegador(p)
    ctx=nav.new_context(viewport={'width':390,'height':844}, service_workers='block'); A=ctx.new_page()
    A.on('pageerror', lambda e: erros.append(str(e)))
    A.goto(BASE+'/'); A.wait_for_selector('form[data-form=entrar]')
    # senha errada / conta inexistente
    A.fill('#ac-email','dono@teste.com'); A.fill('#ac-senha','xxxxxx'); A.click('form[data-form=entrar] button[type=submit]')
    A.wait_for_function("document.querySelector('#ac-err').textContent.length>0"); print('login errado:', A.inner_text('#ac-err'))
    # esqueci a senha
    A.click('button[data-k=senha]'); A.wait_for_selector('form[data-form=senha]')
    print('e-mail preenchido de volta:', A.input_value('#ac-email'))
    A.click('form[data-form=senha] button[type=submit]'); A.wait_for_selector('form[data-form=entrar] .note')
    print('aviso:', A.inner_text('form[data-form=entrar] .note'))
    # criar conta: senhas diferentes
    A.click('button[data-k=criar]'); A.fill('#ac-nome','Igor'); A.fill('#ac-email','dono@teste.com'); A.fill('#ac-senha','segredo1'); A.fill('#ac-senha2','outra123')
    A.click('form[data-form=criar] button[type=submit]'); print('senhas diferentes:', A.inner_text('#ac-err'))
    A.fill('#ac-senha2','segredo1'); A.click('form[data-form=criar] button[type=submit]'); A.wait_for_selector('button[data-act=ja-confirmei]')
    A.click('button[data-act=ja-confirmei]'); time.sleep(0.6); print('sem confirmar:', A.inner_text('#toast'))
    api('/api/teste/verificar',{'email':'dono@teste.com'}); A.click('button[data-act=ja-confirmei]'); A.wait_for_selector('.welcome')
    # empresa: digitar e salvar
    A.click('.tabs [data-tab=config]'); A.fill('#emp-cfg-nome','Herbas Construções'); A.click('form[data-form=empresa] button[type=submit]')
    t0=time.time()
    while time.time()-t0<5 and api('/api/teste/db')['db'].get('config/empresa',{}).get('empresa')!='Herbas Construções': time.sleep(0.2)
    print('empresa no servidor:', api('/api/teste/db')['db'].get('config/empresa',{}).get('empresa'))
    # sair
    A.click('#view button[data-act=sair]')
    A.wait_for_selector('form[data-form=entrar]', timeout=15000); print('saiu: recarregou na tela de entrar')
    # entrar de novo
    A.fill('#ac-email','dono@teste.com'); A.fill('#ac-senha','segredo1'); A.click('form[data-form=entrar] button[type=submit]')
    try:
        A.wait_for_selector('.welcome', timeout=10000)
    except Exception:
        print('TELA:', A.inner_text('#view')[:300].replace('\n', ' | '), '| URL:', A.url, '| status:', A.inner_text('#st-txt'))
        raise
    print('entrou de novo na tela inicial; status:', A.inner_text('#st-txt'))
    nav.close()
finally:
  srv.terminate()
print('erros:', erros or 'nenhum')

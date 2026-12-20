"""Confere o Firebase de verdade (app/vendor/firebase.js) sem precisar de projeto:
(a) com o firebase-config.js de exemplo, aparece "Falta configurar o Firebase";
(b) com uma configuração inventada, o SDK inicia e mostra a tela de entrar;
(c) o service worker guarda o app e ele reabre sem internet.
Obs.: se app/firebase-config.js já tiver a configuração real, o item (a) mostra a tela de entrar."""
import os, sys, shutil, subprocess, tempfile, time
from playwright.sync_api import sync_playwright
AQUI = os.path.dirname(os.path.abspath(__file__))
APP = os.path.abspath(os.path.join(AQUI, '..', 'app'))
CHROME = os.environ.get('CHROME_PATH') or None
COPIA = os.path.join(tempfile.mkdtemp(), 'app')
shutil.copytree(APP, COPIA)
with open(os.path.join(COPIA, 'firebase-config.js'), 'w', encoding='utf-8') as f:
    f.write('const firebaseConfig = { apiKey: "AIzaSyD-teste-teste-teste-teste-teste12", authDomain: "herbas-teste.firebaseapp.com", projectId: "herbas-teste", storageBucket: "herbas-teste.firebasestorage.app", messagingSenderId: "123456789012", appId: "1:123456789012:web:abcdef0123456789" };\n')
s1 = subprocess.Popen([sys.executable, '-m', 'http.server', '8781', '--bind', '127.0.0.1', '-d', APP], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
s2 = subprocess.Popen([sys.executable, '-m', 'http.server', '8782', '--bind', '127.0.0.1', '-d', COPIA], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
time.sleep(1.0)
logs = []
try:
    with sync_playwright() as p:
        nav = p.chromium.launch(executable_path=CHROME, args=['--no-sandbox'])
        # (a) arquivo de configuração ainda com os campos de exemplo
        ctx = nav.new_context(viewport={'width': 390, 'height': 844})
        pg = ctx.new_page(); pg.on('pageerror', lambda e: logs.append(f'a [pageerror] {e}'))
        pg.goto('http://localhost:8781/'); pg.wait_for_selector('.acesso-card h2', timeout=8000)
        print('a) tela:', pg.inner_text('.acesso-card h2'))
        ctx.close()
        # (b) Firebase de verdade com uma configuração inventada: tem que abrir a tela de entrar sem erros
        ctx = nav.new_context(viewport={'width': 390, 'height': 844})
        pg = ctx.new_page()
        pg.on('pageerror', lambda e: logs.append(f'b [pageerror] {e}'))
        pg.on('console', lambda m: logs.append(f'b [{m.type}] {m.text[:200]}') if m.type in ('error',) else None)
        pg.goto('http://localhost:8782/'); pg.wait_for_selector('form[data-form=entrar]', timeout=15000)
        print('b) tela de entrar com o SDK real: ok; status =', pg.inner_text('#st-txt'))
        pg.fill('#ac-email', 'alguem@teste.com'); pg.fill('#ac-senha', 'segredo1')
        pg.click('form[data-form=entrar] button[type=submit]')
        pg.wait_for_function("document.querySelector('#ac-err') && document.querySelector('#ac-err').textContent.length > 0", timeout=30000)
        print('b) mensagem ao entrar (projeto inventado):', pg.inner_text('#ac-err'))
        # (c) service worker: depois de instalado, abre sem internet
        sw = pg.evaluate("navigator.serviceWorker.ready.then(r => !!r.active).catch(e => String(e))")
        print('c) service worker ativo:', sw)
        time.sleep(1.5)
        n = pg.evaluate("caches.keys().then(ks => Promise.all(ks.map(k => caches.open(k).then(c => c.keys().then(r => k + ':' + r.length)))))")
        print('c) cache:', n)
        ctx.set_offline(True)
        pg.reload(); pg.wait_for_selector('form[data-form=entrar]', timeout=15000)
        print('c) recarregou sem internet: ok; aviso de fontes:', pg.evaluate("document.fonts.check('600 16px \"Space Grotesk\"')"))
        # manifesto
        man = pg.evaluate("fetch('manifest.webmanifest').then(r => r.json()).then(j => j.name + ' / ' + j.display + ' / ' + j.icons.length + ' ícones')")
        print('c) manifesto (offline, do cache):', man)
        nav.close()
finally:
    s1.terminate(); s2.terminate()
print('\n'.join(logs) or 'sem erros de página')

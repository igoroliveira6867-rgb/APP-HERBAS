#!/usr/bin/env python3
"""Servidor de teste: serve o app (pasta app/) e simula o Firebase (login + banco com as MESMAS
regras de firebase/firestore.rules — se mudar uma, mude a outra).
Uso: python servidor.py [pasta-do-app] [porta] [email-dono]
Ex.: python tests/servidor.py app 8765 dono@teste.com  → abra http://127.0.0.1:8765"""
import json, os, sys, threading, time, copy, mimetypes
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

AQUI = os.path.dirname(os.path.abspath(__file__))
BUILD = os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else os.path.join(AQUI, '..', 'app')
PORTA = int(sys.argv[2]) if len(sys.argv) > 2 else 8765
DONO = (sys.argv[3] if len(sys.argv) > 3 else 'dono@teste.com').lower()

LOCK = threading.Lock()
USERS = {}      # email -> {uid, email, senha, nome, verificado}
DB = {}         # 'col/id' -> dict
VERSAO = [0]
LOG = []        # gravações aceitas, para o teste conferir
EMAILS = []     # e-mails "enviados"

def agora_ms(): return int(time.time() * 1000)

# ---------------- regras (espelho de regras-firestore.txt) ----------------
def logado(u): return bool(u and u.get('email') and u.get('verificado'))
def membro(u): return logado(u) and ('membros/' + u['email']) in DB
def papel(u): return DB.get('membros/' + u['email'], {}).get('papel')
def dono(u): return logado(u) and u['email'] == DONO
def admin(u): return dono(u) or (membro(u) and papel(u) == 'admin')
def editor(u): return admin(u) or (membro(u) and papel(u) == 'editor')
def leitor(u): return admin(u) or membro(u)

def pode_ler(u, path):
    col, did = path.split('/', 1)
    if col == 'membros': return logado(u) and (did == u['email'] or leitor(u))
    if col == 'publico': return True   # link das presenças: lê sem login (o real só deixa ler pelo código)
    return leitor(u)

def pode_gravar(u, w, antes, depois):
    col, did = w['path'].split('/', 1)
    if col == 'membros':
        if w['op'] == 'delete' or antes is None: return admin(u)
        if admin(u): return True
        if logado(u) and did == u['email']:
            mudou = {k for k in set(antes) | set(depois or {}) if antes.get(k) != (depois or {}).get(k)}
            return mudou <= {'nome', 'ultimoAcesso'}
        return False
    if col in ('config', 'obras', 'pessoas', 'vinculos'): return editor(u)
    if col == 'publico': return editor(u) and (w['op'] == 'delete' or len(did) >= 20)
    return False

# ---------------- aplicar gravações ----------------
def aplicar_valor(v):
    if isinstance(v, dict):
        if v.get('__op') == 'ts': return {'__ts': agora_ms()}
        return {k: aplicar_valor(x) for k, x in v.items() if not (isinstance(x, dict) and x.get('__op') == 'delete')}
    if isinstance(v, list): return [aplicar_valor(x) for x in v]
    return v

def aplicar(w, antes):
    if w['op'] == 'delete': return None
    if w['op'] == 'set':
        base = copy.deepcopy(antes) if (antes and w.get('merge')) else {}
        for k, v in aplicar_valor(w['data']).items(): base[k] = v
        return base
    # update
    if antes is None: raise KeyError('not-found')
    d = copy.deepcopy(antes)
    for segs, v in w['fields']:
        alvo = d
        for s in segs[:-1]:
            if not isinstance(alvo.get(s), dict): alvo[s] = {}
            alvo = alvo[s]
        if isinstance(v, dict) and v.get('__op') == 'delete': alvo.pop(segs[-1], None)
        else: alvo[segs[-1]] = aplicar_valor(v)
    return d

def commit(u, writes):
    with LOCK:
        novos = {}
        for w in writes:
            p = w['path']
            antes = novos[p] if p in novos else DB.get(p)
            try: depois = aplicar(w, antes)
            except KeyError: return {'ok': False, 'code': 'not-found'}
            if not pode_gravar(u, w, antes, depois): return {'ok': False, 'code': 'permission-denied'}
            novos[p] = depois
        for p, d in novos.items():
            if d is None: DB.pop(p, None)
            else: DB[p] = d
        VERSAO[0] += 1
        LOG.append({'quem': u.get('email'), 'writes': writes, 'v': VERSAO[0]})
        return {'ok': True, 'v': VERSAO[0]}

def estado(u):
    with LOCK:
        docs = {p: d for p, d in DB.items() if pode_ler(u, p)}
        negadas = [c for c in ('config', 'obras', 'pessoas', 'vinculos', 'membros') if not leitor(u)]
        return {'v': VERSAO[0], 'docs': docs, 'negadas': negadas}

class H(BaseHTTPRequestHandler):
    def log_message(self, *a): pass
    def handle(self):
        try: super().handle()
        except (BrokenPipeError, ConnectionResetError): pass  # a página recarregou no meio da resposta
    def _json(self, obj, code=200):
        b = json.dumps(obj).encode()
        self.send_response(code); self.send_header('Content-Type', 'application/json'); self.send_header('Content-Length', str(len(b))); self.send_header('Cache-Control', 'no-store'); self.end_headers(); self.wfile.write(b)
    def _corpo(self):
        n = int(self.headers.get('Content-Length') or 0)
        return json.loads(self.rfile.read(n) or b'{}')
    def _user(self, q):
        e = (q.get('email') or '').lower()
        u = USERS.get(e)
        return {'email': e, 'verificado': bool(u and u['verificado'])} if u else None
    def do_GET(self):
        url = urlparse(self.path); q = {k: v[0] for k, v in parse_qs(url.query).items()}
        if url.path == '/api/db/estado': return self._json(estado(self._user(q)))
        if url.path == '/api/db/doc':
            u = self._user(q); p = q['path']
            if not pode_ler(u, p): return self._json({'ok': False, 'code': 'permission-denied'})
            with LOCK: return self._json({'ok': True, 'data': DB.get(p)})
        if url.path == '/api/auth/user':
            u = USERS.get(q.get('email', '').lower())
            return self._json({'ok': bool(u), 'user': {k: v for k, v in (u or {}).items() if k != 'senha'}})
        if url.path == '/api/teste/db':
            with LOCK: return self._json({'db': DB, 'log': LOG, 'emails': EMAILS, 'users': list(USERS)})
        # arquivos do app; o Firebase de verdade e a configuração são trocados pelos de teste
        rel = url.path.lstrip('/') or 'index.html'
        if rel.endswith('/'): rel += 'index.html'
        if rel == 'vendor/firebase.js': arq = os.path.join(AQUI, 'mock-fb.js')
        elif rel == 'firebase-config.js': arq = os.path.join(AQUI, 'config-teste.js')
        else: arq = os.path.join(BUILD, rel)
        if not os.path.isfile(arq): self.send_response(404); self.end_headers(); return
        b = open(arq, 'rb').read()
        tipo = mimetypes.guess_type(arq)[0] or 'application/octet-stream'
        if arq.endswith('.webmanifest'): tipo = 'application/manifest+json'
        if arq.endswith('.js'): tipo = 'text/javascript; charset=utf-8'
        self.send_response(200); self.send_header('Content-Type', tipo); self.send_header('Content-Length', str(len(b))); self.send_header('Cache-Control', 'no-cache'); self.end_headers(); self.wfile.write(b)
    def do_POST(self):
        url = urlparse(self.path); c = self._corpo()
        if url.path == '/api/auth/signup':
            e = c['email'].lower()
            with LOCK:
                if e in USERS: return self._json({'ok': False, 'code': 'auth/email-already-in-use'})
                if len(c['senha']) < 6: return self._json({'ok': False, 'code': 'auth/weak-password'})
                USERS[e] = {'uid': 'u' + str(len(USERS) + 1), 'email': e, 'senha': c['senha'], 'nome': '', 'verificado': False}
                return self._json({'ok': True, 'user': {k: v for k, v in USERS[e].items() if k != 'senha'}})
        if url.path == '/api/auth/login':
            u = USERS.get(c['email'].lower())
            if not u or u['senha'] != c['senha']: return self._json({'ok': False, 'code': 'auth/invalid-credential'})
            return self._json({'ok': True, 'user': {k: v for k, v in u.items() if k != 'senha'}})
        if url.path == '/api/auth/profile':
            with LOCK: USERS[c['email'].lower()]['nome'] = c['nome']
            return self._json({'ok': True})
        if url.path == '/api/auth/enviar':
            EMAILS.append(c); return self._json({'ok': True})
        if url.path == '/api/teste/verificar':
            with LOCK: USERS[c['email'].lower()]['verificado'] = True
            return self._json({'ok': True})
        if url.path == '/api/db/commit':
            return self._json(commit(self._user(c), c['writes']))
        self.send_response(404); self.end_headers()

ThreadingHTTPServer(('127.0.0.1', PORTA), H).serve_forever()

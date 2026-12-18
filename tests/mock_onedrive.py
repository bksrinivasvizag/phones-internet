"""Pretend Microsoft sign-in + OneDrive (Graph) for testing the app on this computer.

    python tests/mock_onedrive.py APP_DIR DRIVE_DIR

Serves the app from APP_DIR on two ports (two addresses = two separate "devices") that
share one pretend OneDrive folder, DRIVE_DIR. DRIVE_DIR stands for the OneDrive folder
"Phone and Internet Bills": the workbook and the Backups folder live there.
Use a test folder, never the real OneDrive folder: the server writes to it.

Controls (open in a browser or with curl):
  /mock/offline?on=1|0   every request fails, as if there were no internet
  /mock/lock?on=1|0      saving the workbook answers "locked" (open in Excel)
  /mock/touch            another device saved (the workbook's version changes)
  /mock/state            what has happened so far
"""
import base64, hashlib, json, os, sys, threading, urllib.parse
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler

APP_DIR = sys.argv[1]
DRIVE = sys.argv[2]
PORTS = [int(p) for p in (sys.argv[3] if len(sys.argv) > 3 else '8795,8796').split(',')]
FOLDER_NAME = 'Phone and Internet Bills'
BOOK = 'Phones and Internet.xlsx'
FILE_PATH = FOLDER_NAME + '/' + BOOK
os.makedirs(DRIVE, exist_ok=True)

lock = threading.Lock()
state = {'offline': False, 'locked': False, 'versions': {}, 'codes': {}, 'tokens': 0, 'log': [], 'uploads': 0, 'saves': 0}

def fid(name): return 'F' + hashlib.md5(name.lower().encode()).hexdigest()[:12]
def path_of(name): return os.path.join(DRIVE, name)
def files():
    return sorted(n for n in os.listdir(DRIVE) if os.path.isfile(path_of(n)))
def name_of(item_id):
    for n in files():
        if fid(n) == item_id: return n
    return None
def version(name): return state['versions'].get(name.lower(), 1)
def item(host, name):
    v = version(name)
    return {'id': fid(name), 'name': name, 'size': os.path.getsize(path_of(name)),
            'eTag': '"{%s},%d"' % (fid(name), v), 'cTag': '"c:{%s},%d"' % (fid(name), v),
            'lastModifiedDateTime': '2026-12-%02dT10:00:00Z' % min(28, 1 + int(os.path.getmtime(path_of(name))) % 28),
            'file': {'mimeType': 'application/octet-stream'},
            'webUrl': 'http://%s/view/%s' % (host, urllib.parse.quote(name)),
            'parentReference': {'id': 'FOLDER', 'driveId': 'D1', 'path': '/drive/root:/' + FOLDER_NAME},
            '@microsoft.graph.downloadUrl': 'http://%s/download/%s?v=%d' % (host, fid(name), v)}

MOCK_CONFIG = ("""window.CONFIG = {
  CLIENT_ID: 'test-client',
  FILE_PATH: '%s',
  BACKUP_FOLDER: 'Backups',
  AUTHORITY: location.origin + '/oauth',
  GRAPH: location.origin + '/graph',
};""" % FILE_PATH).encode()

class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a): pass

    def send(self, code, body=b'', ctype='application/json', headers=None):
        if isinstance(body, (dict, list)): body = json.dumps(body).encode()
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        for k, v in (headers or {}).items(): self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def drop(self): self.close_connection = True  # no answer: the browser sees a network error

    def body(self):
        n = int(self.headers.get('Content-Length') or 0)
        return self.rfile.read(n) if n else b''

    def authed(self):
        if not (self.headers.get('Authorization') or '').startswith('Bearer AT-'):
            self.send(401, {'error': {'code': 'InvalidAuthenticationToken', 'message': 'Access token missing.'}})
            return False
        return True

    def not_found(self): self.send(404, {'error': {'code': 'itemNotFound', 'message': 'Item not found'}})

    def route(self, method):
        url = urllib.parse.urlsplit(self.path)
        path = urllib.parse.unquote(url.path)
        query = urllib.parse.parse_qs(url.query)
        host = self.headers.get('Host')
        if path.startswith('/mock/'): return self.mock(path, query)
        with lock:
            state['log'].append('%s %s' % (method, path))
            if state['offline']: return self.drop()
        if path == '/config.js': return self.send(200, MOCK_CONFIG, 'text/javascript')
        if path == '/oauth/authorize':
            if 'redirect_uri' not in query: return self.send(400, b'missing parameters', 'text/plain')
            code = 'CODE-' + os.urandom(6).hex()
            state['codes'][code] = query['code_challenge'][0]
            target = query['redirect_uri'][0] + '?' + urllib.parse.urlencode({'code': code, 'state': query['state'][0]})
            return self.send(302, b'', 'text/plain', {'Location': target})
        if path == '/oauth/token' and method == 'POST':
            form = urllib.parse.parse_qs(self.body().decode())
            if form.get('grant_type') == ['authorization_code']:
                challenge = state['codes'].pop(form['code'][0], None)
                digest = base64.urlsafe_b64encode(hashlib.sha256(form['code_verifier'][0].encode()).digest()).rstrip(b'=').decode()
                if challenge != digest: return self.send(400, {'error': 'invalid_grant', 'error_description': 'PKCE check failed.'})
            state['tokens'] += 1
            return self.send(200, {'access_token': 'AT-%d' % state['tokens'], 'expires_in': 3600,
                                   'refresh_token': 'RT-%d' % state['tokens'], 'token_type': 'Bearer'})
        if path.startswith('/download/'):
            name = name_of(path[len('/download/'):])
            return self.send(200, open(path_of(name), 'rb').read(), 'application/octet-stream') if name else self.not_found()
        if path.startswith('/view/'):
            name = path[len('/view/'):]
            if not os.path.isfile(path_of(name)): return self.send(404, b'not found', 'text/plain')
            kind = 'application/pdf' if name.lower().endswith('.pdf') else 'image/jpeg' if name.lower().endswith(('.jpg', '.jpeg')) else 'application/octet-stream'
            return self.send(200, open(path_of(name), 'rb').read(), kind)
        if path.startswith('/graph/'):
            if not self.authed(): return
            return self.graph(method, path[len('/graph'):], query, host)
        rel = path.lstrip('/') or 'index.html'
        full = os.path.normpath(os.path.join(APP_DIR, rel))
        if not full.startswith(os.path.normpath(APP_DIR)) or not os.path.isfile(full):
            return self.send(404, b'not found', 'text/plain')
        types = {'.html': 'text/html', '.js': 'text/javascript', '.png': 'image/png', '.webmanifest': 'application/manifest+json'}
        return self.send(200, open(full, 'rb').read(), types.get(os.path.splitext(full)[1], 'application/octet-stream'))

    def graph(self, method, g, query, host):
        root = '/me/drive/root:/' + FILE_PATH
        if method == 'GET' and g == root:
            return self.send(200, item(host, BOOK)) if os.path.isfile(path_of(BOOK)) else self.not_found()
        if method == 'PUT' and g == root + ':/content':
            data = self.body()
            if os.path.isfile(path_of(BOOK)): return self.send(409, {'error': {'code': 'nameAlreadyExists', 'message': 'exists'}})
            open(path_of(BOOK), 'wb').write(data)
            return self.send(201, item(host, BOOK))
        if method == 'GET' and g.startswith('/me/drive/items/') and g.count('/') == 4 and ':' not in g:
            name = name_of(g.split('/')[4])
            return self.send(200, item(host, name)) if name else self.not_found()
        if method == 'GET' and g == '/me/drive/items/FOLDER/children':
            listing = [item(host, n) for n in files()]
            if os.path.isdir(path_of('Backups')): listing.append({'id': 'BACKUPS', 'name': 'Backups', 'folder': {'childCount': 1}})
            return self.send(200, {'value': listing})
        if method == 'PUT' and g.startswith('/me/drive/items/') and g.endswith('/content') and ':' not in g:
            name = name_of(g.split('/')[4])
            if not name: return self.not_found()
            data = self.body()
            with lock:
                if state['locked']: return self.send(423, {'error': {'code': 'resourceLocked', 'message': 'The resource is locked.'}})
                if self.headers.get('If-Match') != item(host, name)['eTag']:
                    return self.send(412, {'error': {'code': 'preconditionFailed', 'message': 'ETag does not match.'}})
                open(path_of(name), 'wb').write(data)
                state['versions'][name.lower()] = version(name) + 1
                state['saves'] += 1
                return self.send(200, item(host, name))
        prefix = '/me/drive/items/FOLDER:/'
        if method == 'PUT' and g.startswith(prefix) and g.endswith(':/content'):
            rel = g[len(prefix):-len(':/content')]
            data = self.body()
            if rel.startswith('Backups/'):
                if not os.path.isdir(path_of('Backups')): return self.not_found()
                target = os.path.join(path_of('Backups'), rel[len('Backups/'):])
                if os.path.exists(target): return self.send(409, {'error': {'code': 'nameAlreadyExists', 'message': 'exists'}})
                open(target, 'wb').write(data)
                return self.send(201, {'id': 'B1', 'name': os.path.basename(target)})
            name = rel
            if '/' in name or '\\' in name: return self.send(400, {'error': {'code': 'invalidRequest', 'message': 'bad name'}})
            stem, ext = os.path.splitext(name)
            n = 1
            while os.path.exists(path_of(name)):
                name = '%s %d%s' % (stem, n, ext); n += 1
            open(path_of(name), 'wb').write(data)
            state['uploads'] += 1
            return self.send(201, item(host, name))
        if method == 'POST' and g == '/me/drive/items/FOLDER/children':
            if os.path.isdir(path_of('Backups')): return self.send(409, {'error': {'code': 'nameAlreadyExists', 'message': 'exists'}})
            os.makedirs(path_of('Backups'))
            return self.send(201, {'id': 'BACKUPS', 'name': 'Backups', 'folder': {}})
        return self.send(400, {'error': {'code': 'invalidRequest', 'message': 'Mock does not support ' + method + ' ' + g}})

    def mock(self, path, query):
        on = query.get('on', ['1'])[0] == '1'
        if path == '/mock/offline': state['offline'] = on
        elif path == '/mock/lock': state['locked'] = on
        elif path == '/mock/touch': state['versions'][BOOK.lower()] = version(BOOK) + 1
        with lock:
            info = {k: state[k] for k in ('offline', 'locked', 'uploads', 'saves', 'versions')}
            info['files'] = files()
            info['log'] = state['log'][-25:]
        return self.send(200, info)

    def do_GET(self): self.route('GET')
    def do_POST(self): self.route('POST')
    def do_PUT(self): self.route('PUT')

servers = [ThreadingHTTPServer(('127.0.0.1', p), Handler) for p in PORTS]
for s in servers[1:]: threading.Thread(target=s.serve_forever, daemon=True).start()
print('Pretend OneDrive on ports', PORTS, 'folder', DRIVE, flush=True)
servers[0].serve_forever()

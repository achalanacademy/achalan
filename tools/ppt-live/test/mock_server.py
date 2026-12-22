"""Stands in for the quiz Apps Script: POST answers with a 302 to a GET, like script.google.com does."""
import json, time, sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
S = dict(sid='1', n=0, status='idle', q='', qid='', until=0)
OUT = {}
LOG = open(sys.argv[1], 'a', encoding='utf-8')
drop = {'ask': 1}  # lose the reply to the first ask, after acting on it

def act(b):
    if b.get('pin') != '1234': return {'error': 'pin'}
    a = b['a']
    if a == 'new': S.update(sid=str(int(S['sid']) + 1), n=0, status='idle', q='', qid='')
    if a == 'ask':
        assert len(b['o']) == 4 and all(b['o']) and b['ans'] in (1, 2, 3, 4)
        S.update(n=S['n'] + 1, status='open', q=b['q'], qid='x%d' % (S['n'] + 1), until=int((time.time() + b['secs']) * 1000))
    if a == 'end': S.update(status='closed', ended=True)
    if a == 'close': S['status'] = 'closed'
    return {'ok': 1, 'full': dict(S), 'count': 3, 'questions': [], 'board': None}

class H(BaseHTTPRequestHandler):
    def log_message(self, *a): pass
    def do_POST(self):
        b = json.loads(self.rfile.read(int(self.headers['Content-Length'])).decode('utf-8'))
        r = act(b); b.pop('pin', None)
        if b['a'] != 'host': LOG.write(json.dumps(dict(b, t=round(time.time(), 1)), ensure_ascii=False) + '\n'); LOG.flush()
        code = 302
        if drop.get(b['a']): drop[b['a']] -= 1; code = 500
        k = str(len(OUT)); OUT[k] = r
        self.send_response(code)
        if code == 302: self.send_header('Location', '/r?' + k)
        self.send_header('Content-Length', '0'); self.end_headers()
    def do_GET(self):
        d = json.dumps(OUT[self.path.split('?')[1]]).encode()
        self.send_response(200); self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(d))); self.end_headers(); self.wfile.write(d)
ThreadingHTTPServer(('127.0.0.1', 8765), H).serve_forever()

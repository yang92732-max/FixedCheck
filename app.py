"""Local entry point and WSGI gateway. No shared user workbooks."""
import os
import subprocess
import sys
import tempfile
import threading
from pathlib import Path
from urllib.parse import urlsplit

ROOT = Path(__file__).resolve().parent
PORT = int(os.environ.get('PORT', '8521'))
ORIGIN = os.environ.get('PUBLIC_ORIGIN', f'http://127.0.0.1:{PORT}')
PUBLIC = 'PUBLIC_ORIGIN' in os.environ or os.getenv('PREVIEW_PUBLIC') == '1'
url = urlsplit(ORIGIN)
if 'PUBLIC_ORIGIN' in os.environ and (
        url.scheme != 'https' or not url.hostname or url.username is not None
        or ORIGIN != 'https://' + url.netloc):
    raise ValueError('PUBLIC_ORIGIN must be an exact HTTPS origin, without trailing slash')
LIMIT = 32_000_000
slots = threading.BoundedSemaphore(2)
STATIC = {'/': ('index.html','text/html'), '/static/style.css': ('static/style.css','text/css'),
          '/static/app.js': ('static/app.js','text/javascript')}
API = {'/inspect','/profile','/compare','/export'}


def process(path, raw):
    # Parent owns the directory even when the worker exits abnormally.
    with tempfile.TemporaryDirectory(prefix='fixedcheck-') as tmp:
        env = dict(os.environ, TMPDIR=tmp, TEMP=tmp, TMP=tmp,
                   OPENPYXL_LXML='False', OPENPYXL_DEFUSEDXML='True')
        return subprocess.run([sys.executable, '-B', str(ROOT/'worker.py'), path],
                              input=raw, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                              cwd=tmp, env=env, timeout=40, check=True).stdout


def application(env, start_response):
    def send(code, data, mime='text/plain;charset=utf-8'):
        if isinstance(data,str):
            data = data.encode()
        start_response(code, [('Content-Type',mime),('Content-Length',str(len(data))),
            ('Cache-Control','no-store'),('X-Content-Type-Options','nosniff'),
            ('Referrer-Policy','no-referrer'),('X-Frame-Options','DENY'),
            ('Content-Security-Policy',"default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; object-src 'none'; base-uri 'none'; frame-ancestors 'none'")])
        return [data]

    path = env['PATH_INFO']
    method = env['REQUEST_METHOD']
    if env.get('HTTP_HOST') != url.netloc:
        return send('403 Forbidden','Invalid host')
    if method in ('GET','HEAD') and path in STATIC:
        name,mime = STATIC[path]
        data = (ROOT/name).read_bytes()
        if path=='/' and PUBLIC:
            data = data.replace(b'<html ',b'<html data-mode="public" ',1)
        return send('200 OK',data,mime+';charset=utf-8')
    if method!='POST' or path not in API:
        return send('404 Not Found','Not found')
    if env.get('HTTP_ORIGIN')!=ORIGIN or env.get('CONTENT_TYPE')!='application/json':
        return send('403 Forbidden','Invalid origin or content type')
    length = env.get('CONTENT_LENGTH','')
    if not length or len(length)>8 or not length.isascii() or not length.isdigit() or not 0<int(length)<=LIMIT:
        return send('413 Payload Too Large','请求长度无效或超过 32 MB / Invalid length or request over 32 MB')
    if not slots.acquire(blocking=False):
        return send('503 Service Unavailable','请稍后重试 / Please retry shortly')
    try:
        data=env['wsgi.input'].read(int(length))
        if len(data)!=int(length):
            return send('400 Bad Request','Incomplete request')
        output=process(path,data)
        if output.startswith(b'!'):
            return send('400 Bad Request',output[1:])
        return send('200 OK',output,'application/octet-stream' if path=='/export' else 'application/json')
    except subprocess.TimeoutExpired:
        return send('504 Gateway Timeout','处理超时 / Processing timed out')
    except (OSError,subprocess.CalledProcessError):
        return send('503 Service Unavailable','处理失败，请缩小范围 / Processing failed. Try a smaller range.')
    finally:
        slots.release()


if __name__=='__main__':
    from wsgiref.simple_server import make_server, WSGIServer
    from socketserver import ThreadingMixIn

    class LocalServer(ThreadingMixIn, WSGIServer):
        daemon_threads=False

    with make_server('127.0.0.1',PORT,application,server_class=LocalServer) as server:
        server.serve_forever()

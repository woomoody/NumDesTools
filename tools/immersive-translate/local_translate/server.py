"""Loopback-only HTTP companion; browser pages never receive OAuth tokens."""

import argparse
import base64
import binascii
import json
import os
import sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

from .auth import DpapiStore
from .provider import ChatGptProvider, SignInRequired
from .image_translate import MAX_IMAGE_BYTES, ocr_image, translate_image
from .windows_ocr import OcrUnavailable

EXTENSION_ID = 'bbnoeledoadnbnlcofdpejngildpmang'
EXTENSION_ORIGIN = 'chrome-extension://' + EXTENSION_ID
DEFAULT_PORT = 8765


class CompanionServer(ThreadingHTTPServer):
    daemon_threads = True


def make_server(provider, port=DEFAULT_PORT):
    class Handler(BaseHTTPRequestHandler):
        server_version = 'ImmersiveTranslateLocal/0.1'

        def log_message(self, *_args):
            pass  # The callback URL contains a one-time OAuth code. Never log it.

        def _host_ok(self):
            return self.headers.get('Host') == f'127.0.0.1:{self.server.server_port}'

        def _origin_ok(self):
            return self.headers.get('Origin') == EXTENSION_ORIGIN

        def _headers(self, status, content_type, length, *, cors=False):
            self.send_response(status)
            self.send_header('Content-Type', content_type)
            self.send_header('Content-Length', str(length))
            self.send_header('Cache-Control', 'no-store')
            self.send_header('X-Content-Type-Options', 'nosniff')
            if cors:
                self.send_header('Access-Control-Allow-Origin', EXTENSION_ORIGIN)
                self.send_header('Vary', 'Origin')
            self.end_headers()

        def _json(self, status, value):
            body = json.dumps(value, ensure_ascii=False).encode('utf-8')
            self._headers(status, 'application/json; charset=utf-8', len(body), cors=self._origin_ok())
            self.wfile.write(body)

        def _html(self, status, title):
            text = ('<!doctype html><meta charset="utf-8"><title>双语翻译</title>'
                    '<body style="font:18px system-ui;margin:64px">'
                    f'<h1>{title}</h1><p>可以关闭此页，回到网页点击插件翻译。</p></body>')
            body = text.encode('utf-8')
            self.send_response(status)
            self.send_header('Content-Type', 'text/html; charset=utf-8')
            self.send_header('Content-Security-Policy', "default-src 'none'; style-src 'unsafe-inline'")
            self.send_header('Content-Length', str(len(body)))
            self.send_header('Cache-Control', 'no-store')
            self.end_headers()
            self.wfile.write(body)

        def _guard(self):
            if not self._host_ok() or not self._origin_ok():
                self._json(403, {'error': 'forbidden_origin'})
                return False
            return True

        def _data(self):
            if self.headers.get('Content-Type', '').split(';')[0] != 'application/json':
                raise ValueError('Expected JSON')
            length = int(self.headers.get('Content-Length', '-1'))
            limit = (MAX_IMAGE_BYTES * 4 // 3 + 65536) if self.path == '/translate-image' else 32768
            if not 0 <= length <= limit:
                raise ValueError('Request too large')
            value = json.loads(self.rfile.read(length))
            if not isinstance(value, dict):
                raise ValueError('Expected object')
            return value

        def do_OPTIONS(self):
            if not self._host_ok() or not self._origin_ok():
                self._json(403, {'error': 'forbidden_origin'})
                return
            self.send_response(204)
            self.send_header('Access-Control-Allow-Origin', EXTENSION_ORIGIN)
            self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
            self.send_header('Access-Control-Allow-Headers', 'Content-Type')
            self.send_header('Access-Control-Max-Age', '600')
            self.send_header('Content-Length', '0')
            self.end_headers()

        def do_GET(self):
            if not self._host_ok():
                self._json(403, {'error': 'invalid_host'})
                return
            path = urlsplit(self.path)
            if path.path == '/health':
                self._json(200, {'ready': True})
                return
            if path.path == '/auth/callback':
                try:
                    provider.complete(parse_qs(path.query))
                except ValueError:
                    self._html(400, '授权失败，请在插件里重新登录')
                except Exception:
                    self._html(502, '授权未完成，请在插件里重试')
                else:
                    self._html(200, '授权完成')
                return
            if not self._guard():
                return
            if path.path == '/status':
                self._json(200, provider.status())
            elif path.path == '/models':
                try:
                    self._json(200, {'models': provider.models()})
                except SignInRequired:
                    self._json(401, {'error': 'sign_in_required'})
                except Exception:
                    self._json(502, {'error': 'provider_unavailable'})
            else:
                self._json(404, {'error': 'not_found'})

        def do_POST(self):
            if not self._guard():
                return
            try:
                data = self._data()
                if self.path == '/status':
                    result = provider.status()
                elif self.path == '/models':
                    result = {'models': provider.models()}
                elif self.path == '/auth/start':
                    callback = f'http://127.0.0.1:{self.server.server_port}/auth/callback'
                    result = {'url': provider.begin(callback)}
                elif self.path == '/translate':
                    result = {'translations': provider.translate(data.get('texts'), data.get('model'))}
                elif self.path == '/understand':
                    result = provider.understand(data.get('page'), data.get('model'))
                elif self.path == '/answer':
                    result = provider.answer(
                        data.get('page'), data.get('question'), data.get('selection', ''),
                        data.get('history', []), data.get('model'), data.get('mode', 'answer'),
                    )
                elif self.path == '/research-plan':
                    result = provider.research_plan(data.get('page'), data.get('model'))
                elif self.path == '/review-sources':
                    result = provider.review_sources(data.get('page'), data.get('model'))
                elif self.path == '/compare-sources':
                    result = provider.compare_sources(data.get('sources'), data.get('model'))
                elif self.path in ('/translate-image', '/ocr-image'):
                    encoded = data.get('image')
                    if not isinstance(encoded, str) or not encoded or len(encoded) > ((MAX_IMAGE_BYTES + 2) // 3) * 4:
                        raise ValueError('Invalid image size')
                    try:
                        image = base64.b64decode(encoded, validate=True)
                    except (ValueError, binascii.Error) as error:
                        raise ValueError('Invalid image encoding') from error
                    if not image or len(image) > MAX_IMAGE_BYTES:
                        raise ValueError('Invalid image size')
                    result = (translate_image(image, provider, data.get('model'))
                              if self.path == '/translate-image' else ocr_image(image))
                elif self.path == '/logout':
                    revoked = provider.logout()
                    result = {'signed_in': False, 'remote_revoked': revoked}
                else:
                    self._json(404, {'error': 'not_found'})
                    return
            except SignInRequired:
                self._json(401, {'error': 'sign_in_required'})
            except OcrUnavailable:
                self._json(422, {'error': 'ocr_unavailable'})
            except (ValueError, TypeError, KeyError, json.JSONDecodeError):
                self._json(400, {'error': 'bad_request'})
            except Exception:
                self._json(502, {'error': 'provider_unavailable'})
            else:
                self._json(200, result)

    return CompanionServer(('127.0.0.1', port), Handler)


def main():
    parser = argparse.ArgumentParser(description='Private bilingual translation companion')
    parser.add_argument('--port', type=int, default=DEFAULT_PORT)
    parser.add_argument('--data-dir', type=Path, default=Path(os.environ['LOCALAPPDATA']) / 'ImmersiveTranslateLocal')
    args = parser.parse_args()
    provider = ChatGptProvider(DpapiStore(args.data_dir / 'auth.dpapi'), args.data_dir / 'host-id.txt')
    try:
        with make_server(provider, args.port) as server:
            if sys.stdout is not None:
                print(f'Local translation companion ready on 127.0.0.1:{server.server_port}', flush=True)
            try:
                server.serve_forever()
            except KeyboardInterrupt:
                pass
    except OSError as error:
        if sys.stderr is not None:
            print(f'Local service could not bind 127.0.0.1:{args.port}: {error}', file=sys.stderr)
        raise SystemExit(2) from error


if __name__ == '__main__':
    main()

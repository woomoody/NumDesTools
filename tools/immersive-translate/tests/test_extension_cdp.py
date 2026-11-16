"""Real isolated Chrome extension check; never use the daily Chrome profile."""

import asyncio
import base64
import json
import shutil
import subprocess
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.request import urlopen

from websockets.asyncio.client import connect

from local_translate.provider import SignInRequired
from local_translate.server import EXTENSION_ID, make_server

ROOT = Path(__file__).resolve().parents[1]
EXTENSION = ROOT / 'extension'
CHROME = Path('C:/Program Files/Google/Chrome/Application/chrome.exe')
SCRATCH = Path.home() / 'AppData/Local/hermes/cache/scratch'


class Page(BaseHTTPRequestHandler):
    def log_message(self, *_args):
        pass

    def handle(self):
        try:
            super().handle()
        except ConnectionResetError:
            pass  # Chrome may close an idle keepalive connection on shutdown.

    def do_GET(self):
        body = ('<!doctype html><meta charset="utf-8"><main>'
                '<p>The small red boat is under the bridge.</p>'
                '<p>The gentle wind carries the paper kite across the harbor.</p>'
                '<pre>console.log("skip this code")</pre></main>').encode()
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)


class FakeTranslationProvider:
    def __init__(self, signed_in=True):
        self.signed_in = signed_in
        self.login_started = False
        self.requests = 0

    def status(self):
        return {'signed_in': self.signed_in,
                'account': 'test@example.invalid' if self.signed_in else None}

    def begin(self, redirect_uri):
        self.login_started = True
        return 'https://auth.openai.com/api/accounts/authorize?client_id=demo&state=synthetic'

    def models(self):
        return ['gpt-6.1-sol']

    def translate(self, texts, model=None):
        if not self.signed_in:
            raise SignInRequired()
        self.requests += 1
        return ['那艘红色的小船在桥下。' if 'red boat' in text else
                '微风带着纸风筝越过港口。' if 'paper kite' in text else '港口故事。'
                for text in texts]


async def cdp(url, method, params):
    async with connect(url, max_size=2**22) as socket:
        await socket.send(json.dumps({'id': 1, 'method': method, 'params': params}))
        while True:
            result = json.loads(await asyncio.wait_for(socket.recv(), timeout=8))
            if result.get('id') == 1:
                if 'error' in result:
                    raise RuntimeError(f'{method}: {result["error"]}')
                return result.get('result', {})


async def evaluate(url, expression):
    response = await cdp(url, 'Runtime.evaluate', {
        'expression': expression, 'returnByValue': True, 'awaitPromise': True,
    })
    exception = response.get('exceptionDetails')
    if exception:
        raise RuntimeError(f'Chrome evaluation failed: {exception.get("text")}')
    return response.get('result', {}).get('value')


@unittest.skipUnless(CHROME.is_file(), 'Chrome is not installed')
class ExtensionChromeTests(unittest.TestCase):
    def test_bilingual_page_uses_real_extension_and_preserves_original_and_code(self):
        self.run_browser_case(signed_in=True)

    def test_missing_login_opens_authorization_then_resumes_translation(self):
        self.run_browser_case(signed_in=False)

    def run_browser_case(self, signed_in):
        self.assertTrue((EXTENSION / 'manifest.json').is_file(), 'Extension not authored yet')
        provider = FakeTranslationProvider(signed_in)
        companion = make_server(provider, port=0)
        fixture = ThreadingHTTPServer(('127.0.0.1', 0), Page)
        servers = [companion, fixture]
        threads = [threading.Thread(target=server.serve_forever, daemon=True) for server in servers]
        for thread in threads:
            thread.start()
        try:
            asyncio.run(self._browser(fixture.server_port, companion.server_port, provider))
        finally:
            for server, thread in zip(servers, threads):
                server.shutdown()
                server.server_close()
                thread.join(timeout=3)

    async def _browser(self, fixture_port, companion_port, provider):
        SCRATCH.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=SCRATCH) as directory:
            root = Path(directory)
            extension = root / 'extension'
            shutil.copytree(EXTENSION, extension)
            worker = extension / 'service_worker.js'
            code = worker.read_text(encoding='utf-8')
            self.assertIn('http://127.0.0.1:8765', code)
            worker.write_text(code.replace('http://127.0.0.1:8765', f'http://127.0.0.1:{companion_port}'), encoding='utf-8')
            profile = root / 'chrome-profile'
            chrome = subprocess.Popen([
                str(CHROME), '--headless=new', '--no-first-run', '--no-default-browser-check',
                '--disable-background-networking', '--remote-debugging-port=0',
                '--user-data-dir=' + str(profile), '--enable-unsafe-extension-debugging',
                f'http://127.0.0.1:{fixture_port}/page',
            ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            try:
                port_file = profile / 'DevToolsActivePort'
                for _ in range(100):
                    if port_file.is_file():
                        break
                    await asyncio.sleep(0.1)
                self.assertTrue(port_file.is_file(), 'Chrome DevTools did not start')
                port = int(port_file.read_text().splitlines()[0])
                version = json.load(urlopen(f'http://127.0.0.1:{port}/json/version', timeout=5))
                result = await cdp(version['webSocketDebuggerUrl'], 'Extensions.loadUnpacked',
                                   {'path': str(extension)})
                self.assertEqual(result['id'], EXTENSION_ID)
                injected = False
                for _ in range(45):
                    targets = json.load(urlopen(f'http://127.0.0.1:{port}/json/list', timeout=5))
                    if provider.login_started and not provider.signed_in:
                        auth_tab = next((entry for entry in targets if entry['type'] == 'page'
                                         and entry['url'].startswith('https://auth.openai.com/')), None)
                        if auth_tab:
                            provider.signed_in = True  # Synthetic callback result; no real login is faked.
                    pages = [target for target in targets if target['type'] == 'page'
                             and target['url'].endswith('/page')]
                    workers = [target for target in targets if target['type'] == 'service_worker'
                               and target['url'].startswith(f'chrome-extension://{EXTENSION_ID}/')]
                    if pages and workers and not injected:
                        await cdp(pages[0]['webSocketDebuggerUrl'], 'Page.reload', {})
                        await asyncio.sleep(0.5)
                        injected = bool(await evaluate(pages[0]['webSocketDebuggerUrl'],
                            "(() => {const button=document.querySelector('#it-root')?.shadowRoot?.querySelector('#it-floating');"
                            "if(!button)return false;button.click();return true})()"))
                    if pages and injected:
                        result = await evaluate(pages[0]['webSocketDebuggerUrl'],
                            "({original:document.querySelector('p').textContent,"
                            " translations:Array.from(document.querySelectorAll('main p + .it-translation'),"
                            " node=>node.textContent),code:document.querySelector('pre').textContent})")
                        if len(result['translations']) == 2:
                            before_popup = provider.requests
                            if provider.login_started:
                                self.assertTrue(provider.signed_in)
                            self.assertEqual(result['translations'],
                                             ['那艘红色的小船在桥下。', '微风带着纸风筝越过港口。'])
                            self.assertIn('red boat', result['original'])
                            self.assertIn('skip this code', result['code'])
                            visual = await evaluate(pages[0]['webSocketDebuggerUrl'],
                                "(() => {const node=document.querySelector('main p + .it-translation');"
                                "const s=getComputedStyle(node);return {background:s.backgroundColor,"
                                "border:s.borderLeftWidth,padding:s.paddingTop,font:parseFloat(s.fontSize),"
                                "originalFont:parseFloat(getComputedStyle(node.previousElementSibling).fontSize),"
                                "gap:node.getBoundingClientRect().top-node.previousElementSibling.getBoundingClientRect().bottom}})()")
                            self.assertIn(visual['background'], ('transparent', 'rgba(0, 0, 0, 0)'),
                                          'Inline translation should not be a full-width green card')
                            self.assertEqual(visual['border'], '0px')
                            self.assertLessEqual(float(visual['padding'].removesuffix('px')), 2)
                            self.assertLessEqual(visual['font'], visual['originalFont'])
                            self.assertGreaterEqual(visual['gap'], 0)
                            self.assertLessEqual(visual['gap'], 12,
                                                 'Translation must sit close to the original paragraph')
                            screenshot = await cdp(pages[0]['webSocketDebuggerUrl'],
                                                   'Page.captureScreenshot', {'format': 'png'})
                            path = SCRATCH / 'immersive-translate-extension-evidence.png'
                            path.write_bytes(base64.b64decode(screenshot['data']))
                            popup_target = await cdp(version['webSocketDebuggerUrl'], 'Target.createTarget',
                                {'url': f'chrome-extension://{EXTENSION_ID}/popup.html'})
                            for _ in range(20):
                                targets = json.load(urlopen(f'http://127.0.0.1:{port}/json/list', timeout=5))
                                popup = next((entry for entry in targets if entry['id'] == popup_target['targetId']), None)
                                if popup:
                                    view = await evaluate(popup['webSocketDebuggerUrl'],
                                        "({status:document.querySelector('#status')?.textContent,"
                                        " model:document.querySelector('#model')?.value,"
                                        " deepseekDisabled:document.querySelector('#provider option[value=deepseek]')?.disabled})")
                                    if view and view.get('model') == 'gpt-6.1-sol':
                                        self.assertIn('test@example.invalid', view['status'])
                                        self.assertTrue(view['deepseekDisabled'])
                                        await asyncio.sleep(0.5)
                                        self.assertEqual(provider.requests, before_popup,
                                            'Opening the popup must not retranslate already displayed text')
                                        self.assertEqual(await evaluate(pages[0]['webSocketDebuggerUrl'],
                                            "document.querySelectorAll('main p + .it-translation').length"), 2,
                                            'Opening the popup must not remove visible translations')
                                        await cdp(popup['webSocketDebuggerUrl'],
                                                  'Emulation.setDeviceMetricsOverride',
                                                  {'width': 380, 'height': 520, 'deviceScaleFactor': 1, 'mobile': False})
                                        popup_image = await cdp(popup['webSocketDebuggerUrl'],
                                                                'Page.captureScreenshot',
                                                                {'format': 'png', 'captureBeyondViewport': True})
                                        (SCRATCH / 'immersive-translate-popup-evidence.png').write_bytes(
                                            base64.b64decode(popup_image['data']))
                                        if not provider.login_started:
                                            await evaluate(popup['webSocketDebuggerUrl'],
                                                           "document.querySelector('#login').click(); true")
                                            for _ in range(20):
                                                if provider.login_started:
                                                    break
                                                await asyncio.sleep(0.1)
                                            self.assertTrue(provider.login_started,
                                                            'Popup login button did not reach the companion')
                                        break
                                await asyncio.sleep(0.2)
                            else:
                                self.fail(f'Extension popup never showed the signed-in account and model: {view}')
                            print(f'CHROME_E2E_PASS screenshot={path}')
                            return
                    await asyncio.sleep(0.5)
                self.fail('Real extension never produced two bilingual paragraphs')
            finally:
                chrome.terminate()
                try:
                    chrome.wait(timeout=7)
                except subprocess.TimeoutExpired:
                    chrome.kill()
                    chrome.wait(timeout=7)


if __name__ == '__main__':
    unittest.main()

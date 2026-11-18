"""Exercise opt-in image translation in an isolated Chrome extension."""
import asyncio
import base64
import json
import os
import shutil
import subprocess
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.request import urlopen

from test_extension_cdp import CHROME, EXTENSION, SCRATCH, cdp, evaluate
from test_image_translate import synthetic_png
from local_translate.server import EXTENSION_ID, make_server


class Fixture(BaseHTTPRequestHandler):
    image = b''
    def log_message(self, *_args):
        pass
    def do_GET(self):
        data = self.image if self.path == '/image.png' else (
            b'<html><body><p id="article">Main article text must be translated first.</p>'
            b'<img id="sample" src="/image.png"></body></html>'
            if self.path == '/text-page' else
            b'<html><body><img id="sample" src="/image.png"></body></html>')
        self.send_response(200)
        self.send_header('Content-Type', 'image/png' if self.path == '/image.png' else 'text/html')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)


class Provider:
    def __init__(self, block_first=False):
        self.calls = []
        self.block_first = block_first
        self.started = threading.Event()
        self.release = threading.Event()
    def translate(self, texts, model=None):
        self.calls.append(texts)
        if self.block_first and len(self.calls) == 1:
            self.started.set()
            self.release.wait(timeout=8)
        return ['你好世界' for _ in texts]
    def status(self):
        return {'signed_in': True, 'account': 'test@example.invalid'}


@unittest.skipUnless(CHROME.is_file(), 'Chrome not installed')
class ImageExtensionTests(unittest.TestCase):
    def test_selected_image_through_ocr_translation_and_panel(self):
        self.run_image_case(auto=False)

    def test_visible_image_automatically_translates_only_after_enabling(self):
        self.run_image_case(auto=True)

    def test_text_is_requested_before_automatic_image_ocr(self):
        self.run_image_case(auto=True, text_first=True, block_first=True)

    def test_image_translation_cache_survives_reload_for_a_short_time(self):
        self.run_image_case(auto=True, cache_reload=True)

    @unittest.skipUnless(os.environ.get('IMMERSIVE_REAL_BANNER') == '1', 'Explicit live GPT test only')
    def test_real_banner_with_authorized_live_service(self):
        Fixture.image = urlopen('https://web.poecdn.com/public/news/2026-11-07/ExileCon/Packs/banner.jpg', timeout=20).read()
        web = ThreadingHTTPServer(('127.0.0.1', 0), Fixture)
        thread = threading.Thread(target=web.serve_forever, daemon=True)
        thread.start()
        try:
            asyncio.run(self._run(web.server_port, 8765, True, None, real=True))
        finally:
            web.shutdown(); web.server_close(); thread.join(timeout=3)

    def run_image_case(self, auto, text_first=False, block_first=False, cache_reload=False):
        Fixture.image = synthetic_png()
        web = ThreadingHTTPServer(('127.0.0.1', 0), Fixture)
        provider = Provider(block_first=block_first)
        companion = make_server(provider, port=0)
        threads = [threading.Thread(target=s.serve_forever, daemon=True) for s in (web, companion)]
        for thread in threads:
            thread.start()
        try:
            asyncio.run(self._run(web.server_port, companion.server_port, auto, provider, text_first=text_first,
                                  block_first=block_first, cache_reload=cache_reload))
        finally:
            provider.release.set()
            for server, thread in zip((web, companion), threads):
                server.shutdown(); server.server_close(); thread.join(timeout=3)

    async def _run(self, web_port, companion_port, auto, provider, text_first=False, block_first=False,
                   cache_reload=False, real=False):
        with tempfile.TemporaryDirectory(dir=SCRATCH) as tmp:
            root = Path(tmp); ext = root / 'extension'; shutil.copytree(EXTENSION, ext)
            worker = ext / 'service_worker.js'
            worker.write_text(worker.read_text(encoding='utf-8').replace('http://127.0.0.1:8765', f'http://127.0.0.1:{companion_port}'), encoding='utf-8')
            profile = root / 'profile'
            host = 'public.example.test' if auto else '127.0.0.1'
            chrome = subprocess.Popen([str(CHROME), '--headless=new', '--no-first-run', '--disable-background-networking',
                '--remote-debugging-port=0', '--enable-unsafe-extension-debugging', '--user-data-dir='+str(profile),
                '--no-proxy-server', '--host-resolver-rules=MAP public.example.test 127.0.0.1',
                f'http://{host}:{web_port}/{"text-page" if text_first else "page"}'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            try:
                for _ in range(100):
                    if (profile / 'DevToolsActivePort').exists(): break
                    await asyncio.sleep(.1)
                port = int((profile / 'DevToolsActivePort').read_text().splitlines()[0])
                version = json.load(urlopen(f'http://127.0.0.1:{port}/json/version'))
                self.assertEqual((await cdp(version['webSocketDebuggerUrl'], 'Extensions.loadUnpacked', {'path': str(ext)}))['id'], EXTENSION_ID)
                for _ in range(50):
                    targets = json.load(urlopen(f'http://127.0.0.1:{port}/json/list'))
                    page = next((t for t in targets if t['type']=='page' and (t['url'].endswith('/page') or t['url'].endswith('/text-page'))), None)
                    bg = next((t for t in targets if t['type']=='service_worker' and EXTENSION_ID in t['url']), None)
                    if page and bg and await evaluate(page['webSocketDebuggerUrl'], "!!document.querySelector('#it-root')"): break
                    await asyncio.sleep(.2)
                else: self.fail('Extension did not attach')
                bgws, pagews = bg['webSocketDebuggerUrl'], page['webSocketDebuggerUrl']
                if auto:
                    await asyncio.sleep(.5)
                    if not real:
                        self.assertEqual(provider.calls, [], 'No image OCR/translation before opt-in')
                    await evaluate(pagews, "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').click();true")
                    if text_first:
                        for _ in range(50):
                            if provider.started.is_set():
                                break
                            await asyncio.sleep(.1)
                        self.assertTrue(provider.started.is_set(), 'Text page did not start a translation request')
                        self.assertEqual(len(provider.calls), 1,
                                         f'Automatic image OCR must not share the first text slot: {provider.calls}')
                        self.assertIn('Main article text', ' '.join(provider.calls[0]),
                                      f'Automatic image OCR must wait for page text: {provider.calls}')
                    for _ in range(300 if real else 100):
                        has_overlay = await evaluate(pagews,
                            "[...document.querySelectorAll('[data-it-image-overlay]')].some(n=>" +
                            ("/[\\u4e00-\\u9fff]/.test(n.shadowRoot?.querySelector('.panel')?.textContent || ''))" if real else
                             "n.shadowRoot?.querySelector('.panel')?.textContent.includes('你好世界'))"))
                        if has_overlay: break
                        await asyncio.sleep(.2)
                    else: self.fail('Enabling bilingual mode did not overlay recognized image translation')
                    await evaluate(pagews, "new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))")
                    panel = await evaluate(pagews, "(()=>{let p=document.querySelector('[data-it-image-overlay]').shadowRoot.querySelector('.panel');let r=p.getBoundingClientRect();return {x:r.x,right:r.right,width:r.width,view:innerWidth,display:getComputedStyle(p).display}})()")
                    self.assertGreater(panel['width'], 50)
                    self.assertGreaterEqual(panel['x'], 0)
                    self.assertLessEqual(panel['right'], panel['view'], 'Translated image overlay must remain in viewport')
                    self.assertNotEqual(panel['display'], 'none')
                    if not real:
                        self.assertTrue(any('HELLO WORLD' in ' '.join(batch).upper() for batch in provider.calls))
                    if cache_reload:
                        calls_before_reload = len(provider.calls)
                        await cdp(pagews, 'Page.reload', {'ignoreCache': True})
                        for _ in range(50):
                            state = await evaluate(pagews, "({float:!!document.querySelector('#it-root'),pressed:document.querySelector('#it-root')?.shadowRoot?.querySelector('#it-floating')?.getAttribute('aria-pressed')})")
                            if state.get('float') and state.get('pressed') == 'false': break
                            await asyncio.sleep(.1)
                        await evaluate(pagews, "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').click();true")
                        for _ in range(50):
                            if await evaluate(pagews, "[...document.querySelectorAll('[data-it-image-overlay]')].some(n=>n.shadowRoot?.querySelector('.panel')?.textContent.includes('你好世界'))"):
                                break
                            await asyncio.sleep(.1)
                        else: self.fail('Cached image translation was not rendered after reload')
                        self.assertEqual(len(provider.calls), calls_before_reload,
                                         'A recent image translation should be served from persistent cache')
                        return
                    screenshot = await cdp(pagews, 'Page.captureScreenshot', {'format': 'png'})
                    name = 'immersive-real-banner-overlay.png' if real else 'immersive-auto-image-evidence.png'
                    (SCRATCH / name).write_bytes(base64.b64decode(screenshot['data']))
                    if not real:
                        for rejected in ('http://127.0.0.1/private.png', 'http://localhost/private.png',
                                         'https://untrusted.example/private.png', f'http://{host}:{web_port}/image.png?secret=1'):
                            response = await evaluate(bgws, "chrome.tabs.query({active:true,currentWindow:true}).then(t=>dispatch(" +
                                json.dumps({'type': 'TRANSLATE_VISIBLE_IMAGE', 'url': rejected}) +
                                ",{tab:t[0],frameId:0,id:chrome.runtime.id}))")
                            self.assertEqual(response.get('error'), 'forbidden', rejected)
                        await evaluate(bgws, "chrome.storage.local.set({imageAutoEnabled:false}).then(()=>true)")
                        for _ in range(20):
                            if not await evaluate(pagews, "!!document.querySelector('[data-it-image-overlay]')"): break
                            await asyncio.sleep(.1)
                        else: self.fail('Disabling automatic images did not remove overlay')
                        response = await evaluate(bgws, "chrome.tabs.query({active:true,currentWindow:true}).then(t=>dispatch(" +
                            json.dumps({'type': 'TRANSLATE_VISIBLE_IMAGE', 'url': f'http://{host}:{web_port}/image.png'}) +
                            ",{tab:t[0],frameId:0,id:chrome.runtime.id}))")
                        self.assertEqual(response.get('error'), 'forbidden')
                    await asyncio.sleep(.3)
                    await evaluate(pagews, "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').click();true")
                    self.assertFalse(await evaluate(pagews, "!!document.querySelector('[data-it-image-overlay]')"))
                    return
                registered = await evaluate(bgws,
                    "new Promise(resolve => chrome.contextMenus.update('translate-selected-image',"
                    "{title:'翻译这张图片'},()=>resolve(!chrome.runtime.lastError)))")
                self.assertTrue(registered, 'Image context menu is not registered')
                await evaluate(bgws,
                    f"chrome.tabs.query({{url:'http://127.0.0.1:{web_port}/*'}}).then(t=>handleImageMenuClick({{menuItemId:'understand-selected-image',srcUrl:'http://127.0.0.1:{web_port}/image.png'}},t[0])).then(()=>true)")
                for _ in range(100):
                    if await evaluate(bgws, "(chrome.storage.session||chrome.storage.local).get('itAssistantImageContext').then(x => !!x.itAssistantImageContext?.lines?.length)"):
                        break
                    await asyncio.sleep(.1)
                image_context = await evaluate(bgws, "(chrome.storage.session||chrome.storage.local).get('itAssistantImageContext').then(x => x.itAssistantImageContext)")
                self.assertTrue(image_context and image_context['lines'])
                self.assertIn('HELLO', image_context['lines'][0]['text'].upper())
                await evaluate(pagews, "document.querySelector('#sample').dispatchEvent(new MouseEvent('contextmenu',{bubbles:true}));true")
                result = await evaluate(bgws,
                    f"chrome.tabs.query({{url:'http://127.0.0.1:{web_port}/*'}}).then(t=>handleImageMenuClick({{menuItemId:'translate-selected-image',srcUrl:'http://127.0.0.1:{web_port}/image.png'}},t[0])).then(()=>true)")
                self.assertTrue(result)
                for _ in range(100):
                    text = await evaluate(pagews, "document.querySelector('#it-root')?.shadowRoot?.querySelector('#it-image-panel')?.textContent || ''")
                    if '你好世界' in text: break
                    await asyncio.sleep(.2)
                else: self.fail('OCR translated text not displayed: '+text)
                self.assertIn('HELLO', text.upper())
                self.assertEqual(await evaluate(pagews, "document.querySelector('#sample').getAttribute('src')"), '/image.png')
                calls_before_cache_hit = len(provider.calls)
                await evaluate(bgws,
                    f"chrome.tabs.query({{url:'http://127.0.0.1:{web_port}/*'}}).then(t=>handleImageMenuClick({{menuItemId:'translate-selected-image',srcUrl:'http://127.0.0.1:{web_port}/image.png'}},t[0])).then(()=>true)")
                await asyncio.sleep(.3)
                self.assertEqual(len(provider.calls), calls_before_cache_hit,
                                 'A recent explicit image translation should be served from cache')
                screenshot = await cdp(pagews, 'Page.captureScreenshot', {'format': 'png'})
                (SCRATCH / 'immersive-translate-image-evidence.png').write_bytes(base64.b64decode(screenshot['data']))
                await evaluate(pagews, "document.querySelector('#it-root').shadowRoot.querySelector('#it-image-close').click();true")
                self.assertTrue(await evaluate(pagews, "document.querySelector('#it-root').shadowRoot.querySelector('#it-image-panel').hidden"))
            finally:
                chrome.terminate()
                try: chrome.wait(timeout=7)
                except subprocess.TimeoutExpired: chrome.kill(); chrome.wait(timeout=7)


if __name__ == '__main__': unittest.main()

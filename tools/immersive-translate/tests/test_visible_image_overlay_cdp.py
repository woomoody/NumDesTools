"""Standalone overlay contract tested in disposable headless Chrome, no extensions or account."""
import asyncio
import base64
import json
import subprocess
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.request import urlopen

from test_extension_cdp import CHROME, SCRATCH, cdp, evaluate
from test_image_translate import synthetic_png

ROOT = Path(__file__).resolve().parents[1]
MODULE = ROOT / 'extension' / 'visible_image_overlay.js'
BANNER = SCRATCH / 'poe-banner-ocr.jpg'

class Page(BaseHTTPRequestHandler):
    def log_message(self, *_): pass
    def do_GET(self):
        if self.path in ('/banner.jpg', '/other.jpg'):
            data = BANNER.read_bytes() if BANNER.exists() else synthetic_png()
            content_type = 'image/jpeg' if BANNER.exists() else 'image/png'
        else:
            data = b'''<!doctype html><style>body{background:#252525;color:white;margin:30px} img{display:block;width:920px;height:150px} .off{margin-top:1400px}</style><h1>Fixture</h1><a id="link" href="#clicked"><img id="banner" src="/banner.jpg"></a><img class="off" src="/banner.jpg">'''
            content_type = 'text/html'
        self.send_response(200); self.send_header('Content-Type', content_type); self.send_header('Content-Length', str(len(data))); self.end_headers(); self.wfile.write(data)

@unittest.skipUnless(CHROME.is_file(), 'Chrome unavailable')
class VisibleImageOverlayTests(unittest.TestCase):
    def test_opt_in_overlay_and_disable(self):
        self.assertTrue(MODULE.is_file(), 'standalone image overlay module not yet implemented')
        server = ThreadingHTTPServer(('127.0.0.1', 0), Page)
        thread = threading.Thread(target=server.serve_forever, daemon=True); thread.start()
        try: asyncio.run(self.exercise(server.server_port))
        finally: server.shutdown(); server.server_close(); thread.join(timeout=3)

    async def exercise(self, port):
        with tempfile.TemporaryDirectory(dir=SCRATCH) as tmp:
            profile = Path(tmp) / 'profile'
            process = subprocess.Popen([str(CHROME), '--headless=new', '--no-first-run', '--disable-background-networking', '--remote-debugging-port=0', '--window-size=1200,800', '--user-data-dir='+str(profile), f'http://127.0.0.1:{port}/'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            try:
                for _ in range(100):
                    if (profile / 'DevToolsActivePort').exists(): break
                    await asyncio.sleep(.1)
                debug_port = int((profile / 'DevToolsActivePort').read_text().splitlines()[0])
                targets = json.load(urlopen(f'http://127.0.0.1:{debug_port}/json/list'))
                ws = next(t['webSocketDebuggerUrl'] for t in targets if t['type'] == 'page')
                for _ in range(100):
                    if await evaluate(ws, "document.readyState === 'complete' && !!document.querySelector('#banner')"): break
                    await asyncio.sleep(.1)
                else: self.fail('fixture did not load')
                await evaluate(ws, MODULE.read_text(encoding='utf8'))
                await evaluate(ws, '''window.calls=[]; window.overlay=window.createVisibleImageOverlay({translate: async url=>{calls.push(url); return {width:920,height:150,lines:[{text:'FULL RELEASE',translation:'正式发布',bounds:{x:307,y:33,width:309,height:35}},{text:'SUPPORTER PACKS',translation:'支持者礼包',bounds:{x:355,y:77,width:212,height:18}},{text:'AVAILABLE NOW',translation:'现已推出',bounds:{x:338,y:114,width:241,height:21}},{text:'@即M叩 00 冫',translation:'@即M叩 00 冫',bounds:{x:350,y:10,width:80,height:20}}]}}}); true''')
                self.assertEqual(await evaluate(ws, 'calls.length'), 0, 'must not fetch before opt-in')
                await evaluate(ws, 'overlay.enable(); true')
                for _ in range(40):
                    if await evaluate(ws, "document.querySelector('[data-it-image-overlay]')?.shadowRoot?.textContent.includes('正式发布') || false"): break
                    await asyncio.sleep(.1)
                else: self.fail('visible image translation not rendered: ' + str(await evaluate(ws, "JSON.stringify({calls,html:document.body.innerHTML,imgs:[...document.images].map(i=>({src:i.src,complete:i.complete,naturalWidth:i.naturalWidth,rect:i.getBoundingClientRect().toJSON()}))})")))
                self.assertEqual(await evaluate(ws, 'calls.length'), 1, 'off-screen image must not be requested')
                self.assertTrue(await evaluate(ws, "document.querySelector('[data-it-image-overlay]').shadowRoot.textContent.includes('支持者礼包')"))
                self.assertFalse(await evaluate(ws, "document.querySelector('[data-it-image-overlay]').shadowRoot.textContent.includes('@即M叩')"),
                                 'Unchanged noisy OCR is not a translation and must not clutter the image')
                self.assertEqual(await evaluate(ws, "document.elementFromPoint(document.querySelector('#banner').getBoundingClientRect().left+10,document.querySelector('#banner').getBoundingClientRect().top+10).id"), 'banner')
                screenshot = await cdp(ws, 'Page.captureScreenshot', {'format':'png'})
                (SCRATCH / 'visible-image-overlay-evidence.png').write_bytes(base64.b64decode(screenshot['data']))
                await evaluate(ws, 'overlay.disable(); true')
                self.assertFalse(await evaluate(ws, "!!document.querySelector('[data-it-image-overlay]')"))
                # A late provider response may not paint after disabling the mode.
                await evaluate(ws, "window.delayed = createVisibleImageOverlay({translate:()=>new Promise(r=>window.resolveDelayed=r)}); delayed.enable(); true")
                for _ in range(30):
                    if await evaluate(ws, "typeof window.resolveDelayed === 'function'"): break
                    await asyncio.sleep(.1)
                else: self.fail('delayed request was not started')
                await evaluate(ws, "delayed.disable(); resolveDelayed({width:920,height:150,lines:[{translation:'late',bounds:{x:1,width:20}}]}); true")
                await asyncio.sleep(.2)
                self.assertFalse(await evaluate(ws, "!!document.querySelector('[data-it-image-overlay]')"))
                # Replacing an image URL must not leave the previous translation stuck.
                await evaluate(ws, "window.changing=createVisibleImageOverlay({translate:async url=>{calls.push(url); return {width:920,height:150,lines:[{translation:url.endsWith('other.jpg')?'新图片':'旧图片',bounds:{x:307,width:309}}]}}}); changing.enable(); true")
                for _ in range(30):
                    if await evaluate(ws, "document.querySelector('[data-it-image-overlay]')?.shadowRoot?.textContent.includes('旧图片') || false"): break
                    await asyncio.sleep(.1)
                await evaluate(ws, "document.querySelector('#banner').src='/other.jpg'; true")
                for _ in range(30):
                    if await evaluate(ws, "document.querySelector('[data-it-image-overlay]')?.shadowRoot?.textContent.includes('新图片') || false"): break
                    await asyncio.sleep(.1)
                else: self.fail('new image URL was not translated')
                await evaluate(ws, 'changing.disable(); true')
            finally:
                process.terminate()
                try: process.wait(timeout=7)
                except subprocess.TimeoutExpired: process.kill(); process.wait(timeout=7)

if __name__ == '__main__': unittest.main()

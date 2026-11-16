"""Regression: translated image panels must not obscure OCR text.

A loopback-only SVG and fake OCR/translation run in a disposable headless
Chrome profile; no extension, real provider, credentials or user profile.
"""
import asyncio
import json
import subprocess
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.request import urlopen

from test_extension_cdp import CHROME, SCRATCH, evaluate

MODULE = Path(__file__).resolve().parents[1] / 'extension' / 'visible_image_overlay.js'


class Fixture(BaseHTTPRequestHandler):
    def log_message(self, *_):
        pass

    def do_GET(self):
        if self.path == '/banner.svg':
            body = b'''<svg xmlns="http://www.w3.org/2000/svg" width="920" height="150"><rect width="920" height="150" fill="#400"/><text x="100" y="41" textLength="720" lengthAdjust="spacingAndGlyphs" font-family="sans-serif" font-size="32" fill="white">FULL RELEASE SUPPORTER PACKS AVAILABLE NOW</text></svg>'''
            content_type = 'image/svg+xml'
        else:
            body = b'''<!doctype html><style>body{margin:30px}img{display:block;width:920px;height:150px}</style><div id="fixed-card" style="height:150px;position:relative"><a href="#clicked"><img id="banner" src="/banner.svg"></a></div><div id="next-card">NEXT PRODUCT CARD</div>'''
            content_type = 'text/html'
        self.send_response(200)
        self.send_header('Content-Type', content_type)
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)


@unittest.skipUnless(CHROME.is_file(), 'Chrome unavailable')
class ImageOverlayTextOcclusionTests(unittest.TestCase):
    def test_translation_avoids_ocr_boxes_even_without_a_side_gutter(self):
        server = ThreadingHTTPServer(('127.0.0.1', 0), Fixture)
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            asyncio.run(self.exercise(server.server_port))
        finally:
            server.shutdown()
            server.server_close()
            thread.join(timeout=3)

    async def exercise(self, port):
        SCRATCH.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=SCRATCH) as tmp:
            profile = Path(tmp) / 'profile'
            process = subprocess.Popen([
                str(CHROME), '--headless=new', '--no-first-run',
                '--disable-background-networking', '--remote-debugging-port=0',
                '--window-size=1100,800', '--user-data-dir=' + str(profile),
                f'http://127.0.0.1:{port}/',
            ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            try:
                for _ in range(100):
                    if (profile / 'DevToolsActivePort').exists():
                        break
                    await asyncio.sleep(.1)
                else:
                    self.fail('isolated Chrome did not start')
                debug_port = int((profile / 'DevToolsActivePort').read_text().splitlines()[0])
                targets = json.load(urlopen(f'http://127.0.0.1:{debug_port}/json/list'))
                ws = next(t['webSocketDebuggerUrl'] for t in targets if t['type'] == 'page')
                for _ in range(100):
                    if await evaluate(ws, "document.querySelector('#banner')?.naturalWidth === 920"):
                        break
                    await asyncio.sleep(.1)
                else:
                    self.fail('fixture image did not load')
                await evaluate(ws, MODULE.read_text(encoding='utf8'))
                await evaluate(ws, '''window.overlay = createVisibleImageOverlay({translate: async () => ({
                    width: 920, height: 150, lines: [{text: 'FULL RELEASE SUPPORTER PACKS AVAILABLE NOW',
                    translation: '正式发布，支持者礼包现已推出', bounds: {x: 100, y: 10, width: 720, height: 40}}]
                })}); overlay.enable(); true''')
                for _ in range(100):
                    if await evaluate(ws, "!!document.querySelector('[data-it-image-overlay]')?.shadowRoot?.querySelector('.panel')"):
                        break
                    await asyncio.sleep(.1)
                else:
                    self.fail('translation panel was not rendered')
                await evaluate(ws, 'new Promise(r => requestAnimationFrame(() => requestAnimationFrame(() => r(true))))')
                geometry = await evaluate(ws, '''(() => {
                    const image = document.querySelector('#banner').getBoundingClientRect();
                    const panel = document.querySelector('[data-it-image-overlay]').shadowRoot.querySelector('.panel');
                    const p = panel.getBoundingClientRect();
                    const box = {left:image.left+100*image.width/920, top:image.top+10*image.height/150,
                        right:image.left+820*image.width/920, bottom:image.top+50*image.height/150};
                    const overlapWidth = Math.max(0, Math.min(p.right,box.right)-Math.max(p.left,box.left));
                    const overlapHeight = Math.max(0, Math.min(p.bottom,box.bottom)-Math.max(p.top,box.top));
                    return {panel:p.toJSON(), ocr:box, overlapWidth, overlapHeight,
                        visible: !panel.hidden && getComputedStyle(panel).display !== 'none' && p.width > 0 && p.height > 0,
                        translation:panel.textContent, hit:document.elementFromPoint(image.left+5,image.top+5)?.id};
                })()''')
                self.assertTrue(geometry['visible'], geometry)
                self.assertIn('正式发布', geometry['translation'])
                self.assertEqual(geometry['hit'], 'banner', 'overlay must not intercept clicks')
                self.assertEqual(geometry['overlapWidth'] * geometry['overlapHeight'], 0,
                                 f'translation panel obscures original OCR text: {geometry}')
                await evaluate(ws, "let img=document.querySelector('#banner');img.style.width='460px';img.style.height='75px';window.dispatchEvent(new Event('resize'));true")
                await evaluate(ws, 'new Promise(r => requestAnimationFrame(() => requestAnimationFrame(() => r(true))))')
                scaled = await evaluate(ws, """(() => {const i=document.querySelector('#banner').getBoundingClientRect(),
                    p=document.querySelector('[data-it-image-overlay]').shadowRoot.querySelector('.panel'),r=p.getBoundingClientRect(),
                    b={left:i.left+100*i.width/920,top:i.top+10*i.height/150,right:i.left+820*i.width/920,bottom:i.top+50*i.height/150},
                    f=document.querySelector('[data-it-image-fallback]');
                    return {image:i.toJSON(),panel:r.toJSON(),panelVisible:!p.hidden,box:b,
                      fallback:f?.getBoundingClientRect().toJSON() || null};})()""")
                if scaled['panelVisible']:
                    p, b = scaled['panel'], scaled['box']
                    self.assertFalse(min(p['right'], b['right']) > max(p['left'], b['left']) and
                                     min(p['bottom'], b['bottom']) > max(p['top'], b['top']), scaled)
                else:
                    self.assertIsNotNone(scaled['fallback'], scaled)
                    self.assertGreaterEqual(scaled['fallback']['top'], scaled['image']['bottom'], scaled)
                # When every part of the image contains text, use an in-flow
                # fallback below it rather than hiding or covering the source.
                await evaluate(ws, "overlay.disable();document.querySelector('#banner').removeAttribute('style'); window.dense=createVisibleImageOverlay({translate:async()=>({width:920,height:150,lines:[{text:'FULL IMAGE',translation:'完整图片译文',bounds:{x:0,y:0,width:920,height:150}}]})});dense.enable();true")
                for _ in range(50):
                    if await evaluate(ws, "!!document.querySelector('[data-it-image-fallback]')?.shadowRoot?.textContent.includes('完整图片译文')"):
                        break
                    await asyncio.sleep(.1)
                else:
                    self.fail('No safe on-image position: expected a visible in-flow translation')
                fallback = await evaluate(ws, """(() => {const img=document.querySelector('#banner').getBoundingClientRect(),
                    f=document.querySelector('[data-it-image-fallback]'),r=f.getBoundingClientRect();
                    return {image:img.toJSON(),fallback:r.toJSON(),next:document.querySelector('#next-card').getBoundingClientRect().toJSON(),visible:getComputedStyle(f).display!=='none',
                      hit:document.elementFromPoint(img.left+5,img.top+5)?.id};})()""")
                self.assertTrue(fallback['visible'], fallback)
                self.assertGreaterEqual(fallback['fallback']['top'], fallback['image']['bottom'], fallback)
                self.assertLessEqual(fallback['fallback']['bottom'], fallback['next']['top'], 'Fallback must not overlap the next fixed-height card')
                self.assertEqual(fallback['hit'], 'banner', 'fallback must not intercept the original link')
                await evaluate(ws, 'dense.disable();true')
                self.assertFalse(await evaluate(ws, "!!document.querySelector('[data-it-image-fallback]')"))
            finally:
                process.terminate()
                try:
                    process.wait(timeout=7)
                except subprocess.TimeoutExpired:
                    process.kill()
                    process.wait(timeout=7)


if __name__ == '__main__':
    unittest.main()

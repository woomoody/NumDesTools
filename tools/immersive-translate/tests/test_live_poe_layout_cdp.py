"""Opt-in real-website layout test in an isolated Chrome profile.

No daily browser profile is used; provider replies are synthetic unless explicitly requested.
"""
import asyncio
import base64
import json
import os
import shutil
import subprocess
import tempfile
import threading
import unittest
from pathlib import Path
from urllib.request import urlopen

from local_translate.server import EXTENSION_ID, make_server
from test_extension_cdp import CHROME, EXTENSION, SCRATCH, cdp, evaluate
from test_interactions_cdp import QuickProvider


class ChineseProvider(QuickProvider):
    def translate(self, texts, model=None):
        self.calls.append(list(texts))
        def translation(text):
            if 'discounted' in text:
                return '高级储物箱页特价 120 点'
            if 'Premium Quad' in text:
                return '高级四格储物箱页'
            if 'Deal of the Day' in text:
                return '今日特惠'
            return '示例中文译文'
        return [translation(text) for text in texts]


class DelayedChineseProvider(ChineseProvider):
    def __init__(self):
        super().__init__(block_all=True)
        self.started = threading.Event()
        self.release = threading.Event()

    def translate(self, texts, model=None):
        self.calls.append(list(texts))
        self.started.set()
        self.release.wait(timeout=25)
        return ['示例中文译文' for _ in texts]


@unittest.skipUnless(CHROME.is_file() and os.environ.get('IMMERSIVE_LIVE_POE') == '1',
                     'Opt-in real website test; may depend on network availability')
class LivePoeLayoutTests(unittest.TestCase):
    def test_live_page_prioritizes_article_and_shows_a_spinner_per_text(self):
        provider = DelayedChineseProvider()
        companion = make_server(provider, port=0)
        thread = threading.Thread(target=companion.serve_forever, daemon=True)
        thread.start()
        try:
            asyncio.run(self.exercise(companion.server_port, blocked_provider=provider))
        finally:
            provider.release.set()
            companion.shutdown()
            companion.server_close()
            thread.join(timeout=3)

    def test_product_title_translation_never_overlaps_real_original(self):
        if os.environ.get('IMMERSIVE_LIVE_PROVIDER') == '1':
            asyncio.run(self.exercise(8765))
            return
        companion = make_server(ChineseProvider(), port=0)
        thread = threading.Thread(target=companion.serve_forever, daemon=True)
        thread.start()
        try:
            asyncio.run(self.exercise(companion.server_port))
        finally:
            companion.shutdown()
            companion.server_close()
            thread.join(timeout=3)

    async def exercise(self, companion_port, blocked_provider=None):
        with tempfile.TemporaryDirectory(dir=SCRATCH) as tmp:
            root = Path(tmp)
            ext = root / 'extension'
            shutil.copytree(EXTENSION, ext)
            overlay = ext / 'visible_image_overlay.js'
            script = overlay.read_text(encoding='utf-8')
            marker = 'root.append(panel); entries.set(image, {url, result, node: panel}); schedule();'
            self.assertIn(marker, script)
            overlay.write_text(script.replace(marker, "panel.dataset.testImage = url; panel.dataset.testBoxes = JSON.stringify(result.lines.map(l=>l.bounds)); " + marker), encoding='utf-8')
            worker = ext / 'service_worker.js'
            worker.write_text(worker.read_text(encoding='utf-8').replace(
                'http://127.0.0.1:8765', f'http://127.0.0.1:{companion_port}'), encoding='utf-8')
            profile = root / 'profile'
            chrome = subprocess.Popen([
                str(CHROME), '--headless=new', '--no-first-run', '--no-default-browser-check',
                '--disable-background-networking', '--remote-debugging-port=0',
                '--window-size=1600,1000',
                '--enable-unsafe-extension-debugging', '--user-data-dir=' + str(profile),
                'https://www.pathofexile.com/',
            ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            try:
                for _ in range(100):
                    if (profile / 'DevToolsActivePort').exists():
                        break
                    await asyncio.sleep(.1)
                port = int((profile / 'DevToolsActivePort').read_text().splitlines()[0])
                version = json.load(urlopen(f'http://127.0.0.1:{port}/json/version', timeout=5))
                self.assertEqual((await cdp(version['webSocketDebuggerUrl'], 'Extensions.loadUnpacked',
                                            {'path': str(ext)}))['id'], EXTENSION_ID)
                page = worker_ws = None
                for _ in range(100):
                    targets = json.load(urlopen(f'http://127.0.0.1:{port}/json/list', timeout=5))
                    target = next((x for x in targets if x['type'] == 'page' and
                                   x['url'].startswith('https://www.pathofexile.com/')), None)
                    bg = next((x for x in targets if x['type'] == 'service_worker' and EXTENSION_ID in x['url']), None)
                    if target and bg and await evaluate(target['webSocketDebuggerUrl'],
                        "!!document.querySelector('.special.activeSpecial a.name') && !!document.querySelector('#it-root')"):
                        page, worker_ws = target['webSocketDebuggerUrl'], bg['webSocketDebuggerUrl']
                        break
                    await asyncio.sleep(.2)
                self.assertIsNotNone(page, 'Real public website/card did not load; no layout result')
                await cdp(page, 'Emulation.setDeviceMetricsOverride',
                          {'width': 1600, 'height': 1000, 'deviceScaleFactor': 1, 'mobile': False})
                await evaluate(page, "document.fonts.ready.then(()=>true)")
                auto_images = os.environ.get('IMMERSIVE_LIVE_IMAGES') == '1'
                await evaluate(worker_ws, "chrome.storage.local.set({imageAutoEnabled:" +
                               ('true' if auto_images else 'false') + "}).then(()=>true)")
                if blocked_provider:
                    await evaluate(page, "document.querySelector('.newsListItem .content').scrollIntoView({block:'center'});"
                                         "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').click();true")
                    for _ in range(100):
                        if blocked_provider.started.is_set(): break
                        await asyncio.sleep(.1)
                    self.assertTrue(blocked_provider.started.is_set(), 'Actual news article did not start translating')
                    first_batch = blocked_provider.calls[0]
                    self.assertTrue(any('Read More' in text for text in first_batch),
                                    f'Actual main news excerpt should be prioritized: {first_batch}')
                    self.assertFalse(any('Premium Quad Stash Tab' in text for text in first_batch),
                                     f'Sidebar product text should follow main news text: {first_batch}')
                    rows = await evaluate(page, """[...document.querySelectorAll('.it-loading')].filter(n=>{
                      const r=n.getBoundingClientRect();return !n.hidden&&r.width&&r.height&&r.bottom>0&&r.top<innerHeight;
                    }).map(n=>{const source=n.parentElement?.matches('p,h1,h2,h3,blockquote,.content')
                      ?n.parentElement:n.previousElementSibling;const sr=source?.getBoundingClientRect(),nr=n.getBoundingClientRect();return {source:source?.textContent?.trim(),
                      spinner:!!n.querySelector('.it-loading-spinner'),
                      animation:n.querySelector('.it-loading-spinner')&&getComputedStyle(n.querySelector('.it-loading-spinner')).animationName,
                      label:n.getAttribute('aria-label'),sameRow:!!sr&&nr.top<sr.bottom&&nr.bottom>sr.top}})""")
                    self.assertTrue(rows and all(row['spinner'] and row['animation'] != 'none' and row['label']=='正在翻译'
                                                 for row in rows), str(rows))
                    self.assertTrue(all(row['sameRow'] for row in rows),
                                    'Each loading spinner should sit beside its source text, not on a separate row: '+str(rows))
                    screenshot = await cdp(page, 'Page.captureScreenshot', {'format':'png'})
                    path = SCRATCH / 'immersive-poe-loading-spinners-live.png'
                    path.write_bytes(base64.b64decode(screenshot['data']))
                    print('LIVE_POE_PRIORITY', json.dumps({'first_batch': first_batch, 'loading_rows': rows,
                                                           'screenshot': str(path)}, ensure_ascii=False))
                    return
                await evaluate(page, "document.querySelector('.special.activeSpecial').scrollIntoView({block:'center'});"
                                     "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').click();true")
                geometry = None
                geometry_script = """(() => {
                      const source=document.querySelector('.special.activeSpecial a.name');
                      const translation=[...document.querySelectorAll('.it-translation a')].find(a=>a.href===source.href);
                      if (!translation) return null;
                      const toRect=e=>e.getBoundingClientRect().toJSON();
                      return {source:toRect(source), translation:toRect(translation),
                        text:translation.textContent, href:translation.href,
                        sourcePosition:getComputedStyle(source).position, sourceTop:getComputedStyle(source).top};
                    })()"""
                for _ in range(250 if os.environ.get('IMMERSIVE_LIVE_PROVIDER') == '1' else 100):
                    geometry = await evaluate(page, geometry_script)
                    if geometry:
                        break
                    await asyncio.sleep(.2)
                self.assertIsNotNone(geometry, 'Actual page product title did not receive a translation')
                if auto_images:
                    for _ in range(200):
                        panels = await evaluate(page, "[...document.querySelectorAll('[data-it-image-overlay]')].flatMap(h=>[...h.shadowRoot.querySelectorAll('.panel:not([hidden])')]).map(p=>p.textContent)")
                        if len(panels) >= 2:
                            break
                        await asyncio.sleep(.2)
                    print('REAL_POE_IMAGE_PANELS', json.dumps(panels, ensure_ascii=False))
                    self.assertGreaterEqual(len(panels), 2, 'Live site did not show both image overlays')
                    await evaluate(page, 'new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))')
                    collisions = await evaluate(page, """(() => [...document.querySelectorAll('[data-it-image-overlay]')]
                      .flatMap(h=>[...h.shadowRoot.querySelectorAll('.panel:not([hidden])')]).flatMap(p=>{
                        const image=[...document.images].find(i=>(i.currentSrc||i.src)===p.dataset.testImage);
                        if(!image)return [{error:'no image for panel'}];
                        const i=image.getBoundingClientRect(),r=p.getBoundingClientRect();
                        return JSON.parse(p.dataset.testBoxes).map(b=>({panel:r.toJSON(),
                          box:{left:i.left+b.x*i.width/image.naturalWidth,top:i.top+b.y*i.height/image.naturalHeight,
                            right:i.left+(b.x+b.width)*i.width/image.naturalWidth,
                            bottom:i.top+(b.y+b.height)*i.height/image.naturalHeight}})).filter(({panel:a,box:b})=>
                              Math.min(a.right,b.right)>Math.max(a.left,b.left) && Math.min(a.bottom,b.bottom)>Math.max(a.top,b.top));
                      }))()""")
                    self.assertEqual(collisions, [], 'Live image translation overlaps actual OCR boxes')
                if os.environ.get('IMMERSIVE_LIVE_PROVIDER') == '1':
                    for _ in range(180):
                        loading = await evaluate(page, "[...document.querySelectorAll('.it-loading')].filter(e=>{let r=e.getBoundingClientRect();return r.width&&r.height&&r.bottom>0&&r.top<innerHeight}).length")
                        if loading == 0:
                            break
                        await asyncio.sleep(.25)
                    print('REAL_POE_VISIBLE_LOADING', loading)
                await evaluate(page, 'new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))')
                geometry = await evaluate(page, geometry_script)
                image = await cdp(page, 'Page.captureScreenshot', {'format': 'png'})
                path = SCRATCH / ('immersive-poe-layout-live-images.png' if auto_images else 'immersive-poe-layout-live.png')
                path.write_bytes(base64.b64decode(image['data']))
                print('REAL_POE_GEOMETRY', json.dumps(geometry, ensure_ascii=False), 'screenshot=', path)
                a, b = geometry['source'], geometry['translation']
                overlap = min(a['right'], b['right']) > max(a['left'], b['left']) and \
                          min(a['bottom'], b['bottom']) > max(a['top'], b['top'])
                self.assertFalse(overlap, f'Actual product title and translation overlap: {geometry}')
                self.assertTrue(geometry['text'].strip())
                self.assertIn('/shop/item/', geometry['href'])
            finally:
                chrome.terminate()
                try:
                    chrome.wait(timeout=7)
                except subprocess.TimeoutExpired:
                    chrome.kill()
                    chrome.wait(timeout=7)

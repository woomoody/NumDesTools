"""Side-panel webpage understanding smoke test in isolated Chrome."""
import asyncio
import json
import shutil
import subprocess
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.request import urlopen

from local_translate.server import EXTENSION_ID, make_server
from test_extension_cdp import CHROME, EXTENSION, SCRATCH, cdp, evaluate


class Page(BaseHTTPRequestHandler):
    def log_message(self, *_args):
        pass

    def do_GET(self):
        if self.path.startswith('/tab-one'):
            body = ("<!doctype html><meta charset='utf-8'><title>Tab One</title>"
                    "<main><h1>Tab One</h1><p>Tab one says the ferry leaves at dawn.</p></main>").encode()
        elif self.path.startswith('/tab-two'):
            body = ("<!doctype html><meta charset='utf-8'><title>Tab Two</title>"
                    "<main><h1>Tab Two</h1><p>Tab two says the ferry leaves after sunrise.</p></main>").encode()
        elif self.path.startswith('/search'):
            body = ("<!doctype html><meta charset='utf-8'><title>Search results</title>"
                    "<main><h1>Search results</h1>"
                    "<a href='https://example.com/'>Example source one</a>"
                    "<a href='https://example.org/'>Example source two</a>"
                    "<p>Two candidate sources for comparison.</p>"
                    "</main>").encode()
        else:
            body = ("<!doctype html><meta charset='utf-8'><title>Harbor Guide</title>"
                    "<main><article><h1>Harbor Guide</h1>"
                    "<p>The old bridge connects the harbor market to the eastern pier.</p>"
                    "<p>Visitors should check the tide table before taking the morning ferry.</p>"
                    "</article></main>").encode()
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)


class Provider:
    def __init__(self):
        self.pages = []
        self.research_pages = []
        self.review_pages = []
        self.comparison_sources = []
        self.answers = []

    def status(self):
        return {'signed_in': True, 'account': 'assistant@example.invalid'}

    def models(self):
        return ['gpt-test']

    def understand(self, page, model=None):
        self.pages.append(page)
        return {
            'summary': '这是一页港口渡船指南。',
            'key_points': [{'text': '旧桥连接市场和东码头。', 'quote': 'The old bridge connects the harbor market to the eastern pier.'}],
            'terms': [{'term': 'tide table', 'explanation': '潮汐表'}],
            'actions': ['出发前查看潮汐表。'],
            'caveats': ['这是测试提供方返回的结构化结果。'],
        }

    def translate(self, texts, model=None):
        return ['译文' for _ in texts]

    def research_plan(self, page, model=None):
        self.research_pages.append(page)
        return {
            'intent': '核对港口渡船信息',
            'queries': [{'query': 'harbor ferry tide table official', 'purpose': '寻找官方潮汐和渡船信息'}],
            'checks': ['核对发布日期和官方出处'],
        }

    def review_sources(self, page, model=None):
        self.review_pages.append(page)
        return {
            'overall': '搜索页包含一个值得核验的官方候选。',
            'sources': [{'link_index': 0, 'score': 90, 'kind': 'official', 'date': 'unknown',
                         'quality_reason': '结果标题明确指向官方机构。', 'reason': '结果标题和摘要都与渡船信息匹配。',
                         'fit': '核对潮汐表和渡船公告。', 'evidence': '标题包含 Official ferry authority。',
                         'caveat': '仍需打开来源核对原文和更新时间。'},
                        {'link_index': 1, 'score': 65, 'kind': 'unknown', 'date': 'unknown',
                         'quality_reason': '搜索页未提供足够来源信息。', 'reason': '结果可作为独立对照。', 'fit': '核对共同事实。',
                         'evidence': '搜索页列出第二个候选链接。', 'caveat': '仍需核对页面更新时间。'}],
        }

    def compare_sources(self, sources, model=None):
        self.comparison_sources.append(sources)
        if any('tab-one' in source.get('url', '') or 'tab-two' in source.get('url', '') for source in sources):
            return {'summary': '对比了明确选择的标签页。', 'agreements': ['两页都讨论渡船'],
                    'differences': ['出发时间表述不同'], 'gaps': ['需要核对官方时刻表'],
                    'timeline': [{'date': 'unknown', 'event': '两页均提供渡船信息', 'source_indices': [0, 1]}],
                    'source_notes': [{'source_index': 0, 'note': '标签一提供一个时间表述。', 'caveat': ''},
                                     {'source_index': 1, 'note': '标签二提供另一时间表述。', 'caveat': ''}]}
        return {'summary': '两个候选来源可以互相核对。', 'agreements': ['两页均提供可读正文'],
                'differences': [], 'gaps': ['需要进一步核对发布日期'],
                'timeline': [{'date': 'unknown', 'event': '两页均可读取', 'source_indices': [0, 1]}],
                'source_notes': [{'source_index': 0, 'note': '来源一作为主阅读材料。', 'caveat': ''},
                                 {'source_index': 1, 'note': '来源二作为独立对照。', 'caveat': ''}]}

    def answer(self, page, question, selection='', history=None, model=None, mode='answer'):
        self.answers.append({'page': page, 'question': question, 'selection': selection,
                             'history': history or [], 'mode': mode})
        return {'answer': '这是基于页面快照的回答。',
                'claims': [{'text': '旧桥连接市场和东码头。',
                            'quote': 'The old bridge connects the harbor market to the eastern pier.',
                            'confidence': 'high'}],
                'followups': ['还可以核对潮汐表。']}


@unittest.skipUnless(CHROME.is_file(), 'Chrome is not installed')
class AssistantChromeTests(unittest.TestCase):
    def test_sidepanel_reads_current_page_only_after_click(self):
        provider = Provider()
        companion = make_server(provider, port=0)
        fixture = ThreadingHTTPServer(('127.0.0.1', 0), Page)
        servers = [companion, fixture]
        threads = [threading.Thread(target=server.serve_forever, daemon=True) for server in servers]
        for thread in threads:
            thread.start()
        try:
            asyncio.run(self._run(fixture.server_port, companion.server_port, provider))
        finally:
            for server, thread in zip(servers, threads):
                server.shutdown()
                server.server_close()
                thread.join(timeout=3)

    async def _run(self, fixture_port, companion_port, provider):
        with tempfile.TemporaryDirectory(dir=SCRATCH) as directory:
            root = Path(directory)
            extension = root / 'extension'
            shutil.copytree(EXTENSION, extension)
            worker = extension / 'service_worker.js'
            worker.write_text(worker.read_text(encoding='utf-8').replace(
                'http://127.0.0.1:8765', f'http://127.0.0.1:{companion_port}'), encoding='utf-8')
            profile = root / 'profile'
            chrome = subprocess.Popen([
                str(CHROME), '--headless=new', '--no-first-run', '--no-default-browser-check',
                '--disable-background-networking', '--remote-debugging-port=0',
                '--enable-unsafe-extension-debugging', '--window-size=1200,800',
                '--user-data-dir=' + str(profile), f'http://127.0.0.1:{fixture_port}/page',
            ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            try:
                port_file = profile / 'DevToolsActivePort'
                for _ in range(100):
                    if port_file.exists():
                        break
                    await asyncio.sleep(.1)
                self.assertTrue(port_file.exists())
                port = int(port_file.read_text().splitlines()[0])
                version = json.load(urlopen(f'http://127.0.0.1:{port}/json/version', timeout=5))
                self.assertEqual((await cdp(version['webSocketDebuggerUrl'], 'Extensions.loadUnpacked',
                                            {'path': str(extension)}))['id'], EXTENSION_ID)
                page = None
                for _ in range(80):
                    targets = json.load(urlopen(f'http://127.0.0.1:{port}/json/list', timeout=5))
                    page = next((target for target in targets if target['type'] == 'page' and target['url'].endswith('/page')), None)
                    if page and await evaluate(page['webSocketDebuggerUrl'], "!!document.querySelector('#it-root')"):
                        break
                    await asyncio.sleep(.15)
                self.assertIsNotNone(page)
                self.assertEqual(provider.pages, [], 'The passive page must not be read before assistant action')
                tab_one = await cdp(version['webSocketDebuggerUrl'], 'Target.createTarget',
                                    {'url': f'http://127.0.0.1:{fixture_port}/tab-one', 'background': True})
                tab_two = await cdp(version['webSocketDebuggerUrl'], 'Target.createTarget',
                                    {'url': f'http://127.0.0.1:{fixture_port}/tab-two', 'background': True})
                for target_id, heading in ((tab_one['targetId'], 'Tab One'), (tab_two['targetId'], 'Tab Two')):
                    target = None
                    for _ in range(50):
                        targets = json.load(urlopen(f'http://127.0.0.1:{port}/json/list', timeout=5))
                        target = next((item for item in targets if item.get('id') == target_id), None)
                        if target and await evaluate(target['webSocketDebuggerUrl'], f"document.querySelector('h1')?.textContent === '{heading}'"):
                            break
                        await asyncio.sleep(.15)
                    self.assertIsNotNone(target)
                await cdp(version['webSocketDebuggerUrl'], 'Target.activateTarget', {'targetId': page['id']})
                created = await cdp(version['webSocketDebuggerUrl'], 'Target.createTarget',
                                    {'url': f'chrome-extension://{EXTENSION_ID}/sidepanel.html'})
                panel = None
                for _ in range(50):
                    targets = json.load(urlopen(f'http://127.0.0.1:{port}/json/list', timeout=5))
                    panel = next((target for target in targets if target.get('id') == created['targetId']), None)
                    if panel and await evaluate(panel['webSocketDebuggerUrl'], "!!document.querySelector('#understand')"):
                        break
                    await asyncio.sleep(.15)
                self.assertIsNotNone(panel)
                panel_ws = panel['webSocketDebuggerUrl']
                await evaluate(panel_ws, "document.querySelector('#understand').click(); true")
                for _ in range(80):
                    if await evaluate(panel_ws, "document.querySelector('#summary')?.textContent === '这是一页港口渡船指南。'"):
                        break
                    await asyncio.sleep(.15)
                else:
                    self.fail(await evaluate(panel_ws, "document.querySelector('#status')?.textContent"))
                self.assertEqual(len(provider.pages), 1)
                self.assertIn('old bridge', provider.pages[0]['content'])
                self.assertEqual(provider.pages[0]['title'], 'Harbor Guide')
                self.assertEqual(await evaluate(panel_ws, "document.querySelector('#points blockquote')?.textContent"),
                                 'The old bridge connects the harbor market to the eastern pier.')
                self.assertFalse(await evaluate(panel_ws, "document.querySelector('#interaction').hidden"))
                await evaluate(panel_ws, f"(async()=>{{const s=chrome.storage.session||chrome.storage.local; await s.set({{itAssistantImageContext:{{pageUrl:'http://127.0.0.1:{fixture_port}/page',lines:[{{text:'Chart: ferry departures rise after sunrise.'}}],createdAt:Date.now()}}}}); return true}})()")
                for _ in range(40):
                    if await evaluate(panel_ws, "!document.querySelector('#image-understanding').hidden"):
                        break
                    await asyncio.sleep(.15)
                self.assertTrue(await evaluate(panel_ws, "!document.querySelector('#image-understanding').hidden"))
                await evaluate(panel_ws, "document.querySelector('#understand-image').click(); true")
                for _ in range(80):
                    if len(provider.answers) >= 1 and await evaluate(panel_ws, "!document.querySelector('#image-understanding-result').hidden"):
                        break
                    await asyncio.sleep(.15)
                self.assertIn('Chart: ferry departures rise after sunrise.', provider.answers[0]['page']['content'])
                self.assertIn('这是基于页面快照的回答。', await evaluate(panel_ws, "document.querySelector('#image-understanding-result')?.textContent"))
                await evaluate(panel_ws, "document.querySelector('#copy-summary').click(); true")
                self.assertEqual(await evaluate(panel_ws, "document.querySelector('#status')?.textContent"), '已复制到剪贴板。')
                await evaluate(panel_ws, "document.querySelector('#find-keyword').value = 'morning ferry'; document.querySelector('#find-keyword-button').click(); true")
                for _ in range(40):
                    if await evaluate(page['webSocketDebuggerUrl'], "!!document.querySelector('.it-assistant-highlight')"):
                        break
                    await asyncio.sleep(.15)
                self.assertTrue(await evaluate(page['webSocketDebuggerUrl'], "!!document.querySelector('.it-assistant-highlight')"))
                await evaluate(page['webSocketDebuggerUrl'], "const p = document.querySelector('p'); const r = document.createRange(); r.selectNodeContents(p); const s = getSelection(); s.removeAllRanges(); s.addRange(r); true")
                await evaluate(panel_ws, "document.querySelector('#save-page').click(); true")
                for _ in range(40):
                    if await evaluate(panel_ws, "chrome.storage.local.get('itAssistantMemory').then(x => (x.itAssistantMemory || []).length === 1)"):
                        break
                    await asyncio.sleep(.15)
                await evaluate(panel_ws, "document.querySelector('#save-selection').click(); true")
                for _ in range(40):
                    if await evaluate(panel_ws, "chrome.storage.local.get('itAssistantMemory').then(x => (x.itAssistantMemory || []).length === 2)"):
                        break
                    await asyncio.sleep(.15)
                await evaluate(panel_ws, "document.querySelector('#memory').click(); true")
                for _ in range(40):
                    if await evaluate(panel_ws, "document.querySelectorAll('.memory-entry').length === 2"):
                        break
                    await asyncio.sleep(.15)
                await evaluate(panel_ws, "document.querySelector('#memory-search').value = 'morning ferry'; document.querySelector('#memory-search').dispatchEvent(new Event('input')); true")
                for _ in range(40):
                    if await evaluate(panel_ws, "document.querySelectorAll('.memory-entry').length === 1"):
                        break
                    await asyncio.sleep(.15)
                self.assertEqual(await evaluate(panel_ws, "document.querySelectorAll('.memory-entry').length"), 1)
                await evaluate(panel_ws, "window.confirm = () => true; document.querySelector('#clear-memory').click(); true")
                for _ in range(40):
                    if await evaluate(panel_ws, "chrome.storage.local.get('itAssistantMemory').then(x => (x.itAssistantMemory || []).length === 0)"):
                        break
                    await asyncio.sleep(.15)
                self.assertEqual(await evaluate(panel_ws, "document.querySelectorAll('.memory-entry').length"), 0)
                await evaluate(panel_ws, "document.querySelector('#memory').click(); true")
                await evaluate(panel_ws, "document.querySelector('#question').value = '这页最重要的事实是什么？'; document.querySelector('#ask').click(); true")
                for _ in range(80):
                    if await evaluate(panel_ws, "document.querySelector('.message.assistant')?.textContent.includes('这是基于页面快照的回答。')"):
                        break
                    await asyncio.sleep(.15)
                self.assertEqual(len(provider.answers), 2)
                self.assertEqual(provider.answers[1]['page']['content'], provider.pages[0]['content'])
                self.assertEqual(provider.answers[1]['question'], '这页最重要的事实是什么？')
                await evaluate(panel_ws, "document.querySelector('.quote-button').click(); true")
                for _ in range(40):
                    if await evaluate(page['webSocketDebuggerUrl'], "!!document.querySelector('.it-assistant-highlight')"):
                        break
                    await asyncio.sleep(.15)
                highlighted = await evaluate(page['webSocketDebuggerUrl'], "!!document.querySelector('.it-assistant-highlight')")
                self.assertTrue(await evaluate(page['webSocketDebuggerUrl'], "!!document.querySelector('.it-assistant-highlight')"))
                await evaluate(panel_ws, "document.querySelector('#explain-selection').click(); true")
                for _ in range(80):
                    if len(provider.answers) >= 3:
                        break
                    await asyncio.sleep(.15)
                self.assertEqual(len(provider.answers), 3)
                self.assertEqual(provider.answers[2]['mode'], 'explain')
                self.assertIn('old bridge', provider.answers[2]['page']['content'])
                self.assertEqual(provider.answers[2]['page']['content'], provider.answers[2]['selection'])
                self.assertFalse(await evaluate(panel_ws, "document.querySelector('#research').disabled"))
                await evaluate(panel_ws, "document.querySelector('#research').click(); true")
                for _ in range(80):
                    if await evaluate(panel_ws, "!document.querySelector('#research-block').hidden"):
                        break
                    await asyncio.sleep(.15)
                else:
                    self.fail(await evaluate(panel_ws, "document.querySelector('#status')?.textContent"))
                self.assertEqual(len(provider.research_pages), 1)
                self.assertEqual(await evaluate(panel_ws, "document.querySelector('.query-text')?.textContent"),
                                 'harbor ferry tide table official')
                self.assertEqual(await evaluate(panel_ws, "document.querySelector('#checks li')?.textContent"),
                                 '核对发布日期和官方出处')
                await evaluate(panel_ws, "document.querySelector('.search-link').click(); true")
                search_target = None
                for _ in range(30):
                    targets = json.load(urlopen(f'http://127.0.0.1:{port}/json/list', timeout=5))
                    search_target = next((target for target in targets
                                          if target.get('url', '').startswith('https://www.google.com/search?q=')), None)
                    if search_target:
                        break
                    await asyncio.sleep(.15)
                self.assertIsNotNone(search_target)
                await cdp(version['webSocketDebuggerUrl'], 'Target.activateTarget', {'targetId': page['id']})
                await cdp(page['webSocketDebuggerUrl'], 'Page.navigate',
                          {'url': f'http://127.0.0.1:{fixture_port}/search?q=harbor+ferry'})
                for _ in range(80):
                    if await evaluate(page['webSocketDebuggerUrl'], "document.querySelector('h1')?.textContent === 'Search results'"):
                        break
                    await asyncio.sleep(.15)
                await evaluate(panel_ws, "document.querySelector('#refresh').click(); true")
                for _ in range(40):
                    if await evaluate(panel_ws, "!document.querySelector('#review').disabled"):
                        break
                    await asyncio.sleep(.15)
                self.assertTrue(await evaluate(panel_ws, "!document.querySelector('#review').disabled"))
                await evaluate(panel_ws, "document.querySelector('#review').click(); true")
                for _ in range(80):
                    if await evaluate(panel_ws, "!document.querySelector('#review-block').hidden"):
                        break
                    await asyncio.sleep(.15)
                self.assertEqual(len(provider.review_pages), 1)
                self.assertEqual(provider.review_pages[0]['links'][0]['href'], 'https://example.com/')
                self.assertEqual(await evaluate(panel_ws, "document.querySelector('#sources a')?.textContent"),
                                 'Example source one')
                await evaluate(panel_ws, "document.querySelector('#sources .search-link').click(); true")
                for _ in range(40):
                    if await evaluate(panel_ws, "chrome.storage.local.get('itAssistantMemory').then(x => (x.itAssistantMemory || []).some(item => item.kind === 'research'))"):
                        break
                    await asyncio.sleep(.15)
                self.assertTrue(await evaluate(panel_ws, "chrome.storage.local.get('itAssistantMemory').then(x => (x.itAssistantMemory || []).some(item => item.kind === 'research'))"))
                await evaluate(panel_ws, "document.querySelectorAll('.source-check').forEach(node => { node.checked = true; node.dispatchEvent(new Event('change')); }); true")
                self.assertFalse(await evaluate(panel_ws, "document.querySelector('#compare').disabled"))
                await evaluate(panel_ws, "document.querySelector('#compare').click(); true")
                for _ in range(160):
                    if await evaluate(panel_ws, "!document.querySelector('#comparison-block').hidden"):
                        break
                    await asyncio.sleep(.15)
                self.assertEqual(len(provider.comparison_sources), 1)
                self.assertEqual(len(provider.comparison_sources[0]), 2)
                self.assertEqual(await evaluate(panel_ws, "document.querySelector('#comparison-summary')?.textContent"),
                                 '两个候选来源可以互相核对。')
                await evaluate(panel_ws, "document.querySelector('#compare-tabs').click(); true")
                for _ in range(40):
                    if await evaluate(panel_ws, "document.querySelectorAll('.tab-option').length >= 3"):
                        break
                    await asyncio.sleep(.15)
                await evaluate(panel_ws, "document.querySelectorAll('.tab-check').forEach(node => { const text = node.parentElement.textContent; node.checked = text.includes('Tab One') || text.includes('Tab Two'); node.dispatchEvent(new Event('change')); }); true")
                self.assertFalse(await evaluate(panel_ws, "document.querySelector('#compare-selected-tabs').disabled"))
                await evaluate(panel_ws, "document.querySelector('#compare-selected-tabs').click(); true")
                for _ in range(160):
                    if await evaluate(panel_ws, "document.querySelector('#comparison-summary')?.textContent === '对比了明确选择的标签页。'"):
                        break
                    await asyncio.sleep(.15)
                self.assertEqual(len(provider.comparison_sources), 2)
                self.assertEqual({source['url'] for source in provider.comparison_sources[-1]},
                                 {f'http://127.0.0.1:{fixture_port}/tab-one', f'http://127.0.0.1:{fixture_port}/tab-two'})
                self.assertNotIn('example.com', str(await evaluate(panel_ws, "chrome.tabs.query({}).then(t => t.map(x => x.url))")))
            finally:
                chrome.terminate()
                try:
                    chrome.wait(timeout=7)
                except subprocess.TimeoutExpired:
                    chrome.kill()
                    chrome.wait(timeout=7)


if __name__ == '__main__':
    unittest.main()

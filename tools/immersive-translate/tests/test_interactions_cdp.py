"""Long-page UX regression in isolated Chrome, never the daily profile."""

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

from test_extension_cdp import CHROME, EXTENSION, SCRATCH, cdp, evaluate
from local_translate.server import EXTENSION_ID, make_server


class LongPage(BaseHTTPRequestHandler):
    def log_message(self, *_args):
        pass

    def do_GET(self):
        paragraphs = ''.join(
            f'<p id="section-{number}">Section {1 if number == 2 else number}. The harbor is quiet and the old bridge leads to a small market square.</p>'
            for number in range(1, 21)
        )
        data = ('<!doctype html><html lang="en"><meta charset="utf-8">'
                '<style>body{font:18px/1.6 system-ui;max-width:700px;margin:25px auto}'
                'p{padding:18px 0;margin:80px 0}nav,pre{background:#eee}</style>'
                '<nav>Do not translate navigation</nav><main><h1>English travel story</h1>'
                + paragraphs + '</main><pre>code should stay unchanged</pre></html>').encode()
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)


class CachePage(LongPage):
    def do_GET(self):
        data = ('<!doctype html><html lang="en"><meta charset="utf-8">'
                '<main><h1>Cached article</h1><p>The same paragraph should be instant on reload.</p></main>'
                '</html>').encode()
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)


class NewsPage(LongPage):
    def do_GET(self):
        data = ('<!doctype html><html lang="en"><meta charset="utf-8">'
                '<style>body{font:18px/1.5 system-ui;margin:20px;max-width:680px;'
                'background:#101010;color:#cbb98c}a{color:#efd791}'
                '.newsListItem{padding:8px;border:1px solid #999}'
                '.content{font-size:17px;color:#b9a27d}.date{font-size:12px}</style>'
                '<nav>Home Game Forum Events Trade Shop</nav>'
                '<div class="newsList"><h1>News</h1><div class="newsListItem">'
                '<h2 class="title"><a href="/forum/view-thread/4015561">'
                'Path of Exile: Covens of Umbra - What We’re Working On</a></h2>'
                '<div class="date">Nov 16, 2026, 7:32:51 AM</div>'
                '<div class="content">Over the weekend, we released '
                '<a href="/covens">Path of Exile: Covens of Umbra</a>. '
                'The launch went well, and we’re glad to see so many Exiles joining us for '
                'the newest expansion. While we’re still monitoring feedback, we’d like '
                'to outline some of the things we’re currently working on. '
                '<a href="/forum/view-thread/4015561">Read More.</a> '
                '<a href="javascript:window.__shouldNotRun=true">Never execute this</a></div>'
                '</div></div><pre>do not translate code</pre></html>').encode('utf-8')
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)


class CoveragePage(LongPage):
    def do_GET(self):
        data = ('<!doctype html><html lang="en"><meta charset="utf-8">'
                '<style>body{font:16px/1.4 system-ui;max-width:700px}</style>'
                '<nav><a id="nav" href="/game">Game guide</a><button id="shop">Buy</button></nav>'
                '<main><h2>News heading</h2><div class="content">'
                'The latest major update has arrived with new challenges and many rewards.'
                '<a href="/news">Read More.</a></div>'
                '<a id="archive" href="/archive">Browse News Archive</a></main>'
                '<aside><h2>Livestreams</h2><div class="stream">'
                '<a id="stream" href="/stream">RF Chief Big Boom Expedition Build</a>'
                '<span class="username">Pohx</span></div>'
                '<div id="deadline">Ends in 21 hours</div>'
                '<div id="deal-card" style="position:relative;height:70px">'
                '<div id="deal-description" style="position:absolute;top:12px">'
                'A special item discounted to 60 points</div></div>'
                '<div id="fixed-deal" style="position:relative;height:140px;width:277px">'
                '<div style="position:relative;height:110px"><a id="fixed-title" '
                'style="position:relative;display:block;top:12px;left:12px" href="/item">'
                'Premium Quad Stash Tab</a><div id="fixed-description" style="position:relative;top:42px">'
                'Second product details are discounted</div></div></div>'
                '<div id="next-deal" style="height:80px">Next product card</div></aside>'
                '<pre>Do not translate this protected code</pre>'
                '<input value="Do not translate editable input"></html>').encode('utf-8')
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)

class RepeatedPage(LongPage):
    def do_GET(self):
        repeated = ''.join('<p>Repeated visible message for in-flight deduplication.</p>' for _ in range(6))
        unique = ''.join(f'<p>Unique visible message number {i} for batching.</p>' for i in range(10))
        data = ('<!doctype html><meta charset="utf-8"><style>p{margin:2px;font:14px system-ui}</style>' + repeated + unique).encode('utf-8')
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)

class MainFirstPage(LongPage):
    def do_GET(self):
        data = ('<!doctype html><meta charset="utf-8">'
                '<style>body{font:16px system-ui}aside{position:absolute;top:0;left:0;width:400px}'
                'main{padding-top:280px}</style>'
                '<aside><h2>Sidebar recommendations</h2><p>Sidebar text that should not outrank the article.</p></aside>'
                '<main><article><h1>Main article title with important current information</h1>'
                '<p id="main-copy">Main article body explains the current announcement and its important details.</p>'
                '<p>More main article text continues below the announcement.</p></article></main>').encode()
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)

class ForumPage(LongPage):
    def do_GET(self):
        data = ('<!doctype html><meta charset="utf-8"><style>body{font:16px system-ui;max-width:760px;margin:20px auto}'
                '.box-content{background:#111;color:#cbb98c;padding:20px}</style>'
                '<div class="content"><div class="lbox-container"><div class="box-content m-pad">'
                '<h1>Live Updates</h1><br><br>'
                'The Path of Exile 1: <a href="/covens">Covens of Umbra</a> expansion has launched. '
                'This important announcement contains the latest deployment information.'
                '<br><br><hr><br><h3>Day 1</h3><br>'
                '<strong>Nov 14</strong> - The league is now live and the team is monitoring feedback.'
                '<br><br></div></div></div>').encode()
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(data)))
        self.end_headers()
        self.wfile.write(data)

class QuickProvider:
    def __init__(self, delay_first=False, models=None, drop_markers=False, block_all=False, label_model=False):
        self.calls = []
        self.model_args = []
        self.available_models = models or ['gpt-test']
        self.drop_markers = drop_markers
        self.delay_first = delay_first
        self.block_all = block_all
        self.label_model = label_model
        self.lock = threading.Lock()
        self.active = 0
        self.max_active = 0
        self.started = threading.Event()
        self.release = threading.Event()

    def status(self):
        return {'signed_in': True, 'account': 'test@example.invalid'}

    def models(self):
        return self.available_models

    def translate(self, texts, model=None):
        with self.lock:
            self.calls.append(list(texts))
            self.model_args.append(model)
            call_number = len(self.calls)
            self.active += 1
            self.max_active = max(self.max_active, self.active)
        try:
            if self.block_all or (self.delay_first and call_number == 1):
                self.started.set()
                self.release.wait(timeout=8)
            prefix = ('新模型 ' if model == 'gpt-test-updated' else '旧模型 ') if self.label_model else '译文 '
            return [prefix + (text.replace('[[[IT_LINK_0]]]', '').replace('[[[/IT_LINK_0]]]', '')
                             if self.drop_markers else text) for text in texts]
        finally:
            with self.lock:
                self.active -= 1


class LongPageChromeTests(unittest.TestCase):
    def test_float_shortcut_scroll_dynamic_and_original_restore(self):
        self.run_case(delay_first=False)

    def test_switching_off_during_inference_discards_stale_translation(self):
        self.run_case(delay_first=True)

    def test_dynamic_original_change_replaces_stale_translation(self):
        self.run_case(delay_first=False, change_original=True)

    def test_model_change_discards_stale_inflight_response(self):
        self.run_case(delay_first=True, change_model=True)

    def test_old_implicit_model_uses_fast_default_and_explicit_choice_is_respected(self):
        self.run_case(delay_first=True, fast_default=True)

    def test_ctrl_a_can_be_disabled_without_losing_alt_a(self):
        self.run_case(delay_first=False, check_shortcuts=True)

    def test_existing_open_tab_receives_floating_button_after_extension_update(self):
        self.run_case(delay_first=False, existing_tab=True)

    def test_site_dom_cleanup_does_not_permanently_remove_floating_button(self):
        self.run_case(delay_first=False, remove_float=True)

    def test_path_of_exile_news_excerpt_inside_prose_div_is_translated(self):
        self.run_case(delay_first=False, news_excerpt=True)

    def test_link_marker_damage_keeps_safe_fallback_links(self):
        self.run_case(delay_first=False, news_excerpt=True, drop_markers=True)

    def test_smart_and_full_page_coverage_preserves_original_links(self):
        self.run_case(delay_first=False, coverage=True)

    def test_relative_offset_in_fixed_card_does_not_overlap_original(self):
        self.run_case(delay_first=False, coverage=True, positioned_cards=True)

    def test_current_viewport_is_prioritized_before_prefetch(self):
        self.run_case(delay_first=False, priority=True)

    def test_bounded_parallel_batches_discard_results_after_disable(self):
        self.run_case(delay_first=False, concurrent=True)

    def test_parallel_old_model_results_are_discarded_after_model_change(self):
        self.run_case(delay_first=False, concurrent=True, concurrent_model=True)

    def test_main_article_is_requested_before_sidebar_text(self):
        self.run_case(delay_first=False, main_first=True)

    def test_nested_forum_box_content_translates_text_runs_and_links(self):
        self.run_case(delay_first=False, forum_content=True)

    def test_same_origin_new_pages_start_disabled_until_user_enables_it(self):
        self.run_case(delay_first=False, navigation=True)

    def test_translation_cache_survives_reload_for_a_short_time(self):
        self.run_case(delay_first=False, cache_reload=True)

    def run_case(self, delay_first, change_original=False, change_model=False,
                 check_shortcuts=False, existing_tab=False, remove_float=False,
                 fast_default=False, news_excerpt=False, coverage=False, navigation=False, drop_markers=False,
                 positioned_cards=False, priority=False, concurrent=False, concurrent_model=False, main_first=False,
                 forum_content=False, cache_reload=False):
        provider = QuickProvider(delay_first, ['gpt-6.1-sol', 'gpt-6.1-terra'] if fast_default else None, drop_markers,
                                 block_all=concurrent, label_model=concurrent_model)
        companion = make_server(provider, port=0)
        page_type = CachePage if cache_reload else ForumPage if forum_content else MainFirstPage if main_first else RepeatedPage if concurrent else CoveragePage if coverage else NewsPage if news_excerpt else LongPage
        fixture = ThreadingHTTPServer(('127.0.0.1', 0), page_type)
        servers = (companion, fixture)
        threads = [threading.Thread(target=s.serve_forever, daemon=True) for s in servers]
        for thread in threads:
            thread.start()
        try:
            asyncio.run(self._verify(companion.server_port, fixture.server_port, provider,
                                     delay_first, change_original, change_model, check_shortcuts,
                                     existing_tab, remove_float, fast_default, news_excerpt, coverage, navigation, positioned_cards, priority, concurrent, concurrent_model, main_first, forum_content, cache_reload))
        finally:
            provider.release.set()
            for server, thread in zip(servers, threads):
                server.shutdown()
                server.server_close()
                thread.join(timeout=3)

    async def _verify(self, companion_port, fixture_port, provider, delay_first, change_original,
                      change_model, check_shortcuts, existing_tab, remove_float, fast_default,
                      news_excerpt, coverage, navigation, positioned_cards, priority, concurrent, concurrent_model, main_first, forum_content, cache_reload):
        with tempfile.TemporaryDirectory(dir=SCRATCH) as directory:
            root = Path(directory)
            ext = root / 'extension'
            shutil.copytree(EXTENSION, ext)
            worker = ext / 'service_worker.js'
            code = worker.read_text(encoding='utf-8')
            self.assertIn('http://127.0.0.1:8765', code)
            worker.write_text(code.replace('http://127.0.0.1:8765', f'http://127.0.0.1:{companion_port}'), encoding='utf-8')
            profile = root / 'chrome-profile'
            chrome = subprocess.Popen([
                str(CHROME), '--headless=new', '--no-first-run', '--no-default-browser-check',
                '--disable-background-networking', '--remote-debugging-port=0',
                '--user-data-dir=' + str(profile), '--enable-unsafe-extension-debugging',
                f'http://127.0.0.1:{fixture_port}/article',
            ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            try:
                port_file = profile / 'DevToolsActivePort'
                for _ in range(100):
                    if port_file.exists():
                        break
                    await asyncio.sleep(.1)
                self.assertTrue(port_file.exists())
                devtools_port = int(port_file.read_text().splitlines()[0])
                version = json.load(urlopen(f'http://127.0.0.1:{devtools_port}/json/version', timeout=5))
                if existing_tab:
                    targets = json.load(urlopen(f'http://127.0.0.1:{devtools_port}/json/list', timeout=5))
                    page_before = next(t for t in targets if t['type'] == 'page' and t['url'].endswith('/article'))
                    for _ in range(50):
                        if await evaluate(page_before['webSocketDebuggerUrl'],
                                          "!!document.querySelector('main p')"):
                            break
                        await asyncio.sleep(.2)
                    self.assertTrue(await evaluate(page_before['webSocketDebuggerUrl'],
                                                   "!!document.querySelector('main p')"))
                installed = await cdp(version['webSocketDebuggerUrl'], 'Extensions.loadUnpacked', {'path': str(ext)})
                self.assertEqual(installed['id'], EXTENSION_ID)
                for _ in range(30):
                    targets = json.load(urlopen(f'http://127.0.0.1:{devtools_port}/json/list', timeout=5))
                    if any(t['type'] == 'service_worker' and t['url'].startswith(f'chrome-extension://{EXTENSION_ID}/')
                           for t in targets):
                        break
                    await asyncio.sleep(.1)
                if not existing_tab:
                    await cdp(next(t['webSocketDebuggerUrl'] for t in targets
                                   if t['type'] == 'page' and t['url'].endswith('/article')),
                              'Page.reload', {'ignoreCache': True})
                target = None
                for _ in range(50):
                    targets = json.load(urlopen(f'http://127.0.0.1:{devtools_port}/json/list', timeout=5))
                    target = next((t for t in targets if t['type'] == 'page' and t['url'].endswith('/article')), None)
                    if target:
                        state = await evaluate(target['webSocketDebuggerUrl'],
                            "({float:!!document.querySelector('#it-root')?.shadowRoot?.querySelector('#it-floating'),"
                            "pressed:document.querySelector('#it-root')?.shadowRoot?.querySelector('#it-floating')?.getAttribute('aria-pressed')})")
                        if state and state.get('float'):
                            break
                    await asyncio.sleep(.2)
                else:
                    self.fail('Resident floating control did not appear automatically')
                page = target['webSocketDebuggerUrl']
                self.assertEqual(state['pressed'], 'false')
                self.assertEqual(provider.calls, [], 'Passive floating control must not send page text')
                if existing_tab:
                    return
                if remove_float:
                    await evaluate(page, "document.querySelector('#it-root').remove()")
                    await self._until(page, "!!document.querySelector('#it-root')?.shadowRoot?.querySelector('#it-floating')")
                    return
                if fast_default:
                    worker = next(t for t in targets if t['type'] == 'service_worker'
                                  and t['url'].startswith(f'chrome-extension://{EXTENSION_ID}/'))
                    await evaluate(worker['webSocketDebuggerUrl'],
                                   "chrome.storage.local.set({model:'gpt-6.1-sol'}).then(()=>true)")
                if priority:
                    await evaluate(page, "document.querySelector('#section-12').scrollIntoView({block:'center'});true")
                    await asyncio.sleep(.3)
                    actual_visible = await evaluate(page, """[...document.querySelectorAll('main p')].filter(e=>{
                      const r=e.getBoundingClientRect();return r.bottom>0&&r.top<innerHeight;}).map(e=>e.textContent.trim())""")
                await evaluate(page, "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').click()")
                if concurrent:
                    for _ in range(40):
                        if len(provider.calls) >= 2: break
                        await asyncio.sleep(.1)
                    self.assertGreaterEqual(len(provider.calls), 2, 'A second batch should start before the first completes')
                    await asyncio.sleep(.35)
                    self.assertEqual(provider.max_active, 2, 'Concurrent translation requests must be bounded')
                    self.assertEqual(len(provider.calls), 2, 'A third batch must wait for an open slot')
                    self.assertFalse(set(provider.calls[0]) & set(provider.calls[1]), 'Duplicate texts must share in-flight work')
                    loading_state = await evaluate(page, """(() => [...document.querySelectorAll('.it-loading')].map(n=>({
                      text:n.previousElementSibling?.textContent?.trim(),spinner:!!n.querySelector('.it-loading-spinner'),
                      spinnerAnimation:n.querySelector('.it-loading-spinner')&&getComputedStyle(n.querySelector('.it-loading-spinner')).animationName,
                      visible:!n.hidden&&n.getBoundingClientRect().height>0})))()""")
                    self.assertTrue(loading_state, 'Pending source rows should each have a loading indicator')
                    self.assertTrue(all(row['spinner'] and row['spinnerAnimation'] != 'none' and row['visible']
                                        for row in loading_state), str(loading_state))
                    screenshot = await cdp(page, 'Page.captureScreenshot', {'format': 'png'})
                    (SCRATCH / 'immersive-translation-loading-spinner.png').write_bytes(
                        base64.b64decode(screenshot['data']))
                    if concurrent_model:
                        worker = next(t for t in targets if t['type'] == 'service_worker'
                                      and t['url'].startswith(f'chrome-extension://{EXTENSION_ID}/'))
                        await evaluate(worker['webSocketDebuggerUrl'],
                                       "chrome.storage.local.set({model:'gpt-test-updated'}).then(()=>true)")
                        await asyncio.sleep(.25)
                        provider.release.set()
                        for _ in range(60):
                            if 'gpt-test-updated' in provider.model_args and await evaluate(page,
                                    "[...document.querySelectorAll('.it-translation:not([hidden])')].some(n=>n.textContent.includes('新模型'))"):
                                break
                            await asyncio.sleep(.1)
                        else:
                            self.fail('No response from new model rendered after old requests completed')
                        self.assertFalse(await evaluate(page,
                            "[...document.querySelectorAll('.it-translation:not([hidden])')].some(n=>n.textContent.includes('旧模型'))"),
                            'Old parallel responses must not render after model change')
                        return
                    await evaluate(page, "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').click()")
                    provider.release.set()
                    await asyncio.sleep(.8)
                    self.assertEqual(await evaluate(page, "document.querySelectorAll('.it-translation:not([hidden])').length"), 0,
                                     'Late parallel responses must not re-enable translations')
                    return
                if main_first:
                    for _ in range(50):
                        if provider.calls: break
                        await asyncio.sleep(.1)
                    self.assertTrue(provider.calls, 'No translation request was sent')
                    self.assertIn('Main article', provider.calls[0][0],
                                  f'Main article should precede higher-on-page sidebar text: {provider.calls[0]}')
                    return
                if forum_content:
                    await self._until(page, "!!document.querySelector('.box-content h1 + .it-translation')")
                    await self._until(page, "[...document.querySelectorAll('[data-it-source-segment]')].some(e=>e.textContent.includes('important announcement') && e.nextElementSibling?.classList.contains('it-translation'))")
                    state = await evaluate(page, """(() => {const source=[...document.querySelectorAll('[data-it-source-segment]')].find(e=>e.textContent.includes('important announcement'));
                      return {source:source?.textContent,translation:source?.nextElementSibling?.textContent,
                        href:source?.querySelector('a')?.getAttribute('href'),calls:document.querySelectorAll('.it-translation').length};})()""")
                    self.assertIn('important announcement', state['source'])
                    self.assertIn('important announcement', state['translation'])
                    self.assertEqual(state['href'], '/covens')
                    self.assertGreaterEqual(state['calls'], 2)
                    return
                if cache_reload:
                    await self._until(page, "!!document.querySelector('.it-translation:not([hidden])')")
                    initial_calls = len(provider.calls)
                    await asyncio.sleep(.5)
                    await cdp(page, 'Page.reload', {'ignoreCache': True})
                    await self._until(page, "document.querySelector('#it-root')?.shadowRoot?.querySelector('#it-floating')?.getAttribute('aria-pressed') === 'false' && !document.querySelector('.it-translation')")
                    started = asyncio.get_running_loop().time()
                    await evaluate(page, "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').click()")
                    await self._until(page, "!!document.querySelector('.it-translation:not([hidden])')")
                    elapsed = asyncio.get_running_loop().time() - started
                    self.assertEqual(len(provider.calls), initial_calls, 'A recent translation should be served from persistent cache')
                    self.assertLess(elapsed, 1.0, f'Cached translation was not immediate: {elapsed:.3f}s')
                    return
                if priority:
                    for _ in range(50):
                        if provider.calls: break
                        await asyncio.sleep(.1)
                    self.assertTrue(provider.calls, 'No translation request was sent')
                    self.assertIn(provider.calls[0][0], actual_visible,
                                  f'The first requested paragraph should be on screen: {provider.calls[0]} vs {actual_visible}')
                    return
                if navigation:
                    await self._until(page, "!!document.querySelector('.it-translation')")
                    worker = next(t for t in targets if t['type'] == 'service_worker'
                                  and t['url'].startswith(f'chrome-extension://{EXTENSION_ID}/'))
                    await evaluate(worker['webSocketDebuggerUrl'],
                        "chrome.tabs.query({active:true,currentWindow:true}).then(t=>chrome.tabs.sendMessage(t[0].id,{type:'PAGE_SCOPE',scope:'all'})).then(()=>true)")
                    await cdp(page, 'Page.navigate', {'url': f'http://127.0.0.1:{fixture_port}/next'})
                    for _ in range(50):
                        state = await evaluate(page, "({path:location.pathname,pressed:document.querySelector('#it-root')?.shadowRoot?.querySelector('#it-floating')?.getAttribute('aria-pressed'), translated:!!document.querySelector('.it-translation')})")
                        if state.get('path') == '/next' and state.get('pressed') == 'false' and not state.get('translated'):
                            break
                        await asyncio.sleep(.2)
                    else:
                        self.fail(f'New page was not reset to the passive floating control: {state}')
                    scope = await evaluate(worker['webSocketDebuggerUrl'],
                        "chrome.tabs.query({active:true,currentWindow:true}).then(t=>chrome.tabs.sendMessage(t[0].id,{type:'PAGE_STATE'})).then(s=>s.scope)")
                    self.assertEqual(scope, 'all', 'Site translation scope should persist on navigation')
                    new_tab = await cdp(version['webSocketDebuggerUrl'], 'Target.createTarget', {'url': f'http://127.0.0.1:{fixture_port}/newtab'})
                    for _ in range(50):
                        targets = json.load(urlopen(f'http://127.0.0.1:{devtools_port}/json/list', timeout=5))
                        sibling = next((t for t in targets if t['id'] == new_tab['targetId']), None)
                        if sibling and await evaluate(sibling['webSocketDebuggerUrl'],
                            "document.querySelector('#it-root')?.shadowRoot?.querySelector('#it-floating')?.getAttribute('aria-pressed') === 'false' && !document.querySelector('.it-translation')"):
                            break
                        await asyncio.sleep(.2)
                    else:
                        self.fail('A newly opened same-origin tab did not start in the passive state')
                    other = await cdp(version['webSocketDebuggerUrl'], 'Target.createTarget', {'url': f'http://localhost:{fixture_port}/other'})
                    for _ in range(40):
                        targets = json.load(urlopen(f'http://127.0.0.1:{devtools_port}/json/list', timeout=5))
                        other_page = next((t for t in targets if t['id'] == other['targetId']), None)
                        if other_page and await evaluate(other_page['webSocketDebuggerUrl'], "!!document.querySelector('#it-root')"):
                            break
                        await asyncio.sleep(.2)
                    else:
                        self.fail('Unrelated origin did not attach')
                    self.assertEqual(await evaluate(other_page['webSocketDebuggerUrl'], "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').getAttribute('aria-pressed')"), 'false')
                    return
                if coverage:
                    if positioned_cards:
                        await self._until(page, "[...document.querySelectorAll('.it-translation a')].some(a=>a.getAttribute('href')==='/item')")
                        await self._until(page, "[...document.querySelectorAll('.it-translation')].some(t=>t.textContent.includes('Second product details'))")
                        boxes = await evaluate(page, """(() => {let s=document.querySelector('#fixed-title'),
                          t=[...document.querySelectorAll('.it-translation a')].find(a=>a.getAttribute('href')==='/item');
                          return {source:s.getBoundingClientRect().toJSON(), translation:t.getBoundingClientRect().toJSON(),
                          next:document.querySelector('#next-deal').getBoundingClientRect().toJSON()};})()""")
                        s,t,n = boxes['source'],boxes['translation'],boxes['next']
                        self.assertTrue(t['top'] >= s['bottom'] or t['bottom'] <= s['top'] or
                                        t['left'] >= s['right'] or t['right'] <= s['left'], str(boxes))
                        self.assertLessEqual(t['bottom'], n['top'], str(boxes))
                        order = await evaluate(page, """(() => {let n=document.querySelector('#fixed-deal').nextElementSibling,a=[];
                          while(n?.classList.contains('it-translation')){a.push(n.textContent);n=n.nextElementSibling} return a;})()""")
                        self.assertGreaterEqual(len(order), 2, str(order))
                        self.assertIn('Premium Quad', order[0])
                        self.assertIn('Second product details', order[1])
                        return
                    for _ in range(35):
                        ready = await evaluate(page,
                            "['archive','stream'].every(id=>document.querySelector('#'+id+' + .it-translation'))")
                        if ready:
                            break
                        await asyncio.sleep(.2)
                    else:
                        self.fail('Smart mode skipped an independent link or sidebar stream title')
                    self.assertFalse(await evaluate(page, "!!document.querySelector('#nav + .it-translation')"))
                    await self._until(page, "!!document.querySelector('#deal-card + .it-translation')")
                    self.assertTrue(await evaluate(page,
                        "document.querySelector('#deal-card + .it-translation').getBoundingClientRect().top >= "
                        "document.querySelector('#deal-card').getBoundingClientRect().bottom - 1"),
                        'Positioned sidebar text must not place the translation over its card')
                    self.assertFalse(any('Pohx' in text for call in provider.calls for text in call))
                    self.assertFalse(any('Read More.' == text for call in provider.calls for text in call),
                                     'Inline links in translated paragraphs must not be translated twice')
                    popup_target = await cdp(version['webSocketDebuggerUrl'], 'Target.createTarget',
                                              {'url': f'chrome-extension://{EXTENSION_ID}/popup.html'})
                    for _ in range(30):
                        targets = json.load(urlopen(f'http://127.0.0.1:{devtools_port}/json/list', timeout=5))
                        popup = next((t for t in targets if t['id'] == popup_target['targetId']), None)
                        if popup and await evaluate(popup['webSocketDebuggerUrl'],
                                "!!document.querySelector('#scope') && !document.querySelector('#model').disabled"):
                            break
                        await asyncio.sleep(.1)
                    else:
                        self.fail('Popup must expose a visible scope selector')
                    await cdp(version['webSocketDebuggerUrl'], 'Target.activateTarget', {'targetId': target['id']})
                    await evaluate(popup['webSocketDebuggerUrl'],
                                   "(() => {const s=document.querySelector('#scope');s.value='all';s.dispatchEvent(new Event('change'));return true})()")
                    await self._until(page, "!!document.querySelector('#nav + .it-translation')")
                    await cdp(version['webSocketDebuggerUrl'], 'Target.closeTarget', {'targetId': popup['id']})
                    await cdp(version['webSocketDebuggerUrl'], 'Target.activateTarget', {'targetId': target['id']})
                    await self._until(page, "!!document.querySelector('#nav + .it-translation') && !!document.querySelector('#deadline + .it-translation') && !!document.querySelector('#shop + .it-translation')")
                    self.assertEqual(await evaluate(page, "document.querySelector('#archive').getAttribute('href')"), '/archive')
                    self.assertEqual(await evaluate(page, "document.querySelector('#archive + .it-translation a')?.getAttribute('href')"), '/archive')
                    self.assertFalse(any('protected code' in text or 'editable input' in text for call in provider.calls for text in call))
                    await asyncio.sleep(.3)
                    await evaluate(page, "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').click()")
                    self.assertTrue(await evaluate(page,
                        "getComputedStyle(document.querySelector('#archive + .it-translation')).display === 'none'"),
                        'Turning translation off must visually hide inline link translations')
                    return
                if news_excerpt:
                    for _ in range(25):
                        if await evaluate(page,
                            "document.querySelector('.newsListItem .content + .it-translation')?.textContent"
                            ".includes('Over the weekend')"):
                            break
                        await asyncio.sleep(.2)
                    else:
                        self.fail('Visible news excerpt was skipped despite being selectable HTML text')
                    state = await evaluate(page,
                        "({title:!!document.querySelector('.title + .it-translation'),"
                        "date:!!document.querySelector('.date + .it-translation'),"
                        "wrapper:!!document.querySelector('.newsListItem + .it-translation'),"
                        "original:document.querySelector('.content').textContent,"
                        "link:document.querySelector('.content a').getAttribute('href')})")
                    self.assertTrue(state['title'])
                    self.assertFalse(state['date'])
                    self.assertFalse(state['wrapper'])
                    self.assertIn('Over the weekend', state['original'])
                    self.assertEqual(state['link'], '/covens')
                    self.assertEqual(sum('Over the weekend' in text for call in provider.calls for text in call), 1)
                    translated_links = await evaluate(page,
                        "[...document.querySelectorAll('.newsListItem .content + .it-translation a')]"
                        ".map(a => ({href:a.getAttribute('href'),text:a.textContent}))")
                    self.assertEqual([link['href'] for link in translated_links],
                                     ['/covens', '/forum/view-thread/4015561'],
                                     'Translated inline link phrases must remain clickable')
                    self.assertTrue(all(link['text'].strip() for link in translated_links))
                    self.assertFalse(await evaluate(page, "!!document.querySelector('.it-translation a[href^=\"javascript:\"]')"))
                    self.assertFalse(await evaluate(page, "!!window.__shouldNotRun"))
                    contrast = await evaluate(page,
                        "(() => {const original=document.querySelector('.newsListItem .content');"
                        "const translated=original.nextElementSibling;return {"
                        "original:getComputedStyle(original).color,"
                        "translated:getComputedStyle(translated).color,"
                        "opacity:parseFloat(getComputedStyle(translated).opacity)}})()")
                    self.assertEqual(contrast['translated'], contrast['original'],
                                     'Subtitle should inherit this dark page’s readable text color')
                    self.assertGreaterEqual(contrast['opacity'], .8)
                    screenshot = await cdp(page, 'Page.captureScreenshot', {'format': 'png'})
                    (SCRATCH / 'immersive-translate-news-evidence.png').write_bytes(
                        base64.b64decode(screenshot['data']))
                    return
                if delay_first:
                    for _ in range(50):
                        if provider.started.is_set():
                            break
                        await asyncio.sleep(.1)
                    self.assertTrue(provider.started.is_set())
                    await asyncio.sleep(.35)
                    if change_model or fast_default:
                        worker = next(t for t in targets if t['type'] == 'service_worker'
                                      and t['url'].startswith(f'chrome-extension://{EXTENSION_ID}/'))
                        if fast_default:
                            self.assertIsNone(provider.model_args[0],
                                              'Old implicit sol choice must use the faster provider default')
                            await cdp(version['webSocketDebuggerUrl'], 'Target.createTarget',
                                      {'url': f'chrome-extension://{EXTENSION_ID}/popup.html'})
                            popup = None
                            for _ in range(30):
                                popup = next((target for target in json.load(urlopen(
                                    f'http://127.0.0.1:{devtools_port}/json/list', timeout=5))
                                    if target['url'] == f'chrome-extension://{EXTENSION_ID}/popup.html'), None)
                                if popup and await evaluate(popup['webSocketDebuggerUrl'],
                                                            "document.querySelector('#model')?.value === 'gpt-6.1-terra'"):
                                    break
                                await asyncio.sleep(.1)
                            else:
                                self.fail('Popup must show the effective fast model, not the legacy saved default')
                            await evaluate(popup['webSocketDebuggerUrl'],
                                           "(() => {const select=document.querySelector('#model');"
                                           "select.value='gpt-6.1-sol';select.dispatchEvent(new Event('change'));return true})()")
                            await self._until(popup['webSocketDebuggerUrl'],
                                "chrome.storage.local.get('modelExplicit').then(result => result.modelExplicit === true)")
                            await cdp(version['webSocketDebuggerUrl'], 'Target.closeTarget',
                                      {'targetId': popup['id']})
                            await cdp(version['webSocketDebuggerUrl'], 'Target.activateTarget',
                                      {'targetId': target['id']})
                        else:
                            await evaluate(worker['webSocketDebuggerUrl'],
                                           "chrome.storage.local.set({model:'gpt-test-updated'}).then(()=>true)")
                    else:
                        await evaluate(page, "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').click()")
                        count_after_disable = await evaluate(page, "document.querySelectorAll('.it-translation').length")
                    provider.release.set()
                    if change_model or fast_default:
                        expected_model = 'gpt-6.1-sol' if fast_default else 'gpt-test-updated'
                        for _ in range(50):
                            if expected_model in provider.model_args:
                                break
                            await asyncio.sleep(.1)
                        diag = await evaluate(page,
                            "({translations:document.querySelectorAll('.it-translation').length,"
                            "loading:document.querySelectorAll('.it-loading').length,"
                            "mode:document.querySelector('#it-root')?.shadowRoot?.querySelector('button')?.getAttribute('aria-pressed')})")
                        self.assertIn(expected_model, provider.model_args,
                            f'Changing model during inference must request fresh translations: {diag}')
                        await self._until(page, "document.querySelectorAll('.it-translation:not([hidden])').length >= 1")
                        return
                    await asyncio.sleep(.6)
                    self.assertEqual(await evaluate(page, "document.querySelectorAll('.it-translation:not([hidden])').length"), 0,
                                     'Disabling translation must hide results already completed')
                    self.assertEqual(await evaluate(page, "document.querySelectorAll('.it-translation').length"), count_after_disable,
                                     'A response from the cancelled mode leaked into the page')
                    return
                await self._until(page, "document.querySelectorAll('.it-translation:not([hidden])').length >= 1")
                await self._until(page, "!!document.querySelector('#section-2 + .it-translation')")
                self.assertEqual(sum(text.startswith('Section 1.') for call in provider.calls for text in call), 1,
                                 'Identical nearby paragraphs must be sent to the model only once')
                if check_shortcuts:
                    worker = next(t for t in targets if t['type'] == 'service_worker'
                                  and t['url'].startswith(f'chrome-extension://{EXTENSION_ID}/'))
                    await evaluate(worker['webSocketDebuggerUrl'],
                                   'chrome.storage.local.set({ctrlAEnabled:false}).then(()=>true)')
                    await asyncio.sleep(.2)
                    for kind in ('rawKeyDown', 'keyUp'):
                        await cdp(page, 'Input.dispatchKeyEvent', {
                            'type': kind, 'key': 'a', 'code': 'KeyA', 'modifiers': 2,
                            'windowsVirtualKeyCode': 65, 'nativeVirtualKeyCode': 65,
                        })
                    self.assertEqual(await evaluate(page,
                        "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').getAttribute('aria-pressed')"),
                        'true', 'Disabled Ctrl+A must not toggle translation')
                    for kind in ('rawKeyDown', 'keyUp'):
                        await cdp(page, 'Input.dispatchKeyEvent', {
                            'type': kind, 'key': 'a', 'code': 'KeyA', 'modifiers': 1,
                            'windowsVirtualKeyCode': 65, 'nativeVirtualKeyCode': 65,
                        })
                    await self._until(page,
                        "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').getAttribute('aria-pressed')==='false'")
                    return
                if change_original:
                    await evaluate(page, "document.querySelector('#section-1').textContent="
                        "'Section 1 changed. The harbor is closed for repairs today.'")
                    await self._until(page, "document.querySelector('#section-1 + .it-translation')?.textContent"
                        ".includes('harbor is closed for repairs')")
                    self.assertEqual(await evaluate(page,
                        "document.querySelectorAll('#section-1 + .it-translation').length"), 1)
                    return
                original_count = await evaluate(page, "document.querySelectorAll('.it-translation').length")
                self.assertLess(original_count, 12, 'The extension should not translate the whole long page at once')
                self.assertTrue(provider.calls)
                await asyncio.sleep(.35)
                for kind in ('rawKeyDown', 'keyUp'):
                    await cdp(page, 'Input.dispatchKeyEvent', {
                        'type': kind, 'key': 'a', 'code': 'KeyA', 'modifiers': 2,
                        'windowsVirtualKeyCode': 65, 'nativeVirtualKeyCode': 65,
                    })
                await self._until(page, "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').getAttribute('aria-pressed')==='false'")
                self.assertEqual(await evaluate(page, "document.querySelectorAll('.it-translation:not([hidden])').length"), 0)
                count_off = len(provider.calls)
                await evaluate(page, "document.querySelector('#section-12').scrollIntoView()")
                await asyncio.sleep(.5)
                self.assertEqual(len(provider.calls), count_off, 'Off mode unexpectedly translated while scrolling')
                await evaluate(page, "(() => {const field=document.createElement('input');field.id='typing-test';"
                    "field.style.cssText='position:fixed;top:10px;left:10px';document.body.append(field);field.focus();"
                    "field.dispatchEvent(new KeyboardEvent('keydown',"
                    "{key:'a',code:'KeyA',ctrlKey:true,bubbles:true,cancelable:true}));return true})()")
                self.assertEqual(await evaluate(page,
                    "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').getAttribute('aria-pressed')"),
                    'false', 'Ctrl+A inside an input should remain normal Select All')
                await evaluate(page, "document.querySelector('#typing-test').remove()")
                await asyncio.sleep(.3)
                await evaluate(page, "document.dispatchEvent(new KeyboardEvent('keydown',{key:'a',code:'KeyA',ctrlKey:true,bubbles:true,cancelable:true}))")
                await self._until(page, "document.querySelector('#it-root').shadowRoot.querySelector('#it-floating').getAttribute('aria-pressed')==='true'")
                await self._until(page, "!!document.querySelector('#section-12 + .it-translation')")
                await evaluate(page, "const p=document.createElement('p');p.id='added-section';p.textContent='New section. An old clock hangs above the market square.';document.querySelector('main').append(p);p.scrollIntoView()")
                await self._until(page, "!!document.querySelector('#added-section + .it-translation')")
                after = await evaluate(page, "({translated:document.querySelectorAll('.it-translation').length,"
                    "original:document.querySelector('#section-1').textContent,"
                    "code:document.querySelector('pre').textContent,"
                    "duplicates:[...document.querySelectorAll('main p')].some(p=>p.nextElementSibling?.classList.contains('it-translation')&&p.nextElementSibling?.nextElementSibling?.classList.contains('it-translation'))})")
                self.assertFalse(after['duplicates'])
                self.assertIn('Section 1', after['original'])
                self.assertEqual(after['code'], 'code should stay unchanged')
                self.assertGreater(after['translated'], original_count)
                float_before = await evaluate(page, "document.querySelector('#it-root').getBoundingClientRect().top")
                await evaluate(page, 'window.scrollBy(0,350)')
                float_after = await evaluate(page, "document.querySelector('#it-root').getBoundingClientRect().top")
                self.assertAlmostEqual(float_before, float_after, delta=2,
                                       msg='Floating button must stay in the viewport while scrolling')
                screenshot = await cdp(page, 'Page.captureScreenshot', {'format': 'png'})
                (SCRATCH / 'immersive-translate-long-page-evidence.png').write_bytes(
                    base64.b64decode(screenshot['data']))
                print('LONG_PAGE_PASS', json.dumps({'translated': after['translated'], 'batches': len(provider.calls)}))
            finally:
                chrome.terminate()
                try:
                    chrome.wait(timeout=6)
                except subprocess.TimeoutExpired:
                    chrome.kill()
                    chrome.wait(timeout=6)

    async def _until(self, page, expression):
        for _ in range(60):
            if await evaluate(page, expression):
                return
            await asyncio.sleep(.2)
        diagnostics = await evaluate(page,
            "({y:scrollY,viewport:innerHeight,p12:document.querySelector('#section-12')?.getBoundingClientRect().toJSON(),"
            "translated:document.querySelectorAll('.it-translation').length,loading:document.querySelectorAll('.it-loading').length,"
            "mode:document.querySelector('#it-root')?.shadowRoot?.querySelector('button')?.getAttribute('aria-pressed')})")
        self.fail(f'Timed out waiting for page state: {expression}; diagnostic={diagnostics}')


if __name__ == '__main__':
    unittest.main()

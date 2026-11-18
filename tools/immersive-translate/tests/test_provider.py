import tempfile
import threading
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

from local_translate.auth import DpapiStore
from local_translate.provider import ChatGptProvider, SignInRequired


class FakeTransport:
    def __init__(self):
        self.refresh_count = 0
        self.models_calls = 0
        self.responses = []
        self.revoked = []

    def exchange(self, client_id, code, verifier, redirect_uri):
        assert client_id == 'issued-client' and code == 'sample-code' and verifier
        return {'id_token': 'test-id-token', 'access_token': 'access-1',
                'refresh_token': 'refresh-1', 'expires_in': 3600,
                'scope': 'openid chatgpt.tokens.use.direct'}

    def validate_id_token(self, token, client_id, nonce):
        assert token == 'test-id-token' and client_id == 'issued-client' and nonce
        return {'sub': 'verified-account', 'email': 'user@example.invalid'}

    def refresh(self, client_id, refresh_token):
        self.refresh_count += 1
        assert client_id == 'issued-client' and refresh_token == 'refresh-1'
        return {'access_token': 'access-2', 'refresh_token': 'refresh-2',
                'expires_in': 3600}

    def list_models(self, access_token):
        self.models_calls += 1
        return [{'slug': 'gpt-6.1-sol', 'visibility': 'list'},
                {'slug': 'gpt-hidden', 'visibility': 'hidden'}]

    def translate(self, access_token, model, texts):
        self.responses.append((access_token, model, texts))
        return ['译文 ' + text for text in texts]

    def understand(self, access_token, model, page):
        self.responses.append((access_token, model, page))
        return {
            'summary': '页面摘要',
            'key_points': [{'text': '关键事实', 'quote': '原文事实'}],
            'terms': [{'term': 'term', 'explanation': '术语解释'}],
            'actions': ['下一步'],
            'caveats': ['需要核验'],
        }

    def research_plan(self, access_token, model, page):
        self.responses.append((access_token, model, page))
        return {
            'intent': '核对页面主题',
            'queries': [{'query': '页面主题 官方 文档', 'purpose': '寻找一手资料'}],
            'checks': ['核对发布日期和原始出处'],
        }

    def review_sources(self, access_token, model, page):
        self.responses.append((access_token, model, page))
        return {
            'overall': '有一个候选来源值得核验',
            'sources': [{'link_index': 0, 'score': 88, 'kind': 'official', 'date': '2026-11-18',
                         'quality_reason': '官方域名且结果包含正文', 'reason': '主题一致', 'fit': '核对事实',
                         'evidence': '标题包含主题词', 'caveat': '仍需打开原文'}],
        }

    def compare_sources(self, access_token, model, sources):
        self.responses.append((access_token, model, sources))
        return {'summary': '两个来源都支持同一事实', 'agreements': ['事实一致'],
                'differences': [], 'gaps': ['缺少更新时间'],
                'timeline': [{'date': '2026-11-18', 'event': '页面发布', 'source_indices': [0, 1]}],
                'source_notes': [{'source_index': 0, 'note': '来源一提供正文', 'caveat': ''}]}

    def answer(self, access_token, model, page, question, selection='', history=None, mode='answer'):
        self.responses.append((access_token, model, page, question, selection, history, mode))
        return {'answer': '基于当前快照的回答',
                'claims': [{'text': '页面事实', 'quote': '页面原文', 'confidence': 'medium'}],
                'followups': ['继续核对来源']}

    def revoke(self, client_id, refresh_token):
        self.revoked.append((client_id, refresh_token))
        return True


class ProviderTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.clock = [100000.0]
        self.store = DpapiStore(Path(self.temp.name) / 'auth.dpapi')
        self.transport = FakeTransport()
        self.provider = ChatGptProvider(self.store, Path(self.temp.name) / 'host-id.txt',
                                        transport=self.transport, now=lambda: self.clock[0])
        self.redirect = 'http://127.0.0.1:8765/auth/callback'

    def login(self):
        link = self.provider.begin(self.redirect)
        fields = parse_qs(urlsplit(link).query)
        self.provider.complete({'state': fields['state'], 'code': ['sample-code'],
                                'client_id': ['issued-client']})
        return fields

    def test_login_requires_one_time_matching_state_and_stores_token_only_in_dpapi(self):
        link = self.provider.begin(self.redirect)
        fields = parse_qs(urlsplit(link).query)
        with self.assertRaises(ValueError):
            self.provider.complete({'state': ['wrong'], 'code': ['sample-code'],
                                    'client_id': ['issued-client']})
        self.assertFalse(self.provider.status()['signed_in'])
        self.provider.complete({'state': fields['state'], 'code': ['sample-code'],
                                'client_id': ['issued-client']})
        self.assertEqual(self.provider.status()['account'], 'user@example.invalid')
        self.assertNotIn(b'access-1', self.store.path.read_bytes())
        with self.assertRaises(ValueError):
            self.provider.complete({'state': fields['state'], 'code': ['sample-code'],
                                    'client_id': ['issued-client']})

    def test_translation_uses_account_models_and_rotates_refresh_token(self):
        self.login()
        self.assertEqual(self.provider.models(), ['gpt-6.1-sol'])
        with self.assertRaises(ValueError):
            self.provider.translate(['hello'], 'gpt-hidden')
        self.clock[0] += 3590
        self.assertEqual(self.provider.translate(['hello'], 'gpt-6.1-sol'), ['译文 hello'])
        self.assertEqual(self.transport.responses, [('access-2', 'gpt-6.1-sol', ['hello'])])
        self.assertEqual(self.store.load()['refresh_token'], 'refresh-2')
        self.assertEqual(self.transport.refresh_count, 1)

    def test_model_catalog_is_reused_during_continuous_page_translation(self):
        self.login()
        self.provider.translate(['First paragraph'])
        self.provider.translate(['Second paragraph'])
        self.assertEqual(self.transport.models_calls, 1)
        self.clock[0] += 301
        self.provider.translate(['Third paragraph'])
        self.assertEqual(self.transport.models_calls, 2)

    def test_simultaneous_inference_refreshes_expired_session_only_once(self):
        self.login()
        self.provider.models()
        self.clock[0] += 3590
        active = threading.Barrier(2, timeout=5)
        def translate(access_token, model, texts):
            active.wait()
            return [f'{access_token}:{texts[0]}']
        self.transport.translate = translate
        with ThreadPoolExecutor(max_workers=2) as pool:
            futures = [pool.submit(self.provider.translate, [text]) for text in ('first', 'second')]
            results = [future.result(timeout=8) for future in futures]
        self.assertEqual(results, [['access-2:first'], ['access-2:second']])
        self.assertEqual(self.transport.refresh_count, 1)
        self.assertEqual(self.store.load()['refresh_token'], 'refresh-2')

    def test_default_prefers_faster_offered_model_but_respects_explicit_choice(self):
        self.transport.list_models = lambda _access: [
            {'slug': 'gpt-6.1-sol', 'visibility': 'list'},
            {'slug': 'gpt-6.1-terra', 'visibility': 'list'},
        ]
        self.login()
        self.provider.translate(['First paragraph'])
        self.provider.translate(['Second paragraph'], model='gpt-6.1-sol')
        self.assertEqual([call[1] for call in self.transport.responses],
                         ['gpt-6.1-terra', 'gpt-6.1-sol'])

    def test_understand_uses_account_model_and_returns_structured_page_help(self):
        self.transport.list_models = lambda _access: [
            {'slug': 'gpt-6.1-sol', 'visibility': 'list'},
        ]
        self.login()
        page = {'title': '标题', 'url': 'https://example.test/article', 'content': '正文'}
        result = self.provider.understand(page)
        self.assertEqual(result['summary'], '页面摘要')
        self.assertEqual(self.transport.responses[-1][2], page)

    def test_research_plan_uses_account_model_and_returns_search_directions(self):
        self.login()
        page = {'title': '标题', 'url': 'https://example.test/article', 'content': '正文'}
        result = self.provider.research_plan(page)
        self.assertEqual(result['queries'][0]['purpose'], '寻找一手资料')
        self.assertEqual(self.transport.responses[-1][2], page)

    def test_review_sources_uses_existing_page_links(self):
        self.login()
        page = {'title': '搜索', 'url': 'https://www.google.com/search?q=topic', 'content': '结果',
                'links': [{'text': '官方来源', 'href': 'https://example.test/source'}]}
        result = self.provider.review_sources(page)
        self.assertEqual(result['sources'][0]['link_index'], 0)
        self.assertEqual(self.transport.responses[-1][2], page)

    def test_compare_sources_limits_context_and_returns_source_notes(self):
        self.login()
        sources = [
            {'title': '来源一', 'url': 'https://example.test/one', 'content': '事实一'},
            {'title': '来源二', 'url': 'https://example.test/two', 'content': '事实二'},
        ]
        result = self.provider.compare_sources(sources)
        self.assertEqual(result['agreements'], ['事实一致'])
        self.assertEqual(self.transport.responses[-1][2], sources)

    def test_answer_reuses_snapshot_and_selection_without_rescanning(self):
        self.login()
        page = {'title': '标题', 'url': 'https://example.test/article', 'content': '正文'}
        result = self.provider.answer(page, '页面讲什么？', selection='选中段落', mode='explain')
        self.assertEqual(result['answer'], '基于当前快照的回答')
        self.assertEqual(self.transport.responses[-1][2], page)

    def test_logout_removes_local_grant_and_requests_revocation(self):
        self.login()
        self.assertTrue(self.provider.logout())
        self.assertNotIn('access_token', self.store.load())
        self.assertNotIn('refresh_token', self.store.load())
        self.assertEqual(self.store.load()['client_id'], 'issued-client')
        self.assertEqual(self.transport.revoked, [('issued-client', 'refresh-1')])
        self.assertFalse(self.provider.status()['signed_in'])
        with self.assertRaises(SignInRequired):
            self.provider.translate(['hello'])

    def test_returning_sign_in_keeps_registration_and_checks_identity(self):
        self.login()
        self.provider.logout()
        fields = parse_qs(urlsplit(self.provider.begin(self.redirect)).query)
        self.assertEqual(fields['client_id'], ['issued-client'])
        self.provider.complete({'state': fields['state'], 'code': ['sample-code']})
        self.assertTrue(self.provider.status()['signed_in'])
        fields = parse_qs(urlsplit(self.provider.begin(self.redirect)).query)
        self.transport.validate_id_token = lambda *args: {'sub': 'different-account'}
        with self.assertRaises(ValueError):
            self.provider.complete({'state': fields['state'], 'code': ['sample-code']})
        self.assertTrue(self.provider.status()['signed_in'])

    def test_callback_expires_without_exchanging(self):
        link = self.provider.begin(self.redirect)
        fields = parse_qs(urlsplit(link).query)
        self.clock[0] += 601
        with self.assertRaises(ValueError):
            self.provider.complete({'state': fields['state'], 'code': ['sample-code'],
                                    'client_id': ['issued-client']})
        self.assertIsNone(self.store.load())


if __name__ == '__main__':
    unittest.main()

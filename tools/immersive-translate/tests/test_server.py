import json
import threading
import unittest
import base64
from unittest.mock import patch
from urllib.error import HTTPError
from urllib.request import Request, urlopen

from local_translate.provider import SignInRequired
from local_translate.server import EXTENSION_ORIGIN, make_server


class FakeProvider:
    def __init__(self):
        self.signed_in = False
        self.calls = []

    def status(self):
        return {'signed_in': self.signed_in, 'account': 'demo@example.invalid' if self.signed_in else None}

    def begin(self, redirect_uri):
        self.calls.append(('begin', redirect_uri))
        return 'https://auth.openai.com/authorize?opaque=example'

    def complete(self, query):
        if query.get('state') != ['expected']:
            raise ValueError('bad state')
        self.signed_in = True
        return self.status()

    def models(self):
        return ['gpt-test']

    def translate(self, texts, model=None):
        if not self.signed_in:
            raise SignInRequired()
        self.calls.append(('translate', texts, model))
        return ['你好' for _ in texts]

    def understand(self, page, model=None):
        if not self.signed_in:
            raise SignInRequired()
        self.calls.append(('understand', page, model))
        return {'summary': '摘要', 'key_points': [], 'terms': [], 'actions': [], 'caveats': []}

    def research_plan(self, page, model=None):
        if not self.signed_in:
            raise SignInRequired()
        self.calls.append(('research_plan', page, model))
        return {'intent': '核对主题', 'queries': [{'query': '官方资料', 'purpose': '找一手资料'}], 'checks': []}

    def review_sources(self, page, model=None):
        if not self.signed_in:
            raise SignInRequired()
        self.calls.append(('review_sources', page, model))
        return {'overall': '有一个候选来源', 'sources': [{'link_index': 0, 'score': 88, 'kind': 'official',
                'date': '2026-11-18', 'quality_reason': '官方域名', 'reason': '主题一致',
                'fit': '核对事实', 'evidence': '标题匹配', 'caveat': '需打开原文'}]}

    def compare_sources(self, sources, model=None):
        if not self.signed_in:
            raise SignInRequired()
        self.calls.append(('compare_sources', sources, model))
        return {'summary': '两个来源都支持同一事实', 'agreements': ['事实一致'],
                'differences': [], 'gaps': [], 'timeline': [], 'source_notes': []}

    def answer(self, page, question, selection='', history=None, model=None, mode='answer'):
        if not self.signed_in:
            raise SignInRequired()
        self.calls.append(('answer', page, question, selection, history, model, mode))
        return {'answer': '回答', 'claims': [{'text': '事实', 'quote': '原文', 'confidence': 'high'}],
                'followups': []}

    def logout(self):
        self.signed_in = False
        return True


class ServerTests(unittest.TestCase):
    def setUp(self):
        self.provider = FakeProvider()
        self.server = make_server(self.provider, port=0)
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()
        self.addCleanup(self.close_server)
        self.root = f'http://127.0.0.1:{self.server.server_port}'

    def close_server(self):
        self.server.shutdown()
        self.server.server_close()
        self.thread.join(timeout=3)

    def request(self, path, *, origin=EXTENSION_ORIGIN, payload=None, method=None):
        data = json.dumps(payload).encode() if payload is not None else None
        request = Request(self.root + path, data=data, method=method,
                          headers={'Origin': origin, 'Content-Type': 'application/json'})
        with urlopen(request, timeout=3) as response:
            return response.status, json.load(response), dict(response.headers)

    def test_extension_can_login_translate_logout_without_receiving_credentials(self):
        status, body, headers = self.request('/status')
        self.assertEqual((status, body['signed_in']), (200, False))
        self.assertEqual(headers['Access-Control-Allow-Origin'], EXTENSION_ORIGIN)
        self.assertEqual(self.request('/status', payload={})[1]['signed_in'], False)
        with self.assertRaises(HTTPError) as error:
            self.request('/translate', payload={'texts': ['Hello']})
        self.assertEqual(error.exception.code, 401)
        status, body, _ = self.request('/auth/start', payload={})
        self.assertEqual(status, 200)
        self.assertIn('/auth/callback', self.provider.calls[0][1])
        self.assertIn('url', body)
        with urlopen(self.root + '/auth/callback?state=expected&code=not-a-token', timeout=3) as response:
            self.assertEqual(response.status, 200)
            self.assertIn('授权完成', response.read().decode('utf-8'))
        self.assertTrue(self.provider.status()['signed_in'])
        self.assertEqual(self.request('/models', payload={})[1]['models'], ['gpt-test'])
        status, body, _ = self.request('/translate', payload={'texts': ['Hello'], 'model': 'gpt-test'})
        self.assertEqual(body, {'translations': ['你好']})
        status, body, _ = self.request('/understand', payload={
            'page': {'title': '标题', 'url': 'https://example.test', 'content': '正文'},
            'model': 'gpt-test',
        })
        self.assertEqual(status, 200)
        self.assertEqual(body['summary'], '摘要')
        self.assertEqual(self.provider.calls[-1][0], 'understand')
        status, body, _ = self.request('/research-plan', payload={
            'page': {'title': '标题', 'url': 'https://example.test', 'content': '正文'},
            'model': 'gpt-test',
        })
        self.assertEqual(status, 200)
        self.assertEqual(body['queries'][0]['query'], '官方资料')
        self.assertEqual(self.provider.calls[-1][0], 'research_plan')
        status, body, _ = self.request('/review-sources', payload={
            'page': {'title': '搜索', 'url': 'https://www.google.com/search?q=topic', 'content': '结果',
                     'links': [{'text': '来源', 'href': 'https://example.test/source'}]},
            'model': 'gpt-test',
        })
        self.assertEqual(status, 200)
        self.assertEqual(body['sources'][0]['link_index'], 0)
        self.assertEqual(self.provider.calls[-1][0], 'review_sources')
        status, body, _ = self.request('/compare-sources', payload={
            'sources': [
                {'title': '来源一', 'url': 'https://example.test/one', 'content': '事实一'},
                {'title': '来源二', 'url': 'https://example.test/two', 'content': '事实二'},
            ],
            'model': 'gpt-test',
        })
        self.assertEqual(status, 200)
        self.assertEqual(body['summary'], '两个来源都支持同一事实')
        self.assertEqual(self.provider.calls[-1][0], 'compare_sources')
        status, body, _ = self.request('/answer', payload={
            'page': {'title': '标题', 'url': 'https://example.test', 'content': '正文'},
            'question': '页面讲什么？', 'selection': '选中段落', 'mode': 'explain',
            'history': [], 'model': 'gpt-test',
        })
        self.assertEqual(status, 200)
        self.assertEqual(body['answer'], '回答')
        self.assertEqual(self.provider.calls[-1][0], 'answer')
        status, body, _ = self.request('/logout', payload={})
        self.assertEqual(body, {'signed_in': False, 'remote_revoked': True})

    def test_web_origins_cannot_start_login_or_send_translation(self):
        for path, payload in [('/auth/start', {}), ('/translate', {'texts': ['Hi']}),
                              ('/understand', {'page': {}}), ('/research-plan', {'page': {}}),
                              ('/review-sources', {'page': {}}), ('/compare-sources', {'sources': []}),
                              ('/answer', {'page': {}, 'question': 'x'}), ('/logout', {})]:
            with self.subTest(path=path), self.assertRaises(HTTPError) as error:
                self.request(path, origin='https://evil.example', payload=payload)
            self.assertEqual(error.exception.code, 403)
        with self.assertRaises(HTTPError) as error:
            self.request('/status', origin='https://evil.example')
        self.assertEqual(error.exception.code, 403)
        self.assertEqual(self.provider.calls, [])

    def test_image_endpoint_requires_extension_origin_and_valid_bounded_image(self):
        payload = {'image': base64.b64encode(b'synthetic image').decode(), 'model': 'gpt-test'}
        with self.assertRaises(HTTPError) as error:
            self.request('/translate-image', origin='https://evil.example', payload=payload)
        self.assertEqual(error.exception.code, 403)
        self.provider.signed_in = True
        result = {'width': 1, 'height': 1, 'lines': []}
        with patch('local_translate.server.translate_image', return_value=result, create=True) as image:
            self.assertEqual(self.request('/translate-image', payload=payload)[1], result)
            image.assert_called_once_with(b'synthetic image', self.provider, 'gpt-test')
            for invalid in ('not*base64', ''):
                with self.subTest(invalid_length=len(invalid)), self.assertRaises(HTTPError) as error:
                    self.request('/translate-image', payload={'image': invalid})
                self.assertEqual(error.exception.code, 400)

        ocr_result = {'width': 2, 'height': 2, 'lines': [{'text': 'OCR', 'bounds': {}}]}
        with patch('local_translate.server.ocr_image', return_value=ocr_result, create=True) as ocr:
            self.assertEqual(self.request('/ocr-image', payload=payload)[1], ocr_result)
            ocr.assert_called_once_with(b'synthetic image')

    def test_callback_requires_valid_state_and_does_not_echo_code(self):
        with self.assertRaises(HTTPError) as error:
            self.request('/auth/callback?state=wrong&code=secret-example', origin='')
        self.assertEqual(error.exception.code, 400)
        self.assertNotIn('secret-example', error.exception.read().decode())

    def test_bad_host_header_is_rejected(self):
        request = Request(self.root + '/status', headers={
            'Origin': EXTENSION_ORIGIN, 'Host': 'evil.example',
        })
        with self.assertRaises(HTTPError) as error:
            urlopen(request, timeout=3)
        self.assertEqual(error.exception.code, 403)


if __name__ == '__main__':
    unittest.main()

import json
import time
import unittest
from urllib.parse import parse_qs, urlsplit

import jwt
from cryptography.hazmat.primitives.asymmetric import rsa

from local_translate.oauth import (
    AUTH,
    RESOURCE,
    SCOPES,
    build_authorization_url,
    extract_completed_text,
    parse_answer,
    parse_research_plan,
    parse_source_comparison,
    parse_source_review,
    parse_translations,
    validate_callback,
    verify_id_token,
)


class OAuthContractTests(unittest.TestCase):
    def test_authorize_requires_pkce_nonce_and_personal_subscription_scope(self):
        url = build_authorization_url(
            'http://127.0.0.1:8765/auth/callback', 'urn:uuid:test-host',
            'state-value', 'nonce-value', 'challenge-value',
        )
        self.assertEqual(urlsplit(url).netloc, urlsplit(AUTH).netloc)
        fields = {key: values[0] for key, values in parse_qs(urlsplit(url).query).items()}
        self.assertEqual(fields['client_id'], 'dynamic_agent_client')
        self.assertEqual(fields['agent_name_hint'], '沉浸式双语翻译（自用）')
        self.assertEqual(fields['state'], 'state-value')
        self.assertEqual(fields['nonce'], 'nonce-value')
        self.assertEqual(fields['code_challenge'], 'challenge-value')
        self.assertEqual(fields['code_challenge_method'], 'S256')
        self.assertEqual(fields['resource'], RESOURCE)
        self.assertEqual(set(fields['scope'].split()), set(SCOPES.split()))
        self.assertIn('chatgpt.tokens.use.direct', fields['scope'])

    def test_callback_rejects_wrong_state_or_omitted_issued_client(self):
        with self.assertRaises(ValueError):
            validate_callback({'state': ['other'], 'code': ['code'], 'client_id': ['issued']}, 'expected')
        with self.assertRaises(ValueError):
            validate_callback({'state': ['expected'], 'code': ['code']}, 'expected')
        self.assertEqual(validate_callback({'state': ['expected'], 'code': ['code'], 'client_id': ['issued']}, 'expected'), ('code', 'issued'))

    def test_returning_sign_in_reuses_client_and_rejects_changed_registration(self):
        url = build_authorization_url('http://127.0.0.1:8765/auth/callback',
                                      'urn:uuid:test-host', 'state', 'nonce', 'challenge',
                                      issued_client_id='issued', login_hint='user@example.invalid')
        fields = {key: values[0] for key, values in parse_qs(urlsplit(url).query).items()}
        self.assertEqual(fields['client_id'], 'issued')
        self.assertEqual(fields['login_hint'], 'user@example.invalid')
        self.assertNotIn('agent_name_hint', fields)
        self.assertNotIn('id_token_hint', fields)
        self.assertEqual(validate_callback({'state': ['expected'], 'code': ['code']},
                                           'expected', registered_client_id='issued'), ('code', 'issued'))
        with self.assertRaises(ValueError):
            validate_callback({'state': ['expected'], 'code': ['code'],
                               'client_id': ['different']}, 'expected', registered_client_id='issued')

    def test_id_token_checks_signature_issuer_audience_nonce_and_clock_skew(self):
        key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
        claims = {'iss': AUTH, 'aud': 'issued', 'nonce': 'test-nonce',
                  'sub': 'test-subject', 'iat': int(time.time()) + 5,
                  'exp': int(time.time()) + 300}
        signed = jwt.encode(claims, key, algorithm='RS256')
        self.assertEqual(verify_id_token(signed, key.public_key(), 'issued', 'test-nonce')['sub'], 'test-subject')
        with self.assertRaises(ValueError):
            verify_id_token(signed, key.public_key(), 'issued', 'wrong-nonce')
        with self.assertRaises(jwt.PyJWTError):
            verify_id_token(signed, key.public_key(), 'other-client', 'test-nonce')
        with self.assertRaises(jwt.PyJWTError):
            verify_id_token(signed, rsa.generate_private_key(public_exponent=65537, key_size=2048).public_key(), 'issued', 'test-nonce')
        future = jwt.encode({**claims, 'iat': int(time.time()) + 90}, key, algorithm='RS256')
        with self.assertRaises(jwt.PyJWTError):
            verify_id_token(future, key.public_key(), 'issued', 'test-nonce')

    def test_only_completed_response_is_a_translation(self):
        delta = json.dumps({'type': 'response.output_text.delta', 'delta': '["你好"]'}, ensure_ascii=False)
        lines = [f'data: {delta}\n',
                 'data: {"type":"response.completed"}\n']
        self.assertEqual(parse_translations(extract_completed_text(lines), 1), ['你好'])
        with self.assertRaises(ValueError):
            extract_completed_text(lines[:1])
        with self.assertRaises(ValueError):
            parse_translations('["你好"]', 2)
        with self.assertRaises(ValueError):
            parse_translations('["<b>你好</b>",null]', 2)

    def test_answer_requires_bounded_grounded_claims(self):
        result = parse_answer(json.dumps({
            'answer': '答案',
            'claims': [{'text': '事实', 'quote': '原文', 'confidence': 'high'}],
            'followups': ['还可以查什么'],
        }, ensure_ascii=False))
        self.assertEqual(result['claims'][0]['quote'], '原文')
        with self.assertRaises(ValueError):
            parse_answer('{"answer":"答案","claims":[{"text":"事实","quote":"","confidence":"high"}],"followups":[]}')

    def test_research_plan_requires_bounded_search_directions(self):
        result = parse_research_plan(json.dumps({
            'intent': '核对来源',
            'queries': [{'query': '官方文档', 'purpose': '寻找一手资料'}],
            'checks': ['核对发布日期'],
        }, ensure_ascii=False))
        self.assertEqual(result['queries'][0]['query'], '官方文档')
        with self.assertRaises(ValueError):
            parse_research_plan('{"intent":"核对来源","queries":[],"checks":[]}')

    def test_source_review_can_only_reference_existing_link_indexes(self):
        result = parse_source_review(json.dumps({
            'overall': '有一个候选来源值得核验',
            'sources': [{'link_index': 0, 'score': 88, 'kind': 'official', 'date': '2026-11-18',
                         'quality_reason': '官方域名且结果包含正文', 'reason': '主题一致',
                         'fit': '核对事实', 'evidence': '标题包含主题词', 'caveat': '仍需打开原文'}],
        }, ensure_ascii=False), 1)
        self.assertEqual(result['sources'][0]['link_index'], 0)
        with self.assertRaises(ValueError):
            parse_source_review(json.dumps({
                'overall': '候选',
                'sources': [{'link_index': 1, 'score': 50, 'kind': 'unknown', 'date': 'unknown',
                             'quality_reason': 'x', 'reason': 'x', 'fit': 'x', 'evidence': 'x', 'caveat': ''}],
            }), 1)

    def test_source_comparison_requires_bounded_source_indexes(self):
        result = parse_source_comparison(json.dumps({
            'summary': '两个来源都提到同一事实', 'agreements': ['事实一致'],
            'differences': [], 'gaps': ['缺少更新时间'],
            'timeline': [{'date': '2026-11-18', 'event': '页面发布', 'source_indices': [0, 1]}],
            'source_notes': [{'source_index': 0, 'note': '来源一提供正文', 'caveat': ''}],
        }, ensure_ascii=False), 2)
        self.assertEqual(result['summary'], '两个来源都提到同一事实')
        with self.assertRaises(ValueError):
            parse_source_comparison(json.dumps({
                'summary': 'x', 'agreements': [], 'differences': [], 'gaps': [],
                'timeline': [],
                'source_notes': [{'source_index': 2, 'note': 'x', 'caveat': ''}],
            }), 2)


if __name__ == '__main__':
    unittest.main()

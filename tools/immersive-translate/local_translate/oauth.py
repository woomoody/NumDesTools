"""Official Sign in with ChatGPT primitives, isolated from HTTP handlers."""

import json
import secrets
from urllib.parse import urlencode

import jwt

AUTH = 'https://auth.openai.com'
RESOURCE = 'https://api.openai.com/v1'
SCOPES = 'openid profile email offline_access resource.invoke chatgpt.tokens.use.direct'


def build_authorization_url(redirect_uri, host_id, state, nonce, challenge,
                            issued_client_id=None, login_hint=None):
    params = {
        'client_id': issued_client_id or 'dynamic_agent_client',
        'ext_agent_host_id': host_id,
        'response_type': 'code',
        'redirect_uri': redirect_uri,
        'scope': SCOPES,
        'resource': RESOURCE,
        'state': state,
        'nonce': nonce,
        'code_challenge_method': 'S256',
        'code_challenge': challenge,
    }
    if issued_client_id:
        if login_hint:
            params['login_hint'] = login_hint
    else:
        params['agent_name_hint'] = '沉浸式双语翻译（自用）'
    return f'{AUTH}/api/accounts/authorize?{urlencode(params)}'


def validate_callback(query, expected_state, registered_client_id=None):
    if query.get('state') != [expected_state]:
        raise ValueError('authorization state mismatch')
    if query.get('error'):
        raise ValueError('authorization denied')
    code = query.get('code', [None])[0]
    callback_client_id = query.get('client_id', [None])[0]
    if registered_client_id and callback_client_id and callback_client_id != registered_client_id:
        raise ValueError('returning client ID mismatch')
    client_id = registered_client_id or callback_client_id
    if not code or not client_id or client_id == 'dynamic_agent_client':
        raise ValueError('missing code or issued client ID')
    return code, client_id


def verify_id_token(id_token, signing_key, client_id, expected_nonce):
    claims = jwt.decode(
        id_token, signing_key, algorithms=['RS256'],
        issuer=AUTH, audience=client_id, leeway=30,
        options={'require': ['exp', 'iat', 'iss', 'aud', 'sub', 'nonce']},
    )
    if not secrets.compare_digest(claims['nonce'], expected_nonce):
        raise ValueError('ID token nonce mismatch')
    return claims


def extract_completed_text(lines):
    chunks = []
    completed = False
    for raw in lines:
        line = raw.decode('utf-8') if isinstance(raw, bytes) else raw
        if not line.startswith('data: '):
            continue
        try:
            event = json.loads(line[6:])
        except json.JSONDecodeError:
            continue
        kind = event.get('type')
        if kind == 'response.output_text.delta':
            chunks.append(event.get('delta', ''))
        elif kind == 'response.completed':
            completed = True
        elif kind in ('response.failed', 'response.incomplete'):
            raise ValueError('model response did not complete')
    text = ''.join(chunks).strip()
    if not completed or not text:
        raise ValueError('response stream ended without completed text')
    return text


def parse_translations(text, count):
    try:
        translations = json.loads(text)
    except json.JSONDecodeError as error:
        raise ValueError('model returned invalid JSON') from error
    if (not isinstance(translations, list) or len(translations) != count or
            any(not isinstance(item, str) or not item.strip() for item in translations)):
        raise ValueError('model returned incomplete translations')
    return translations


def parse_understanding(text):
    try:
        result = json.loads(text)
    except json.JSONDecodeError as error:
        raise ValueError('model returned invalid understanding JSON') from error
    if not isinstance(result, dict):
        raise ValueError('model returned invalid understanding object')
    if not isinstance(result.get('summary'), str) or not result['summary'].strip():
        raise ValueError('model returned incomplete understanding summary')
    for key in ('key_points', 'terms', 'actions', 'caveats'):
        if not isinstance(result.get(key), list) or len(result[key]) > 20:
            raise ValueError('model returned invalid understanding list')
    if any(not isinstance(item, dict) or not isinstance(item.get('text'), str) or
           not item['text'].strip() or not isinstance(item.get('quote'), str)
           for item in result['key_points']):
        raise ValueError('model returned invalid key point')
    if any(not isinstance(item, dict) or not isinstance(item.get('term'), str) or
           not item['term'].strip() or not isinstance(item.get('explanation'), str)
           for item in result['terms']):
        raise ValueError('model returned invalid term')
    if any(not isinstance(item, str) or not item.strip()
           for key in ('actions', 'caveats') for item in result[key]):
        raise ValueError('model returned invalid action or caveat')
    return result


def parse_answer(text):
    try:
        result = json.loads(text)
    except json.JSONDecodeError as error:
        raise ValueError('model returned invalid answer JSON') from error
    if not isinstance(result, dict):
        raise ValueError('model returned invalid answer object')
    if not isinstance(result.get('answer'), str) or not result['answer'].strip():
        raise ValueError('model returned incomplete answer')
    claims = result.get('claims')
    followups = result.get('followups')
    if not isinstance(claims, list) or len(claims) > 20:
        raise ValueError('model returned invalid answer claims')
    if not isinstance(followups, list) or len(followups) > 8:
        raise ValueError('model returned invalid answer followups')
    for item in claims:
        if (not isinstance(item, dict) or not isinstance(item.get('text'), str) or
                not item['text'].strip() or not isinstance(item.get('quote'), str) or
                not item['quote'].strip() or item.get('confidence') not in ('high', 'medium', 'low')):
            raise ValueError('model returned invalid answer claim')
    if any(not isinstance(item, str) or not item.strip() for item in followups):
        raise ValueError('model returned invalid answer followup')
    return result


def parse_research_plan(text):
    try:
        result = json.loads(text)
    except json.JSONDecodeError as error:
        raise ValueError('model returned invalid research plan JSON') from error
    if not isinstance(result, dict):
        raise ValueError('model returned invalid research plan object')
    if not isinstance(result.get('intent'), str) or not result['intent'].strip():
        raise ValueError('model returned incomplete research intent')
    queries = result.get('queries')
    checks = result.get('checks')
    if not isinstance(queries, list) or not 1 <= len(queries) <= 8:
        raise ValueError('model returned invalid research queries')
    if not isinstance(checks, list) or len(checks) > 12:
        raise ValueError('model returned invalid research checks')
    if any(not isinstance(item, dict) or not isinstance(item.get('query'), str) or
           not item['query'].strip() or len(item['query']) > 300 or
           not isinstance(item.get('purpose'), str) or not item['purpose'].strip()
           for item in queries):
        raise ValueError('model returned invalid research query')
    if any(not isinstance(item, str) or not item.strip() for item in checks):
        raise ValueError('model returned invalid research check')
    return result


def parse_source_review(text, link_count):
    try:
        result = json.loads(text)
    except json.JSONDecodeError as error:
        raise ValueError('model returned invalid source review JSON') from error
    if not isinstance(result, dict):
        raise ValueError('model returned invalid source review object')
    if not isinstance(result.get('overall'), str) or not result['overall'].strip():
        raise ValueError('model returned incomplete source review')
    sources = result.get('sources')
    if not isinstance(sources, list) or not 1 <= len(sources) <= 8:
        raise ValueError('model returned invalid source review list')
    for item in sources:
        if (not isinstance(item, dict) or not isinstance(item.get('link_index'), int) or
                not 0 <= item['link_index'] < link_count or
                not isinstance(item.get('score'), int) or not 0 <= item['score'] <= 100 or
                item.get('kind') not in ('official', 'primary', 'independent', 'news',
                                         'community', 'secondary', 'unknown') or
                not isinstance(item.get('date'), str) or len(item['date']) > 100 or
                not isinstance(item.get('quality_reason'), str) or not item['quality_reason'].strip() or
                not isinstance(item.get('reason'), str) or not item['reason'].strip() or
                not isinstance(item.get('fit'), str) or not item['fit'].strip() or
                not isinstance(item.get('evidence'), str) or not item['evidence'].strip() or
                not isinstance(item.get('caveat'), str)):
            raise ValueError('model returned invalid source review item')
    return result


def parse_source_comparison(text, source_count):
    try:
        result = json.loads(text)
    except json.JSONDecodeError as error:
        raise ValueError('model returned invalid source comparison JSON') from error
    if not isinstance(result, dict):
        raise ValueError('model returned invalid source comparison object')
    for key in ('summary', 'agreements', 'differences', 'gaps', 'timeline', 'source_notes'):
        if key not in result:
            raise ValueError('model returned incomplete source comparison')
    if not isinstance(result['summary'], str) or not result['summary'].strip():
        raise ValueError('model returned incomplete comparison summary')
    for key in ('agreements', 'differences', 'gaps'):
        if not isinstance(result[key], list) or len(result[key]) > 12 or any(
                not isinstance(item, str) or not item.strip() for item in result[key]):
            raise ValueError('model returned invalid comparison list')
    timeline = result['timeline']
    if not isinstance(timeline, list) or len(timeline) > 20:
        raise ValueError('model returned invalid comparison timeline')
    for item in timeline:
        if (not isinstance(item, dict) or not isinstance(item.get('date'), str) or
                not item['date'].strip() or not isinstance(item.get('event'), str) or
                not item['event'].strip() or not isinstance(item.get('source_indices'), list) or
                not item['source_indices'] or len(item['source_indices']) > source_count or
                any(not isinstance(index, int) or not 0 <= index < source_count
                    for index in item['source_indices'])):
            raise ValueError('model returned invalid comparison timeline item')
    notes = result['source_notes']
    if not isinstance(notes, list) or len(notes) > source_count:
        raise ValueError('model returned invalid source comparison notes')
    for item in notes:
        if (not isinstance(item, dict) or not isinstance(item.get('source_index'), int) or
                not 0 <= item['source_index'] < source_count or
                not isinstance(item.get('note'), str) or not item['note'].strip() or
                not isinstance(item.get('caveat'), str)):
            raise ValueError('model returned invalid source comparison note')
    return result

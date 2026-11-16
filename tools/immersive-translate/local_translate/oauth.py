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

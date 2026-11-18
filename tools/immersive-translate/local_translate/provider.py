"""Account lifecycle and subscription translation, without any agent tools."""

import base64
import hashlib
import secrets
import threading
import time
import uuid
from pathlib import Path
from urllib.error import HTTPError

from .oauth import build_authorization_url, validate_callback
from .transport import OAuthTransport


class SignInRequired(Exception):
    pass


class ChatGptProvider:
    def __init__(self, store, host_id_path: Path, transport=None, now=None):
        self.store = store
        self.host_id_path = Path(host_id_path)
        self.transport = transport if transport is not None else OAuthTransport()
        self.now = now if now is not None else time.time
        self.lock = threading.RLock()
        self.pending = None
        self.catalog = None

    def _host_id(self):
        self.host_id_path.parent.mkdir(parents=True, exist_ok=True)
        if not self.host_id_path.exists():
            self.host_id_path.write_text('urn:uuid:' + str(uuid.uuid4()), encoding='ascii')
        return self.host_id_path.read_text(encoding='ascii').strip()

    def begin(self, redirect_uri):
        state = secrets.token_urlsafe(32)
        nonce = secrets.token_urlsafe(32)
        verifier = secrets.token_urlsafe(64)
        challenge = base64.urlsafe_b64encode(
            hashlib.sha256(verifier.encode('ascii')).digest(),
        ).decode('ascii').rstrip('=')
        with self.lock:
            existing = self.store.load()
            self.pending = {'state': state, 'nonce': nonce, 'verifier': verifier,
                            'redirect_uri': redirect_uri, 'started': self.now(),
                            'client_id': existing['client_id'] if existing else None,
                            'subject': existing['subject'] if existing else None}
        hint = existing.get('account', '') if existing else ''
        return build_authorization_url(
            redirect_uri, self._host_id(), state, nonce, challenge,
            issued_client_id=existing['client_id'] if existing else None,
            login_hint=hint if '@' in hint else None,
        )

    def complete(self, query):
        with self.lock:
            pending = self.pending
            if pending is None or self.now() - pending['started'] > 600:
                self.pending = None
                raise ValueError('Authorization has expired')
            code, client_id = validate_callback(query, pending['state'], pending['client_id'])
            self.pending = None  # One-time code/state, even if the exchange fails.
        tokens = self.transport.exchange(client_id, code, pending['verifier'], pending['redirect_uri'])
        scopes = set(tokens.get('scope', '').split())
        if 'chatgpt.tokens.use.direct' not in scopes:
            raise ValueError('Direct subscription inference scope was not granted')
        claims = self.transport.validate_id_token(tokens['id_token'], client_id, pending['nonce'])
        if pending['subject'] and claims['sub'] != pending['subject']:
            raise ValueError('Returning sign-in changed account identity')
        if not tokens.get('access_token') or not tokens.get('refresh_token'):
            raise ValueError('Missing OAuth access or refresh token')
        expiry = int(tokens['expires_in'])
        if expiry <= 0:
            raise ValueError('Invalid OAuth expiry')
        record = {'client_id': client_id, 'subject': claims['sub'],
                  'account': claims.get('email') or claims['sub'],
                  'nonce': pending['nonce'], 'access_token': tokens['access_token'],
                  'refresh_token': tokens['refresh_token'],
                  'expires_at': self.now() + expiry}
        with self.lock:
            self.store.save(record)
            self.catalog = None
        return {'signed_in': True, 'account': record['account']}

    def status(self):
        with self.lock:
            record = self.store.load()
        return {'signed_in': bool(record and record.get('access_token') and record.get('refresh_token')),
                'account': record['account'] if record else None}

    def _invalidate_session(self, record):
        self.store.save({key: record[key] for key in ('client_id', 'subject', 'account')})
        self.catalog = None

    def _access(self):
        with self.lock:
            record = self.store.load()
            if not record or not record.get('refresh_token'):
                raise SignInRequired('Please sign in with ChatGPT')
            if record['expires_at'] > self.now() + 60:
                return record['access_token']
            try:
                updated = self.transport.refresh(record['client_id'], record['refresh_token'])
            except HTTPError as error:
                if error.code in (400, 401):
                    self._invalidate_session(record)
                    raise SignInRequired('ChatGPT authorization expired') from error
                raise
            if updated.get('scope') and 'chatgpt.tokens.use.direct' not in updated['scope'].split():
                self._invalidate_session(record)
                raise SignInRequired('ChatGPT authorization scope expired')
            if not updated.get('access_token') or not updated.get('refresh_token'):
                raise ValueError('Incomplete OAuth refresh response')
            expiry = int(updated['expires_in'])
            if expiry <= 0:
                raise ValueError('Invalid OAuth refresh expiry')
            if updated.get('id_token'):
                claims = self.transport.validate_refreshed_id_token(
                    updated['id_token'], record['client_id'], record['subject'], record['nonce'],
                )
                if claims['sub'] != record['subject']:
                    raise ValueError('OAuth refresh changed account identity')
            record.update({'access_token': updated['access_token'],
                           'refresh_token': updated['refresh_token'],
                           'expires_at': self.now() + expiry})
            self.store.save(record)
            return record['access_token']

    def _invalidate_if_current(self, access):
        with self.lock:
            current = self.store.load()
            if current and current.get('access_token') == access:
                self._invalidate_session(current)

    def models(self):
        access = self._access()
        with self.lock:
            if self.catalog and self.catalog['access'] == access and self.catalog['until'] > self.now():
                return list(self.catalog['models'])
        try:
            offered = self.transport.list_models(access)
        except HTTPError as error:
            if error.code == 401:
                self._invalidate_if_current(access)
                raise SignInRequired('ChatGPT authorization expired') from error
            raise
        choices = [item['slug'] for item in offered
                   if isinstance(item, dict) and item.get('visibility') == 'list'
                   and isinstance(item.get('slug'), str) and item['slug'].startswith('gpt-')]
        with self.lock:
            self.catalog = {'access': access, 'until': self.now() + 300, 'models': choices}
        return list(choices)

    def translate(self, texts, model=None):
        if (not isinstance(texts, list) or not 1 <= len(texts) <= 8 or
                any(not isinstance(text, str) or not text.strip() or len(text) > 1500 for text in texts)
                or sum(len(text) for text in texts) > 5000):
            raise ValueError('Invalid translation size')
        choices = self.models()
        if not choices:
            raise ValueError('No GPT model is offered to this account')
        selected = model or next((preferred for preferred in ('gpt-6.1-terra', 'gpt-6.1-sol')
                                  if preferred in choices), choices[0])
        if selected not in choices:
            raise ValueError('Selected model not offered to this account')
        access = self._access()
        try:
            return self.transport.translate(access, selected, texts)
        except HTTPError as error:
            if error.code == 401:
                self._invalidate_if_current(access)
                raise SignInRequired('ChatGPT authorization expired') from error
            raise

    def understand(self, page, model=None):
        if (not isinstance(page, dict) or
                not isinstance(page.get('title'), str) or len(page['title']) > 500 or
                not isinstance(page.get('url'), str) or len(page['url']) > 2048 or
                not isinstance(page.get('content'), str) or not page['content'].strip() or
                len(page['content']) > 20000):
            raise ValueError('Invalid webpage context')
        choices = self.models()
        if not choices:
            raise ValueError('No GPT model is offered to this account')
        selected = model or next((preferred for preferred in ('gpt-6.1-terra', 'gpt-6.1-sol')
                                  if preferred in choices), choices[0])
        if selected not in choices:
            raise ValueError('Selected model not offered to this account')
        access = self._access()
        try:
            return self.transport.understand(access, selected, page)
        except HTTPError as error:
            if error.code == 401:
                self._invalidate_if_current(access)
                raise SignInRequired('ChatGPT authorization expired') from error
            raise

    def answer(self, page, question, selection='', history=None, model=None, mode='answer'):
        history = [] if history is None else history
        if (not isinstance(page, dict) or
                not isinstance(page.get('title'), str) or len(page['title']) > 500 or
                not isinstance(page.get('url'), str) or len(page['url']) > 2048 or
                not isinstance(page.get('content'), str) or not page['content'].strip() or
                len(page['content']) > 20000 or not isinstance(question, str) or
                not question.strip() or len(question) > 2000 or not isinstance(selection, str) or
                len(selection) > 5000 or not isinstance(history, list) or len(history) > 8 or
                any(not isinstance(item, dict) or not isinstance(item.get('question'), str) or
                    not isinstance(item.get('answer'), str) for item in history) or
                mode not in ('answer', 'explain', 'simplify')):
            raise ValueError('Invalid webpage answer context')
        choices = self.models()
        if not choices:
            raise ValueError('No GPT model is offered to this account')
        selected = model or next((preferred for preferred in ('gpt-6.1-terra', 'gpt-6.1-sol')
                                  if preferred in choices), choices[0])
        if selected not in choices:
            raise ValueError('Selected model not offered to this account')
        access = self._access()
        try:
            return self.transport.answer(access, selected, page, question, selection, history, mode)
        except HTTPError as error:
            if error.code == 401:
                self._invalidate_if_current(access)
                raise SignInRequired('ChatGPT authorization expired') from error
            raise

    def research_plan(self, page, model=None):
        if (not isinstance(page, dict) or
                not isinstance(page.get('title'), str) or len(page['title']) > 500 or
                not isinstance(page.get('url'), str) or len(page['url']) > 2048 or
                not isinstance(page.get('content'), str) or not page['content'].strip() or
                len(page['content']) > 20000):
            raise ValueError('Invalid webpage context')
        choices = self.models()
        if not choices:
            raise ValueError('No GPT model is offered to this account')
        selected = model or next((preferred for preferred in ('gpt-6.1-terra', 'gpt-6.1-sol')
                                  if preferred in choices), choices[0])
        if selected not in choices:
            raise ValueError('Selected model not offered to this account')
        access = self._access()
        try:
            return self.transport.research_plan(access, selected, page)
        except HTTPError as error:
            if error.code == 401:
                self._invalidate_if_current(access)
                raise SignInRequired('ChatGPT authorization expired') from error
            raise

    def review_sources(self, page, model=None):
        if (not isinstance(page, dict) or
                not isinstance(page.get('title'), str) or len(page['title']) > 500 or
                not isinstance(page.get('url'), str) or len(page['url']) > 2048 or
                not isinstance(page.get('content'), str) or not page['content'].strip() or
                len(page['content']) > 20000 or not isinstance(page.get('links'), list) or
                not page['links'] or len(page['links']) > 40 or
                any(not isinstance(link, dict) or not isinstance(link.get('text'), str) or
                    not isinstance(link.get('href'), str) for link in page['links'])):
            raise ValueError('Invalid search results context')
        choices = self.models()
        if not choices:
            raise ValueError('No GPT model is offered to this account')
        selected = model or next((preferred for preferred in ('gpt-6.1-terra', 'gpt-6.1-sol')
                                  if preferred in choices), choices[0])
        if selected not in choices:
            raise ValueError('Selected model not offered to this account')
        access = self._access()
        try:
            return self.transport.review_sources(access, selected, page)
        except HTTPError as error:
            if error.code == 401:
                self._invalidate_if_current(access)
                raise SignInRequired('ChatGPT authorization expired') from error
            raise

    def compare_sources(self, sources, model=None):
        if (not isinstance(sources, list) or not 1 < len(sources) <= 3 or
                any(not isinstance(source, dict) or
                    not isinstance(source.get('title'), str) or len(source['title']) > 500 or
                    not isinstance(source.get('url'), str) or len(source['url']) > 2048 or
                    not isinstance(source.get('content'), str) or not source['content'].strip() or
                    len(source['content']) > 8000 for source in sources) or
                sum(len(source['content']) for source in sources) > 24000):
            raise ValueError('Invalid source comparison context')
        choices = self.models()
        if not choices:
            raise ValueError('No GPT model is offered to this account')
        selected = model or next((preferred for preferred in ('gpt-6.1-terra', 'gpt-6.1-sol')
                                  if preferred in choices), choices[0])
        if selected not in choices:
            raise ValueError('Selected model not offered to this account')
        access = self._access()
        try:
            return self.transport.compare_sources(access, selected, sources)
        except HTTPError as error:
            if error.code == 401:
                self._invalidate_if_current(access)
                raise SignInRequired('ChatGPT authorization expired') from error
            raise

    def logout(self):
        with self.lock:
            record = self.store.load()
            if record:
                self._invalidate_session(record)
            self.pending = None
        if not record or not record.get('refresh_token'):
            return True
        try:
            return self.transport.revoke(record['client_id'], record['refresh_token'])
        except Exception:
            return False  # Local grant is gone; remote revocation was not confirmed.

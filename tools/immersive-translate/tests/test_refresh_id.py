import time
import unittest
from types import SimpleNamespace

import jwt
from cryptography.hazmat.primitives.asymmetric import rsa

from local_translate.oauth import AUTH
from local_translate.transport import OAuthTransport


class RefreshIdentityTests(unittest.TestCase):
    def test_refreshed_id_token_keeps_same_subject_and_checks_optional_nonce(self):
        key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
        transport = OAuthTransport()
        transport.jwks = SimpleNamespace(
            get_signing_key_from_jwt=lambda token: SimpleNamespace(key=key.public_key()),
        )
        claims = {'iss': AUTH, 'aud': 'issued', 'sub': 'account-1',
                  'iat': int(time.time()), 'exp': int(time.time()) + 300}
        token = jwt.encode(claims, key, algorithm='RS256')
        self.assertEqual(transport.validate_refreshed_id_token(token, 'issued', 'account-1', 'old-nonce')['sub'], 'account-1')
        with self.assertRaises(ValueError):
            transport.validate_refreshed_id_token(token, 'issued', 'account-2', 'old-nonce')
        with self.assertRaises(ValueError):
            other_nonce = jwt.encode({**claims, 'nonce': 'wrong'}, key, algorithm='RS256')
            transport.validate_refreshed_id_token(other_nonce, 'issued', 'account-1', 'old-nonce')
        with self.assertRaises(jwt.PyJWTError):
            transport.validate_refreshed_id_token(token, 'other-client', 'account-1', 'old-nonce')


if __name__ == '__main__':
    unittest.main()

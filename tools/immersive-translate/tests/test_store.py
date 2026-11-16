import tempfile
import unittest
from pathlib import Path

from local_translate.auth import DpapiStore


class DpapiStoreTests(unittest.TestCase):
    def test_roundtrip_is_user_bound_encrypted_and_delete_works(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'auth.dpapi'
            store = DpapiStore(path)
            record = {'access_token': 'test-only-secret', 'client_id': 'oaiapp_test'}
            store.save(record)
            self.assertEqual(store.load(), record)
            self.assertNotIn(b'test-only-secret', path.read_bytes())
            store.clear()
            self.assertIsNone(store.load())


if __name__ == '__main__':
    unittest.main()

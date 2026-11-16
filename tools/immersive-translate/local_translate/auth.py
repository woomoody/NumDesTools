"""Windows DPAPI storage. No OAuth credential goes into the extension."""

import json
import os
import tempfile
from pathlib import Path

import win32crypt


class DpapiStore:
    def __init__(self, path: Path):
        self.path = Path(path)

    def load(self):
        if not self.path.is_file():
            return None
        _, plaintext = win32crypt.CryptUnprotectData(self.path.read_bytes(), None, None, None, 0)
        return json.loads(plaintext.decode('utf-8'))

    def save(self, record):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        ciphertext = win32crypt.CryptProtectData(
            json.dumps(record, ensure_ascii=False).encode('utf-8'),
            'Immersive Translate Local', None, None, None, 0,
        )
        name = None
        try:
            with tempfile.NamedTemporaryFile(dir=self.path.parent, delete=False) as file:
                name = file.name
                file.write(ciphertext)
            os.replace(name, self.path)
        finally:
            if name and os.path.exists(name):
                os.unlink(name)

    def clear(self):
        self.path.unlink(missing_ok=True)

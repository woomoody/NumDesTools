"""Exercise the installed entrypoint as a separate process, with isolated state."""

import json
import socket
import subprocess
import sys
import tempfile
import time
import unittest
from pathlib import Path
from urllib.parse import parse_qs, urlsplit
from urllib.request import Request, urlopen

from local_translate.server import EXTENSION_ORIGIN

SCRATCH = Path.home() / 'AppData/Local/hermes/cache/scratch'


class RealLaunchTests(unittest.TestCase):
    def test_service_starts_and_issues_real_authorization_url_without_credentials(self):
        SCRATCH.mkdir(parents=True, exist_ok=True)
        with socket.socket() as probe:
            probe.bind(('127.0.0.1', 0))
            port = probe.getsockname()[1]
        with tempfile.TemporaryDirectory(dir=SCRATCH) as state:
            process = subprocess.Popen(
                [sys.executable, str(Path(__file__).resolve().parents[1] / 'launch.pyw'), '--port', str(port),
                 '--data-dir', state],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            )
            try:
                base = f'http://127.0.0.1:{port}'
                for _ in range(50):
                    if process.poll() is not None:
                        self.fail('Companion exited before health check')
                    try:
                        with urlopen(base + '/health', timeout=0.3) as response:
                            self.assertTrue(json.load(response)['ready'])
                        break
                    except OSError:
                        time.sleep(0.1)
                else:
                    self.fail('Companion never became ready')
                def post(path):
                    request = Request(base + path, data=b'{}', headers={
                        'Origin': EXTENSION_ORIGIN, 'Content-Type': 'application/json',
                    })
                    with urlopen(request, timeout=3) as response:
                        return json.load(response)
                self.assertFalse(post('/status')['signed_in'])
                fields = parse_qs(urlsplit(post('/auth/start')['url']).query)
                self.assertEqual(fields['client_id'], ['dynamic_agent_client'])
                self.assertEqual(fields['redirect_uri'], [base + '/auth/callback'])
                self.assertFalse((Path(state) / 'auth.dpapi').exists())
            finally:
                process.terminate()
                try:
                    process.wait(timeout=5)
                except subprocess.TimeoutExpired:
                    process.kill()
                    process.wait(timeout=5)


if __name__ == '__main__':
    unittest.main()

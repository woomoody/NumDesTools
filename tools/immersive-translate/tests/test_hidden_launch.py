"""Start the real companion invisibly via WSH, using isolated state and port."""

import json
import re
import socket
import subprocess
import sys
import tempfile
import time
import unittest
from pathlib import Path
from urllib.request import urlopen


ROOT = Path(__file__).resolve().parents[1]
SCRATCH = Path.home() / 'AppData/Local/hermes/cache/scratch'
WSCRIPT = Path('C:/Windows/System32/wscript.exe')


@unittest.skipUnless(WSCRIPT.is_file(), 'Windows Script Host is not available')
class HiddenLaunchTests(unittest.TestCase):
    def test_silent_launcher_is_independent_and_idempotent(self):
        launcher = ROOT / 'start-hidden.vbs'
        self.assertTrue(launcher.is_file(), 'Silent startup entry is missing')
        with socket.socket() as probe:
            probe.bind(('127.0.0.1', 0))
            port = probe.getsockname()[1]
        SCRATCH.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=SCRATCH) as state:
            pid = None
            try:
                for _ in range(2):
                    started = subprocess.run(
                        [str(WSCRIPT), '//B', '//Nologo', str(launcher), str(port), state],
                        capture_output=True, timeout=8, check=False,
                    )
                    self.assertEqual(started.returncode, 0, started.stderr.decode(errors='replace'))
                    for _ in range(60):
                        try:
                            with urlopen(f'http://127.0.0.1:{port}/health', timeout=.25) as response:
                                self.assertTrue(json.load(response)['ready'])
                            break
                        except OSError:
                            time.sleep(.1)
                    else:
                        self.fail('Invisible companion never became healthy')
                    listeners = []
                    netstat = subprocess.check_output(['netstat', '-ano', '-p', 'tcp'], timeout=8)
                    for line in netstat.decode('ascii', errors='ignore').splitlines():
                        parts = line.split()
                        if (len(parts) == 5 and parts[1] == f'127.0.0.1:{port}'
                                and parts[3] == 'LISTENING' and re.fullmatch(r'\d+', parts[4])):
                            listeners.append(int(parts[4]))
                    self.assertEqual(len(listeners), 1)
                    if pid is None:
                        pid = listeners[0]
                    else:
                        self.assertEqual(listeners[0], pid, 'Second launch spawned another server')
                command = subprocess.run([
                    'pwsh', '-NoProfile', '-Command',
                    f'(Get-CimInstance Win32_Process -Filter "ProcessId={pid}").CommandLine',
                ], capture_output=True, text=True, timeout=8, check=True)
                self.assertIn('launch.pyw', command.stdout)
                self.assertIn(state, command.stdout)
                console = subprocess.run([
                    sys.executable, '-c',
                    'import ctypes,sys; k=ctypes.windll.kernel32;'
                    'attached=k.AttachConsole(int(sys.argv[1]));'
                    'print(int(bool(attached)));'
                    'k.FreeConsole() if attached else None', str(pid),
                ], capture_output=True, text=True, timeout=8, check=True,
                   creationflags=subprocess.DETACHED_PROCESS)
                self.assertEqual(console.stdout.strip(), '0',
                                 'The listening process unexpectedly owns a console window')
            finally:
                if pid is not None:
                    subprocess.run(['taskkill', '/PID', str(pid), '/F'],
                                   capture_output=True, timeout=8, check=False)


if __name__ == '__main__':
    unittest.main()

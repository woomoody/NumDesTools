"""Run built-in Windows OCR in a hidden, bounded child process."""
import base64
import json
import os
from pathlib import Path
import subprocess


class OcrUnavailable(RuntimeError):
    """Windows OCR failed or no supported recognition language is installed."""


def recognize_image(image):
    if not isinstance(image, bytes) or not 0 < len(image) <= 8 * 1024 * 1024:
        raise ValueError('Invalid image size')
    if os.name != 'nt':
        raise OcrUnavailable('Windows OCR is only available on Windows')
    script = Path(__file__).with_suffix('.ps1')
    try:
        process = subprocess.run(
            ['powershell.exe', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
             '-File', str(script)], input=base64.b64encode(image), capture_output=True,
            timeout=30, creationflags=subprocess.CREATE_NO_WINDOW, check=True,
        )
        return json.loads(process.stdout.decode('utf-8-sig'))
    except (OSError, subprocess.SubprocessError, ValueError) as error:
        raise OcrUnavailable('Windows OCR could not recognize this image') from error

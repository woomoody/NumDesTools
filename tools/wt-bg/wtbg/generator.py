"""Generate background images through lazycreat, with LiteLLM fallback."""

from __future__ import annotations

import base64
import json
import os
import secrets
import shutil
import subprocess
import sys
import tempfile
import re
from pathlib import Path

from PIL import Image
import requests

from wtbg.keys import request_with_fallback

DEFAULT_BASE = "https://litellm.solotopia.net/v1"
DEFAULT_MODEL = "gpt-image-2"
DEFAULT_SIZE = "2304x1728"
DEFAULT_LAZYCREAT_SIZE = "2K Landscape"
LAZYCREAT_PROJECT = r"C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\lazycreat"
LAZYCREAT_TIMEOUT = 330
LAZYCREAT_DOWNLOAD_FAILURE = 3
_SECRET_RE = re.compile(r"(?:sk-|Bearer\s+)[A-Za-z0-9_.-]+", re.IGNORECASE)


def _valid_png(path: Path) -> bool:
    try:
        with Image.open(path) as image:
            if image.format != "PNG" or image.width < 1 or image.height < 1:
                return False
            image.verify()
    except (OSError, SyntaxError):
        return False
    return True


def _safe_subprocess_text(value: bytes | str | None) -> str:
    if value is None:
        return ""
    text = value.decode(errors="replace") if isinstance(value, bytes) else value
    return _SECRET_RE.sub("[REDACTED]", text).strip()[-2000:]


def _generate_via_lazycreat(
    prompt: str, dest_dir: Path, model: str | None, size: str
) -> str | None:
    if os.environ.get("LAZYCREAT_WTBG") == "0":
        return None

    request_dir = Path(tempfile.mkdtemp(prefix="wtbg-lazycreat-"))
    output_dir = request_dir / "output"
    request_path = request_dir / "request.json"
    request = {
        "version": 1,
        "kind": "image",
        "prompt": prompt,
        "reference_images": [],
        "parameters": {"size": size},
        "count": 1,
        "output_dir": str(output_dir),
    }
    if model:
        request["model"] = model
    try:
        request_path.write_text(json.dumps(request), encoding="utf-8")
        subprocess.run(
            [
                "uv",
                "run",
                "--project",
                LAZYCREAT_PROJECT,
                "python",
                "-m",
                "lazycreat.backend",
                "--request",
                str(request_path),
            ],
            check=True,
            capture_output=True,
            timeout=LAZYCREAT_TIMEOUT,
        )
        images = [path for path in output_dir.rglob("*.png") if _valid_png(path)]
        if len(images) != 1:
            raise ValueError("lazycreat output count")
        dest_dir.mkdir(parents=True, exist_ok=True)
        dest = dest_dir / f"lazycreat-{secrets.token_hex(4)}.png"
        shutil.copyfile(images[0], dest)
        return dest.name
    except subprocess.SubprocessError as error:
        code = getattr(error, "returncode", None)
        stdout = _safe_subprocess_text(getattr(error, "output", None))
        stderr = _safe_subprocess_text(getattr(error, "stderr", None))
        if code == LAZYCREAT_DOWNLOAD_FAILURE:
            raise RuntimeError(
                f"lazycreat download failed (exit={code}): {stderr}"
            ) from error
        details = [f"lazycreat fallback: generation failed (exit={code})"]
        if stdout:
            details.append(f"stdout: {stdout}")
        if stderr:
            details.append(f"stderr: {stderr}")
        print("\n".join(details), file=sys.stderr)
        return None
    except (OSError, ValueError) as error:
        print(f"lazycreat fallback: generation failed ({error})", file=sys.stderr)
        return None
    finally:
        shutil.rmtree(request_dir, ignore_errors=True)


def generate_image(
    prompt: str,
    dest_dir: str,
    api_key: str | None = None,
    base_url: str = DEFAULT_BASE,
    model: str = DEFAULT_MODEL,
    size: str | None = None,
    lazycreat_model: str | None = None,
) -> str:
    api_size = DEFAULT_SIZE if size is None else size
    lazycreat_size = DEFAULT_LAZYCREAT_SIZE if size is None else size
    lazycreat_name = _generate_via_lazycreat(
        prompt, Path(dest_dir), lazycreat_model, lazycreat_size
    )
    if lazycreat_name is not None:
        return lazycreat_name

    body = {"model": model, "prompt": prompt, "n": 1, "size": api_size}

    def _call(k: str) -> requests.Response:
        return requests.post(
            f"{base_url}/images/generations",
            json=body,
            headers={"Authorization": f"Bearer {k}"},
            timeout=300,
        )

    resp = request_with_fallback(_call, [api_key] if api_key else None)
    b64 = resp.json()["data"][0]["b64_json"]
    dest = Path(dest_dir) / f"litellm-{secrets.token_hex(4)}.png"
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_bytes(base64.b64decode(b64))
    return dest.name

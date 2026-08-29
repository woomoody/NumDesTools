"""Generate background images via the LiteLLM gateway.

lazycreat (browser automation) was removed from the scheduled flow: it failed
every unattended run (hidden DOM duplicates, model ignoring size, GBK-mangled
diagnostics). The gateway honors size (verified 2304x1728) and needs no
browser session. lazycreat remains a standalone manual tool in tools/lazycreat.
"""

from __future__ import annotations

import base64
import secrets
from pathlib import Path

import requests

from wtbg.keys import request_with_fallback

DEFAULT_BASE = "https://litellm.solotopia.net/v1"
DEFAULT_MODEL = "gpt-image-2"
DEFAULT_SIZE = "2304x1728"  # 2K landscape; gateway honors it (verified)


def generate_image(
    prompt: str,
    dest_dir: str,
    api_key: str | None = None,
    base_url: str = DEFAULT_BASE,
    model: str = DEFAULT_MODEL,
    size: str = DEFAULT_SIZE,
) -> str:
    body = {"model": model, "prompt": prompt, "n": 1, "size": size}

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

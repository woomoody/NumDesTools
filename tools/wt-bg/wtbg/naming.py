"""Vision-based image naming + feature tagging via the gateway (gemini-2.5-pro).

Each image: one vision call → a filename slug + 3-5 feature tags. Used at
library-add / rename time so state keys are human-readable and we get tags
for the preference summary without a second pass.
"""

from __future__ import annotations
import base64
import json
import re
from io import BytesIO
from pathlib import Path

import requests
from PIL import Image

from wtbg.keys import request_with_fallback

DEFAULT_BASE = "https://litellm.solotopia.net/v1"
DEFAULT_MODEL = "gemini-3.1-pro-preview-customtools"
_MAX_IMAGE_DIMENSION = 1024
_JPEG_QUALITY = 82

_MIME = {
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "webp": "image/webp",
}

_PROMPT = (
    "Describe this wallpaper image. Return ONLY JSON, no prose: "
    '{"slug":"2-4 lowercase hyphenated words describing the content",'
    '"tags":["3-5 lowercase single-word feature tags"]}'
)


def _parse(content: str) -> dict:
    # tolerate ```json fences and surrounding prose
    m = re.search(r"\{.*\}", content, re.S)
    if not m:
        return {"slug": "image", "tags": []}
    try:
        return json.loads(m.group(0))
    except json.JSONDecodeError:
        return {"slug": "image", "tags": []}


def describe_image(
    path: str,
    api_key: str | None = None,
    base_url: str = DEFAULT_BASE,
    model: str = DEFAULT_MODEL,
) -> dict:
    """Return {'slug': str, 'tags': [str]} for the image at path."""
    with Image.open(path) as image:
        image.thumbnail((_MAX_IMAGE_DIMENSION, _MAX_IMAGE_DIMENSION))
        encoded = BytesIO()
        image.convert("RGB").save(
            encoded,
            format="JPEG",
            quality=_JPEG_QUALITY,
            optimize=True,
        )
    url = f"data:image/jpeg;base64,{base64.b64encode(encoded.getvalue()).decode()}"

    def _call(k: str) -> requests.Response:
        return requests.post(
            f"{base_url}/chat/completions",
            headers={"Authorization": f"Bearer {k}"},
            json={
                "model": model,
                "messages": [
                    {
                        "role": "user",
                        "content": [
                            {"type": "text", "text": _PROMPT},
                            {"type": "image_url", "image_url": {"url": url}},
                        ],
                    }
                ],
            },
            timeout=180,
        )

    resp = request_with_fallback(_call, [api_key] if api_key else None)
    content = resp.json()["choices"][0]["message"]["content"]
    return _parse(content)

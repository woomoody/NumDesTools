"""LiteLLM key 故障转移链：cent → 休眠 → 车厘子。

cent 是日常主用 key，月度预算有限，超了会全端点返回 429。
遇到 429 就按顺序换下一个 key 重试，不用手动改代码/等预算重置。
"""

from __future__ import annotations

import requests
import os

FALLBACK_KEYS = [
    key.strip()
    for key in os.environ.get("WT_BG_FALLBACK_KEYS", "").split(",")
    if key.strip()
]


def request_with_fallback(make_request, keys: list[str] | None = None):
    """按 keys（默认 FALLBACK_KEYS）顺序尝试；某个 key 返回 429（预算/限流）就换下一个。

    make_request: Callable[[str], requests.Response]，参数是 api_key。
    全部 key 都失败时，抛最后一次的 HTTPError（4xx/5xx）或原始异常。
    """
    last_exc: Exception | None = None
    for key in keys or FALLBACK_KEYS:
        try:
            resp = make_request(key)
        except requests.exceptions.RequestException as e:
            last_exc = e
            continue
        if getattr(resp, "status_code", 200) == 429:
            last_exc = requests.exceptions.HTTPError(
                f"429 on key ...{key[-6:]}", response=resp
            )
            continue
        resp.raise_for_status()
        return resp
    if last_exc is None:
        # 空key链：循环一次都没跑。以前是 assert 崩溃且消息为空，
        # 把调用方日志里的真实原因吞成了 '  ! name xx, kept: '。
        raise RuntimeError(
            "no LiteLLM keys configured (set LITELLM_KEY or WT_BG_FALLBACK_KEYS)"
        )
    raise last_exc

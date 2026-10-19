"""对照：同一任务守门开/关各跑 N 次，汇总真实 token、轮数、答案是否正确。

只做解析与汇总，不负责切换 hook（切换见 run_compare.ps1）。
"""

import json
import statistics

USAGE_FIELDS = (
    "input_tokens",
    "output_tokens",
    "cache_read_input_tokens",
    "cache_creation_input_tokens",
)


def parse_result(text, expected=None):
    """解析 `claude -p --output-format json` 的一次输出。"""
    data = json.loads(text)
    usage = data.get("usage") or {}
    total = sum(int(usage.get(k) or 0) for k in USAGE_FIELDS)
    answer = data.get("result") or ""
    return {
        "total_tokens": total,
        "turns": int(data.get("num_turns") or 0),
        "correct": expected is not None and expected in answer,
        "answer": answer,
    }


def summarize(runs):
    """汇总一组运行：平均 token、平均轮数、正确率。"""
    return {
        "n": len(runs),
        "mean_tokens": statistics.mean(r["total_tokens"] for r in runs),
        "mean_turns": statistics.mean(r["turns"] for r in runs),
        "correct_rate": sum(1 for r in runs if r["correct"]) / len(runs),
    }

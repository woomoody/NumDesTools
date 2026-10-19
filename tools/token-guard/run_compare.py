"""对照运行器：守门开/关各跑 N 次同一任务，输出汇总。

用法：python run_compare.py <任务文件> <期望答案> [次数=3]
- 守门关：临时从 settings.json 去掉 token-guard 的 PreToolUse 条目
- 守门开：保持 settings.json 原样
- 无论成功失败，结束后都会恢复 settings.json
"""

import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

import compare

SETTINGS = Path.home() / ".claude" / "settings.json"
BACKUP = SETTINGS.with_suffix(".json.compare-bak")
OUT_DIR = Path.home() / "Documents" / "tmp" / "token-guard-compare"

# 不指定工具：让模型自己选 Read/Grep/Bash，才是守门的真实使用场景
PROMPT = (
    "文件 {path} 里有一行包含标记 TOKEN_ANCHOR，"
    "请找出它并只回答该行的完整内容（包含 TOKEN_ANCHOR 那个标记）。"
)


def without_guard(settings):
    """返回去掉 token-guard 条目的 settings 副本。"""
    pre = settings.get("hooks", {}).get("PreToolUse", [])
    settings["hooks"]["PreToolUse"] = [e for e in pre if "token-guard" not in json.dumps(e, ensure_ascii=False)]
    return settings


def claude_cmd():
    # Windows 上 claude 无后缀的是 shell 脚本，subprocess 只能执行 .cmd/.exe
    return shutil.which("claude.cmd") or shutil.which("claude") or "claude"


def run_once(path, expected, mode="block"):
    env = dict(os.environ, TOKEN_GUARD_MODE=mode)
    proc = subprocess.run(
        [claude_cmd(), "-p", PROMPT.format(path=path), "--output-format", "json"],
        capture_output=True,
        text=True,
        encoding="utf-8",
        stdin=subprocess.DEVNULL,
        timeout=600,
        env=env,
    )
    return compare.parse_result(proc.stdout, expected=expected)


def run_group(label, path, expected, n, guard_on, mode="block"):
    """guard_on=False 时临时移除守门条目；结束后恢复原配置。mode 为 block 或 advise。"""
    runs = []
    if not guard_on:
        shutil.copy2(SETTINGS, BACKUP)
        try:
            settings = json.loads(SETTINGS.read_text(encoding="utf-8"))
            SETTINGS.write_text(json.dumps(without_guard(settings), ensure_ascii=False, indent=2), encoding="utf-8")
            for _ in range(n):
                runs.append(run_once(path, expected, mode))
        finally:
            shutil.move(BACKUP, SETTINGS)
    else:
        for _ in range(n):
            runs.append(run_once(path, expected, mode))
    return {"label": label, "runs": runs, "summary": compare.summarize(runs)}


def main(argv):
    if len(argv) < 3:
        print(__doc__)
        return 1
    path, expected = argv[1], argv[2]
    n = int(argv[3]) if len(argv) > 3 else 3
    groups = argv[4].split(",") if len(argv) > 4 else ["guard_off", "block", "advise"]
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    specs = {
        "guard_off": dict(guard_on=False, mode="block"),
        "block": dict(guard_on=True, mode="block"),
        "advise": dict(guard_on=True, mode="advise"),
    }
    results = [run_group(g, path, expected, n, **specs[g]) for g in groups]
    out = OUT_DIR / "result.json"
    out.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    for r in results:
        s = r["summary"]
        print(f"{r['label']}: mean_tokens={s['mean_tokens']:.0f} mean_turns={s['mean_turns']:.1f} correct={s['correct_rate']:.0%}")
    print(f"written: {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))

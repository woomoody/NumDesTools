"""token-guard：在调用前拦截超大文件的整文件读取。

用法：作为 hook 命令运行，从 stdin 读 JSON。
- 放行：exit 0
- 拦截：exit 2，原因写到 stderr（Claude Code 会把它反馈给模型）
- 工具自身出错：exit 0 放行（fail-open），并把错误写到日志和 stderr
"""

import json
import os
import sys
import tomllib
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
RULES_PATH = HERE / "rules.toml"
DEFAULT_LOG_PATH = Path.home() / "Documents" / "tmp" / "token-guard.log"


def resolve_log_path():
    # 测试通过 TOKEN_GUARD_LOG 指向临时文件，避免污染正式日志
    override = os.environ.get("TOKEN_GUARD_LOG")
    return Path(override) if override else DEFAULT_LOG_PATH


def load_rules(path=RULES_PATH):
    with open(path, "rb") as f:
        return tomllib.load(f)


def log(msg):
    # ponytail: 每次追加一行，不轮转；日志很小，够排查即可
    log_path = resolve_log_path()
    try:
        log_path.parent.mkdir(parents=True, exist_ok=True)
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(f"{datetime.now().isoformat(timespec='seconds')} {msg}\n")
    except OSError:
        pass


FULL_DUMP_CMDS = ("cat", "type", "Get-Content", "gc")


def _bash_full_dump_path(command, rules):
    """命令是整文件输出（cat/type 等，无管道裁剪）时，返回其中第一个存在的文件路径。"""
    if "|" in command or ">" in command:
        return None
    parts = command.strip().split()
    if not parts or parts[0] not in FULL_DUMP_CMDS:
        return None
    for arg in parts[1:]:
        if not arg.startswith("-") and os.path.isfile(arg):
            return arg
    return None


def decide(event, rules):
    """返回 (allow: bool, message: str)。拦截超大文件的整文件读取（Read 工具与 cat 类命令）。"""
    tool_name = event.get("tool_name")
    if tool_name in rules.get("bash_tools", []):
        command = (event.get("tool_input") or {}).get("command") or ""
        path = _bash_full_dump_path(command, rules)
        if path is None:
            return True, ""
        return _check_size(path, rules)

    if tool_name not in rules["read_tools"]:
        return True, ""

    tool_input = event.get("tool_input") or {}
    # 已经指定 offset/limit 的是有意分段读取，直接放行
    if tool_input.get("offset") is not None or tool_input.get("limit") is not None:
        return True, ""

    # Claude Code 用 file_path，Hermes 的 read_file 用 path
    path = tool_input.get("file_path") or tool_input.get("path")
    if not path:
        return True, ""
    return _check_size(path, rules)


def _check_size(path, rules):
    if not os.path.isfile(path):
        return True, ""

    with open(path, "rb") as f:
        lines = sum(1 for _ in f)
    if lines <= rules["max_lines"]:
        return True, ""

    msg = (
        f"token-guard: {path} 共 {lines} 行，超过 {rules['max_lines']} 行上限，"
        f"不允许整文件读取。请带 offset/limit 分段读取，例如 limit={rules['suggest_lines']}，"
        "先定位需要的行号再读。"
    )
    return False, msg


SNAPSHOT_PATH = Path(__file__).resolve().parents[2] / "NumDesTools.Tests" / "token_stats_history.json"
LEDGER_PATH = Path.home() / "Documents" / "tmp" / "token-guard-ledger.json"


def record_usage(day, tokens, ledger_path=None):
    """把当天本地放行/拦截的字节数累加到账本（快照落后时的实时补充）。"""
    ledger_path = ledger_path or LEDGER_PATH
    ledger = {}
    if ledger_path.exists():
        ledger = json.loads(ledger_path.read_text(encoding="utf-8"))
    ledger[day] = ledger.get(day, 0) + tokens
    ledger_path.parent.mkdir(parents=True, exist_ok=True)
    ledger_path.write_text(json.dumps(ledger, ensure_ascii=False), encoding="utf-8")


def check_usage_cap(day, limit, snapshot_path=None, ledger_path=None):
    """返回 (ok, message)。快照基线 + 本地账本取较大者；快照缺失则放行（fail-open）。"""
    snapshot_path = snapshot_path or SNAPSHOT_PATH
    ledger_path = ledger_path or LEDGER_PATH
    try:
        snap_total = 0
        if snapshot_path.exists():
            daily = json.loads(snapshot_path.read_text(encoding="utf-8")).get("daily", {})
            row = daily.get(day, {})
            snap_total = sum(row.get(k, 0) for k in ("input", "output", "cache_read", "cache_write"))
        local_total = 0
        if ledger_path.exists():
            local_total = json.loads(ledger_path.read_text(encoding="utf-8")).get(day, 0)
        used = max(snap_total, local_total)
    except (OSError, ValueError) as exc:
        log(f"ERROR usage_cap fail-open {exc!r}")
        return True, ""

    if used < limit:
        return True, ""
    return False, f"token-guard: 当天 token 用量 {used} 已达到上限 {limit}，暂停工具调用。"


def today():
    return datetime.now().strftime("%Y-%m-%d")


def estimate_tokens(event):
    # ponytail: 4 字节约 1 token 的粗估，不做真实 tokenizer；精确数字以快照为准
    path = (event.get("tool_input") or {}).get("file_path") or (event.get("tool_input") or {}).get("path")
    if not path or not os.path.isfile(path):
        return 0
    return os.path.getsize(path) // 4


def run_hook(stdin_text, rules=None):
    """hook 入口。返回进程退出码。"""
    try:
        rules = rules or load_rules()
        event = json.loads(stdin_text or "{}")
        limit = rules.get("daily_token_limit")
        if limit is not None:
            ok, msg = check_usage_cap(today(), limit)
            if not ok:
                print(msg, file=sys.stderr)
                log(f"USAGE-CAP-PAUSE {msg}")
                return 2
        allow, msg = decide(event, rules)
        if allow:
            record_usage(today(), estimate_tokens(event))
            return 0
        print(msg, file=sys.stderr)
        log(f"BLOCK {event.get('tool_name')} {msg}")
        return 2
    except Exception as exc:  # fail-open：守门自身出错不能卡住工具调用
        print(f"token-guard 出错，已放行（fail-open）：{exc!r}", file=sys.stderr)
        log(f"ERROR fail-open {exc!r}")
        return 0


def selftest():
    import tempfile

    rules = {"max_lines": 5, "read_tools": ["Read"], "suggest_lines": 2}
    with tempfile.TemporaryDirectory() as d:
        big = Path(d) / "big.txt"
        big.write_text("\n".join(str(i) for i in range(10)), encoding="utf-8")
        small = Path(d) / "small.txt"
        small.write_text("a\nb\n", encoding="utf-8")

        allow, _ = decide({"tool_name": "Read", "tool_input": {"file_path": str(big)}}, rules)
        assert allow is False, "超大整文件读取应被拦截"

        allow, _ = decide({"tool_name": "Read", "tool_input": {"file_path": str(small)}}, rules)
        assert allow is True, "小文件应放行"

        allow, _ = decide(
            {"tool_name": "Read", "tool_input": {"file_path": str(big), "offset": 0, "limit": 3}}, rules
        )
        assert allow is True, "带 offset/limit 应放行"

        allow, _ = decide({"tool_name": "Bash", "tool_input": {"command": "ls"}}, rules)
        assert allow is True, "非 Read 工具应放行"

        allow, _ = decide({"tool_name": "Read", "tool_input": {"file_path": str(Path(d) / "none")}}, rules)
        assert allow is True, "文件不存在应放行"

    assert run_hook("not json", rules) == 0, "坏输入应 fail-open 放行"
    print("selftest ok")


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "selftest":
        selftest()
        sys.exit(0)
    sys.exit(run_hook(sys.stdin.read()))

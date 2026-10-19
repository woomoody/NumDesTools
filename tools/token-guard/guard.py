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


def resolve_mode(rules):
    """block：拦截（exit 2）；advise：只给建议（additionalContext），不拦。环境变量优先，便于对照切换。"""
    return os.environ.get("TOKEN_GUARD_MODE") or rules.get("mode", "block")


def run_hook(stdin_text, rules=None):
    """hook 入口。返回进程退出码。"""
    try:
        rules = rules or load_rules()
        event = json.loads(stdin_text or "{}")
        allow, msg = decide(event, rules)
        if allow:
            return 0
        log(f"{resolve_mode(rules).upper()} {event.get('tool_name')} {msg}")
        if resolve_mode(rules) == "advise":
            print(json.dumps({"hookSpecificOutput": {"hookEventName": "PreToolUse", "additionalContext": msg}}, ensure_ascii=False))
            return 0
        print(msg, file=sys.stderr)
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

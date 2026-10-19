import json
import os
import tempfile
import unittest
import unittest.mock
from pathlib import Path

import guard

# 所有测试的日志写到临时目录，不污染 ~/Documents/tmp/token-guard.log
os.environ["TOKEN_GUARD_LOG"] = str(Path(tempfile.gettempdir()) / "token-guard-test.log")

RULES = {"max_lines": 5, "read_tools": ["Read", "read_file"], "suggest_lines": 2}


def write_lines(path, n):
    path.write_text("\n".join(str(i) for i in range(n)), encoding="utf-8")


class ClaudeCodeReadTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def test_big_full_read_blocked(self):
        big = self.dir / "big.txt"
        write_lines(big, 10)
        allow, _ = guard.decide({"tool_name": "Read", "tool_input": {"file_path": str(big)}}, RULES)
        self.assertFalse(allow)

    def test_partial_read_allowed(self):
        big = self.dir / "big.txt"
        write_lines(big, 10)
        allow, _ = guard.decide(
            {"tool_name": "Read", "tool_input": {"file_path": str(big), "offset": 0, "limit": 3}}, RULES
        )
        self.assertTrue(allow)

    def test_small_file_allowed(self):
        small = self.dir / "small.txt"
        write_lines(small, 3)
        allow, _ = guard.decide({"tool_name": "Read", "tool_input": {"file_path": str(small)}}, RULES)
        self.assertTrue(allow)

    def test_other_tool_allowed(self):
        allow, _ = guard.decide({"tool_name": "Bash", "tool_input": {"command": "ls"}}, RULES)
        self.assertTrue(allow)


class HermesReadFileTest(unittest.TestCase):
    """Hermes 的读文件工具叫 read_file，参数名是 path 而不是 file_path。"""

    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def test_big_hermes_read_blocked(self):
        big = self.dir / "big.txt"
        write_lines(big, 10)
        allow, msg = guard.decide({"tool_name": "read_file", "tool_input": {"path": str(big)}}, RULES)
        self.assertFalse(allow)
        self.assertIn(str(big), msg)

    def test_partial_hermes_read_allowed(self):
        big = self.dir / "big.txt"
        write_lines(big, 10)
        allow, _ = guard.decide(
            {"tool_name": "read_file", "tool_input": {"path": str(big), "offset": 1, "limit": 3}}, RULES
        )
        self.assertTrue(allow)


class BashCatBypassTest(unittest.TestCase):
    """cat/type/Get-Content 等命令可绕过 Read 守门，需同样拦截整文件输出。"""

    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)
        self.big = self.dir / "big.txt"
        write_lines(self.big, 10)
        self.small = self.dir / "small.txt"
        write_lines(self.small, 2)
        self.rules = dict(RULES, bash_tools=["Bash", "terminal"])

    def tearDown(self):
        self._tmp.cleanup()

    def _bash(self, cmd, tool="Bash"):
        return guard.decide({"tool_name": tool, "tool_input": {"command": cmd}}, self.rules)

    def test_cat_big_file_blocked(self):
        allow, _ = self._bash(f"cat {self.big}")
        self.assertFalse(allow)

    def test_hermes_terminal_cat_big_file_blocked(self):
        allow, _ = self._bash(f"cat {self.big}", tool="terminal")
        self.assertFalse(allow)

    def test_cat_small_file_allowed(self):
        allow, _ = self._bash(f"cat {self.small}")
        self.assertTrue(allow)

    def test_cat_with_pipe_allowed(self):
        # 管道后面已经裁剪，不是整文件输出
        allow, _ = self._bash(f"cat {self.big} | head -n 20")
        self.assertTrue(allow)

    def test_sed_range_allowed(self):
        allow, _ = self._bash(f"sed -n '1,20p' {self.big}")
        self.assertTrue(allow)

    def test_unrelated_bash_allowed(self):
        allow, _ = self._bash("git status")
        self.assertTrue(allow)


class LogPathTest(unittest.TestCase):
    """测试产生的拦截/放行记录不能写进正式日志。"""

    def test_log_path_overridable_by_env(self):
        with tempfile.TemporaryDirectory() as d:
            target = Path(d) / "custom.log"
            with unittest.mock.patch.dict(os.environ, {"TOKEN_GUARD_LOG": str(target)}):
                self.assertEqual(guard.resolve_log_path(), target)

    def test_default_log_path_when_env_unset(self):
        with unittest.mock.patch.dict(os.environ, {}):
            os.environ.pop("TOKEN_GUARD_LOG", None)
            self.assertEqual(guard.resolve_log_path(), guard.DEFAULT_LOG_PATH)



class AdviseModeTest(unittest.TestCase):
    """advise 模式：不拦截，只通过 additionalContext 给模型分段读取的建议。"""

    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)
        self.big = self.dir / "big.txt"
        write_lines(self.big, 10)
        self.rules = dict(RULES, mode="advise")

    def tearDown(self):
        self._tmp.cleanup()

    def test_advise_big_read_exits_0_with_context(self):
        import io
        payload = json.dumps({"tool_name": "Read", "tool_input": {"file_path": str(self.big)}})
        out = io.StringIO()
        with unittest.mock.patch("sys.stdout", out):
            code = guard.run_hook(payload, self.rules)
        self.assertEqual(code, 0)
        data = json.loads(out.getvalue())
        ctx = data["hookSpecificOutput"]["additionalContext"]
        self.assertIn("offset", ctx)
        self.assertEqual(data["hookSpecificOutput"]["hookEventName"], "PreToolUse")

    def test_advise_small_read_silent(self):
        import io
        small = self.dir / "small.txt"
        write_lines(small, 2)
        payload = json.dumps({"tool_name": "Read", "tool_input": {"file_path": str(small)}})
        out = io.StringIO()
        with unittest.mock.patch("sys.stdout", out):
            code = guard.run_hook(payload, self.rules)
        self.assertEqual(code, 0)
        self.assertEqual(out.getvalue(), "")

    def test_env_overrides_mode(self):
        with unittest.mock.patch.dict(os.environ, {"TOKEN_GUARD_MODE": "block"}):
            self.assertEqual(guard.resolve_mode(dict(RULES, mode="advise")), "block")

    def test_default_mode_is_block(self):
        with unittest.mock.patch.dict(os.environ, {}):
            os.environ.pop("TOKEN_GUARD_MODE", None)
            self.assertEqual(guard.resolve_mode(RULES), "block")


class ExitCodeTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)
        self.rules_path = self.dir / "rules.toml"
        self.rules_path.write_text(
            'max_lines = 5\nread_tools = ["Read", "read_file"]\nsuggest_lines = 2\n', encoding="utf-8"
        )

    def tearDown(self):
        self._tmp.cleanup()

    def _run(self, payload):
        rules = guard.load_rules(self.rules_path)
        return guard.run_hook(payload, rules)

    def test_block_returns_2(self):
        big = self.dir / "big.txt"
        write_lines(big, 10)
        payload = json.dumps({"tool_name": "read_file", "tool_input": {"path": str(big)}})
        self.assertEqual(self._run(payload), 2)

    def test_allow_returns_0(self):
        small = self.dir / "small.txt"
        write_lines(small, 2)
        payload = json.dumps({"tool_name": "Read", "tool_input": {"file_path": str(small)}})
        self.assertEqual(self._run(payload), 0)

    def test_bad_json_fails_open(self):
        self.assertEqual(self._run("not json"), 0)

    def test_empty_stdin_fails_open(self):
        self.assertEqual(self._run(""), 0)


if __name__ == "__main__":
    unittest.main()

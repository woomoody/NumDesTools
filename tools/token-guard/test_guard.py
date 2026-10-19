import json
import os
import tempfile
import unittest
import unittest.mock
from pathlib import Path

import guard

# 所有测试的日志与账本写到临时目录，不污染 ~/Documents/tmp/ 下的正式文件
os.environ["TOKEN_GUARD_LOG"] = str(Path(tempfile.gettempdir()) / "token-guard-test.log")
guard.LEDGER_PATH = Path(tempfile.gettempdir()) / "token-guard-test-ledger.json"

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


class UsageCapTest(unittest.TestCase):
    """用量上限：读历史快照基线 + 当天本地累计，超阈值返回暂停信号（可控，不是省 token 的证据）。"""

    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)
        self.snap = self.dir / "token_stats_history.json"
        self.ledger = self.dir / "usage-cap-ledger.json"

    def tearDown(self):
        self._tmp.cleanup()

    def _write_snap(self, daily):
        self.snap.write_text(json.dumps({"daily": daily}), encoding="utf-8")

    def test_under_limit_allows(self):
        self._write_snap({"2026-10-19": {"input": 100, "output": 50, "cache_read": 0, "cache_write": 0}})
        ok, _ = guard.check_usage_cap("2026-10-19", 10_000, self.snap, self.ledger)
        self.assertTrue(ok)

    def test_over_limit_pauses(self):
        self._write_snap({"2026-10-19": {"input": 9_000, "output": 2_000, "cache_read": 0, "cache_write": 0}})
        ok, msg = guard.check_usage_cap("2026-10-19", 10_000, self.snap, self.ledger)
        self.assertFalse(ok)
        self.assertIn("10000", msg)

    def test_local_ledger_counts_when_snapshot_stale(self):
        # 快照没有今天的数据，但本地记账已经超限
        self._write_snap({})
        guard.record_usage("2026-10-19", 12_000, self.ledger)
        ok, _ = guard.check_usage_cap("2026-10-19", 10_000, self.snap, self.ledger)
        self.assertFalse(ok)

    def test_missing_snapshot_fails_open(self):
        ok, _ = guard.check_usage_cap("2026-10-19", 10_000, self.dir / "nope.json", self.ledger)
        self.assertTrue(ok)

    def test_record_usage_accumulates_same_day(self):
        guard.record_usage("2026-10-19", 100, self.ledger)
        guard.record_usage("2026-10-19", 250, self.ledger)
        data = json.loads(self.ledger.read_text(encoding="utf-8"))
        self.assertEqual(data["2026-10-19"], 350)

    def test_record_usage_new_day_starts_fresh(self):
        guard.record_usage("2026-10-18", 999, self.ledger)
        guard.record_usage("2026-10-19", 5, self.ledger)
        data = json.loads(self.ledger.read_text(encoding="utf-8"))
        self.assertEqual(data["2026-10-19"], 5)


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

    def test_allowed_call_records_usage_in_ledger(self):
        ledger = self.dir / "ledger.json"
        small = self.dir / "small.txt"
        small.write_text("a\nb\n", encoding="utf-8")
        rules = guard.load_rules(self.rules_path)
        payload = json.dumps({"tool_name": "Read", "tool_input": {"file_path": str(small)}})
        with unittest.mock.patch.object(guard, "LEDGER_PATH", ledger), \
                unittest.mock.patch.object(guard, "today", return_value="2026-10-19"):
            self.assertEqual(guard.run_hook(payload, rules), 0)
        data = json.loads(ledger.read_text(encoding="utf-8"))
        self.assertGreater(data["2026-10-19"], 0)

    def test_over_usage_cap_blocks_any_tool(self):
        snap = self.dir / "snap.json"
        snap.write_text(json.dumps({"daily": {"2026-10-19": {"input": 99999, "output": 0}}}), encoding="utf-8")
        self.rules_path.write_text(
            'max_lines = 5\nread_tools = ["Read"]\nsuggest_lines = 2\n'
            'daily_token_limit = 1000\n',
            encoding="utf-8",
        )
        rules = guard.load_rules(self.rules_path)
        with unittest.mock.patch.object(guard, "SNAPSHOT_PATH", snap), \
                unittest.mock.patch.object(guard, "LEDGER_PATH", self.dir / "ledger.json"), \
                unittest.mock.patch.object(guard, "today", return_value="2026-10-19"):
            code = guard.run_hook(json.dumps({"tool_name": "Bash", "tool_input": {"command": "git status"}}), rules)
        self.assertEqual(code, 2)

    def test_bad_json_fails_open(self):
        self.assertEqual(self._run("not json"), 0)

    def test_empty_stdin_fails_open(self):
        self.assertEqual(self._run(""), 0)


if __name__ == "__main__":
    unittest.main()

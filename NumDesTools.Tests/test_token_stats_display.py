"""Headless contract tests for grouped token reports and raw accounting."""
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from datetime import date, timedelta
from html import unescape


SOURCE_DIR = Path(__file__).resolve().parent
SCRATCH = Path(os.environ.get("BH_AGENT_WORKSPACE") or (
    Path.home() / "AppData" / "Local" / "hermes" / "cache" / "scratch"
    if os.name == "nt" else tempfile.gettempdir()
))
FIELDS = ("input", "output", "cache_read", "cache_write", "cost")
SOL_MODELS = (
    "gpt-5.6-sol", "gpt-6-sol", "gpt-6-sol-900k", "gpt-6.1-sol", "gpt-6.1-sol-900k"
)
FAMILIES = {
    "gpt-xx-luna": ("gpt-5.6-luna", "gpt-6-luna", "gpt-6-luna-900k"),
    "gpt-xx-astra": ("gpt-6-astra", "gpt-6-astra-900k"),
    "glm-xx-flash": ("glm-5.3-flash", "glm-5.3-flash-completion", "glm-5.3-flash-claude"),
    "deepseek-vxx-flash": ("deepseek-v4-flash", "deepseek-v4-flash-free", "deepseek-v4.1-flash-1017"),
    "claude-opus-xx": ("claude-opus-5", "claude-opus-5-5"),
    "claude-sonnet-xx": ("claude-sonnet-5", "claude-sonnet-5-5"),
    "hy4-family": ("hy4", "hy4-free", "hy4-preview"),
    "hy3-family": ("hy3", "tencent/hy3-preview-20260421"),
    "gemini-xx-pro": ("gemini-3.1-pro-preview", "gemini-3.1-pro-preview-customtools"),
}
OTHER_MODELS = ("gpt-5.3-codex", "gpt-6-sol-turbo", "gpt-6-sol-900k-extra", "gpt-xx-sol",
                "auto", "auto-pro", "kilo-auto/free", "minimax-m3.1-flash", "minimax-m3",
                "deepseek-v4-pro", "glm-5.2", "claude-haiku-5-5", "step-5-preview")


class TokenStatsDisplayTests(unittest.TestCase):
    def setUp(self):
        SCRATCH.mkdir(parents=True, exist_ok=True)
        self.temp = tempfile.TemporaryDirectory(prefix="token-display-", dir=SCRATCH)
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.home = self.root / "home"
        (self.home / "Documents").mkdir(parents=True)
        shutil.copy2(SOURCE_DIR / "claude_token_stats.py", self.root / "claude_token_stats.py")
        self.day = (date.today() - timedelta(days=1)).isoformat()
        self.models = {
            model: {"input": n, "output": 2 * n, "cache_read": 10 * n,
                    "cache_write": 100 * n, "cost": 0.25 * n}
            for n, model in enumerate(SOL_MODELS + tuple(m for family in FAMILIES.values() for m in family) + OTHER_MODELS, 1)
        }
        self.daily = {k: sum(v[k] for v in self.models.values()) for k in FIELDS}
        snapshot = {"daily": {self.day: self.daily},
                    "model_daily": {self.day: self.models}, "proj_daily": {},
                    "frozen_date": self.day, "opencode_v2_fixed": True}
        (self.root / "token_stats_history.json").write_text(json.dumps(snapshot), encoding="utf-8")
        (self.root / "litellm_model_catalog.json").write_text(
            json.dumps({"date": date.today().isoformat(), "models": ["unused-model"]}), encoding="utf-8")
        (self.root / "aihot_leaderboard.json").write_text(
            json.dumps({"date": date.today().isoformat(), "models": [{"slug": "unused-model", "name": "unused-model"}]}),
            encoding="utf-8")

    def run_report(self):
        env = dict(os.environ, USERPROFILE=str(self.home), HOME=str(self.home),
                   LAZYTOKEN_NO_BROWSER="1", LITELLM_API_KEY="",
                   PYTHONPATH=str(SOURCE_DIR), TMPDIR=str(self.root), TEMP=str(self.root))
        result = subprocess.run([sys.executable, str(self.root / "claude_token_stats.py"),
                                 "--date", self.day], env=env, text=True,
                                capture_output=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIn("报告已生成", result.stdout)
        html = (self.home / "Documents" / "claude_token_stats.html").read_text(encoding="utf-8")
        raw = json.loads((self.root / "lazytoken_stats.json").read_text(encoding="utf-8"))
        return html, raw

    def test_history_sol_versions_merge_without_changing_raw_model_or_daily_totals(self):
        html, raw = self.run_report()
        section = re.search(r"按模型汇总（全历史.*?<tbody>(.*?)</tbody>", html, re.S)
        self.assertIsNotNone(section)
        rows = []
        for row in re.findall(r"<tr>(.*?)</tr>", section.group(1), re.S):
            cells = re.findall(r"<td>(.*?)</td>", row, re.S)
            full = re.search(r'data-full="(.*?)"', cells[0])
            rows.append([unescape(full.group(1) if full else cells[0])] + list(map(unescape, cells[1:])))
        labels = [row[0] for row in rows]
        expected_label = "gpt-xx-sol（包含：" + "、".join(sorted(SOL_MODELS)) + "）"
        self.assertIn(expected_label, labels)
        self.assertTrue(all(model not in labels for model in SOL_MODELS))
        self.assertTrue(all(model in labels for model in OTHER_MODELS))
        sol_row = next(row for row in rows if row[0] == expected_label)
        self.assertEqual([int(cell.replace(",", "")) for cell in sol_row[1:5]],
                         [sum(self.models[m][k] for m in SOL_MODELS) for k in FIELDS[:4]])
        self.assertEqual(sol_row[6], "$" + format(sum(self.models[m]["cost"] for m in SOL_MODELS), ".2f"))
        self.assertEqual(raw["daily"][self.day], self.daily)
        self.assertEqual(raw["model_daily"][self.day], self.models)
        for index, field in enumerate(FIELDS[:4], 1):
            self.assertEqual(sum(int(row[index].replace(",", "")) for row in rows), self.daily[field])
        self.assertAlmostEqual(sum(float(row[6].strip("$")) for row in rows), self.daily["cost"])

    def test_other_families_sum_exported_data_and_keep_raw_accounting(self):
        html, raw = self.run_report()
        for group, members in FAMILIES.items():
            label = group + "（包含：" + "、".join(sorted(members)) + "）"
            self.assertIn('data-full="' + label + '"', html)
            self.assertTrue(all(member in raw["model_daily"][self.day] for member in members))
            grouped = [row for row in raw["model_daily_grouped"][self.day] if row["name"] == group]
            self.assertEqual(len(grouped), 1, group)
            self.assertEqual(grouped[0]["members"], sorted(members))
            for field in FIELDS:
                self.assertAlmostEqual(grouped[0][field], sum(self.models[m][field] for m in members))
        self.assertEqual(raw["model_daily"][self.day], self.models)
        self.assertEqual(raw["daily"][self.day], self.daily)
        for field in FIELDS:
            self.assertAlmostEqual(sum(row[field] for row in raw["model_daily_grouped"][self.day]), self.daily[field])

    def test_long_model_labels_are_truncated_and_clickable_without_losing_full_name(self):
        html, _ = self.run_report()
        full = "gpt-xx-sol（包含：" + "、".join(sorted(SOL_MODELS)) + "）"
        self.assertIn('data-full="' + full + '"', html)
        self.assertIn('onclick="toggleModelName(this)"', html)
        self.assertIn("function toggleModelName(", html)
        self.assertRegex(html, r'data-short="[^"]*…"')
        script = html.rsplit("<script>", 1)[1].split("</script>", 1)[0]
        script = re.sub(r"applyRange\(offsetDate\(TODAY,-6\), TODAY\);\s*$", "", script)
        short = full[:35] + "…"
        probe = (script + "\nlet expanded='false'; let b={dataset:{full:" + json.dumps(full) +
                 ",short:" + json.dumps(short) + "},classList:{toggle(){}}," +
                 "getAttribute(){return expanded},setAttribute(k,v){expanded=v},textContent:''};" +
                 "toggleModelName(b);if(expanded!=='true'||b.textContent!==b.dataset.full)throw Error('expand');" +
                 "toggleModelName(b);if(expanded!=='false'||b.textContent!==b.dataset.short)throw Error('collapse');")
        result = subprocess.run(["node", "-e", probe], text=True, capture_output=True, timeout=30)
        self.assertEqual(result.returncode, 0, result.stderr)

    @unittest.skipUnless(shutil.which("node"), "Node.js needed to execute report JS headlessly")
    def test_interactive_range_groups_sol_without_claiming_one_price_for_multiple_models(self):
        html, raw = self.run_report()
        script = html.rsplit("<script>", 1)[1].split("</script>", 1)[0]
        script = re.sub(r"applyRange\(offsetDate\(TODAY,-6\), TODAY\);\s*$", "", script)
        probe = ("const elements = {}; const document = {getElementById: id => "
                 "elements[id] ??= {innerHTML: ''}}; let chartLabels = []; "
                 "class Chart {constructor(element, options) {chartLabels = options.data.labels;} destroy() {}}\n"
                 + script + "\nrenderMdTable(" + json.dumps(self.day) + "," + json.dumps(self.day) + ",'cost');"
                 "console.log(JSON.stringify({html:elements.mdTbody.innerHTML, labels:chartLabels}));")
        result = subprocess.run(["node", "-e", probe], text=True, capture_output=True, timeout=30)
        self.assertEqual(result.returncode, 0, result.stderr)
        rendered = json.loads(result.stdout)
        expected_label = "gpt-xx-sol（包含：" + "、".join(sorted(SOL_MODELS)) + "）"
        self.assertEqual(rendered["labels"].count("gpt-xx-sol"), 1)
        self.assertTrue(all(model in rendered["labels"] for model in OTHER_MODELS if model != "gpt-xx-sol"))
        self.assertIn("gpt-xx-sol（原名）", rendered["labels"])
        self.assertTrue(all(model not in rendered["labels"] for model in SOL_MODELS))
        self.assertTrue(all(group in rendered["labels"] for group in FAMILIES))
        section_row = next(row for row in rendered["html"].split("</tr>") if 'data-full="' + expected_label + '"' in row)
        self.assertIn("按原模型计费", section_row)
        self.assertIn("$" + format(sum(self.models[m]["cost"] for m in SOL_MODELS), ".2f"), section_row)
        self.assertEqual(raw["model_daily"][self.day], self.models)


if __name__ == "__main__":
    unittest.main()

"""Contract for the LazyGit reapply-merge key; never runs a Git operation."""
import os
from pathlib import Path
import unittest

yaml = __import__('yaml')

ROOT = Path(__file__).resolve().parents[1]


def assert_binding(case, path):
    data = yaml.safe_load(Path(path).read_text(encoding='utf-8'))
    bindings = [item for item in data.get('customCommands', [])
                if item.get('key') == 'R' and item.get('context') == 'commits']
    case.assertEqual(len(bindings), 1, 'expected exactly one Shift+R commits binding')
    command = bindings[0]
    case.assertEqual(command.get('output'), 'terminal')
    case.assertIn('reapply_merge_source_diff.ps1', command.get('command', ''))
    case.assertIn('-SelectedHash {{ .SelectedCommit.Hash', command.get('command', ''))


class ReapplyBindingTests(unittest.TestCase):
    def test_managed_config_passes_selected_commit(self):
        assert_binding(self, ROOT / 'config.yml')

    @unittest.skipUnless(os.environ.get('LAZYGIT_LIVE_CONFIG'), 'live config not requested')
    def test_live_config_passes_selected_commit(self):
        assert_binding(self, os.environ['LAZYGIT_LIVE_CONFIG'])


if __name__ == '__main__':
    unittest.main()

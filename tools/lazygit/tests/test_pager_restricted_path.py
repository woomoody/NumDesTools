#!/usr/bin/env python3
"""Exercise the configured external-diff chain without delta/pwsh on PATH.

Only disposable fixtures are read or written; no network or user Git config.
"""
from pathlib import Path
import os
import re
import subprocess
import tempfile
import unittest

from openpyxl import Workbook

PAGER = Path(__file__).resolve().parent.parent / 'lazygit-pager.cmd'
GIT = 'C:/Program Files/Git/cmd/git.exe'
CONVERTER = 'C:/M1Work/Public/Excels/TablesTools/xlsx_textconv.py'
PYTHON = 'C:/Users/cent/AppData/Local/Python/pythoncore-3.14-64/python.exe'
SCRATCH = Path('C:/Users/cent/AppData/Local/hermes/cache/scratch')


class RestrictedPathPagerTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='pager-restricted-', dir=SCRATCH, ignore_cleanup_errors=True)
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        attrs = self.root / 'attributes'
        attrs.write_text('*.xlsx diff=xlsx\n', encoding='utf-8')
        config = self.root / 'gitconfig'
        config.write_text('[core]\n attributesfile = ' + attrs.as_posix() + '\n'
                          '[diff "xlsx"]\n textconv = "' + PYTHON + ' ' + CONVERTER + '"\n', encoding='utf-8')
        self.env = {k: v for k, v in os.environ.items() if not k.upper().startswith('GIT_')}
        self.env.update({'PATH': 'C:/Program Files/Git/cmd;C:/Windows/System32',
                         'TEMP': str(self.root), 'TMP': str(self.root), 'HOME': str(self.root),
                         'GIT_CONFIG_NOSYSTEM': '1', 'GIT_CONFIG_GLOBAL': str(config),
                         'GIT_EXTERNAL_DIFF': PAGER.as_posix(), 'GIT_TERMINAL_PROMPT': '0'})

    def run_command(self, args):
        return subprocess.run(args, cwd=self.root, env=self.env, stdin=subprocess.DEVNULL,
                              stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=35)

    def assert_diff(self, proc):
        out = re.sub(r'\x1b\[[0-9;]*[A-Za-z]', '', proc.stdout.decode('utf-8', 'replace'))
        err = proc.stderr.decode('gbk', 'replace')
        self.assertEqual(proc.returncode, 0, f'rc={proc.returncode}; out={out}; err={err}')
        self.assertIn('BEFORE_FIXTURE', out, f'out={out}; err={err}')
        self.assertIn('AFTER_FIXTURE', out, f'out={out}; err={err}')
        self.assertNotIn('not recognized', err)

    def make_file(self, path, value):
        if path.suffix == '.xlsx':
            workbook = Workbook()
            for row in [('table',), ('key', 'value'), ('type',), ('desc',), ('1', value)]:
                workbook.active.append(row)
            workbook.save(path)
            workbook.close()
        else:
            path.write_text('fixture=' + value + '\n', encoding='utf-8')

    def direct(self, suffix):
        old, new = self.root / ('old' + suffix), self.root / ('new' + suffix)
        self.make_file(old, 'BEFORE_FIXTURE')
        self.make_file(new, 'AFTER_FIXTURE')
        self.assert_diff(self.run_command([str(PAGER), 'sample' + suffix, str(old), 'oldhash', '100644', str(new), 'newhash', '100644']))

    def git_diff(self, suffix):
        self.assertEqual(self.run_command([GIT, 'init', '-q']).returncode, 0)
        path = self.root / ('sample' + suffix)
        self.make_file(path, 'BEFORE_FIXTURE')
        self.assertEqual(self.run_command([GIT, 'add', '--', path.name]).returncode, 0)
        self.make_file(path, 'AFTER_FIXTURE')
        self.assert_diff(self.run_command([GIT, '--no-optional-locks', 'diff', '--ext-diff', '--', path.name]))

    def test_direct_text_without_delta_or_pwsh_on_path(self):
        self.direct('.lua.txt')

    def test_git_text_without_delta_or_pwsh_on_path(self):
        self.git_diff('.lua.txt')

    def test_direct_excel_without_delta_or_pwsh_on_path(self):
        self.direct('.xlsx')

    def test_git_excel_without_delta_or_pwsh_on_path(self):
        self.git_diff('.xlsx')

    def test_text_falls_back_to_delta_on_path(self):
        self.env['LOCALAPPDATA'] = str(self.root)
        self.env['PATH'] += ';C:/Users/cent/AppData/Local/Microsoft/WinGet/Links'
        self.direct('.txt')

    def test_excel_falls_back_to_delta_on_path(self):
        self.env['LOCALAPPDATA'] = str(self.root)
        self.env['PATH'] += ';C:/Users/cent/AppData/Local/Microsoft/WinGet/Links'
        self.direct('.xlsx')

    def test_missing_delta_fails_excel_without_caching_empty_diff(self):
        self.env['LOCALAPPDATA'] = str(self.root)
        old, new = self.root / 'old.xlsx', self.root / 'new.xlsx'
        self.make_file(old, 'BEFORE_FIXTURE')
        self.make_file(new, 'AFTER_FIXTURE')
        result = self.run_command([str(PAGER), 'sample.xlsx', str(old), 'oldhash', '100644', str(new), 'newhash', '100644'])
        self.assertNotEqual(result.returncode, 0)
        self.assertIn(b'delta not found', result.stderr)
        self.assertEqual(list((self.root / 'lazygit-pager').glob('*.out')), [])


if __name__ == '__main__':
    unittest.main(verbosity=2)

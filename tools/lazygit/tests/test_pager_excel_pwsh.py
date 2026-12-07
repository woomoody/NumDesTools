#!/usr/bin/env python3
"""Exercise the real Excel diff pager without PowerShell in PATH.

The fixture uses temporary workbooks and the project's real textconv; it never
opens or modifies the user's Git repositories, Excel windows or workbooks.
"""
from pathlib import Path
import os
import subprocess
import tempfile
import unittest

from openpyxl import Workbook

PAGER = Path(__file__).resolve().parent.parent / 'lazygit-pager.cmd'
CONVERTER = Path('C:/M1Work/Public/Excels/TablesTools/xlsx_textconv.py')
CONVERTER_PYTHON = Path('C:/Users/cent/AppData/Local/Python/pythoncore-3.14-64/python.exe')
SCRATCH = Path('C:/Users/cent/AppData/Local/hermes/cache/scratch')


class ExcelPagerTests(unittest.TestCase):
    def test_excel_diff_with_no_pwsh_in_path(self):
        with tempfile.TemporaryDirectory(prefix='lazygit-xlsx-diff-', dir=SCRATCH) as temp:
            root = Path(temp)
            for name, value in [('old.xlsx', 'BEFORE_FIXTURE'), ('new.xlsx', 'AFTER_FIXTURE')]:
                workbook = Workbook()
                sheet = workbook.active
                for row in [('table',), ('key', 'value'), ('type',), ('desc',), ('1', value)]:
                    sheet.append(row)
                workbook.save(root / name)
                workbook.close()
            attrs = root / 'attributes'
            attrs.write_text('*.xlsx diff=xlsx\n', encoding='utf-8')
            config = root / 'gitconfig'
            config.write_text(
                '[core]\n\tattributesfile = ' + attrs.as_posix() + '\n'
                '[diff "xlsx"]\n\ttextconv = "' + CONVERTER_PYTHON.as_posix() + ' ' + CONVERTER.as_posix() + '"\n',
                encoding='utf-8',
            )
            env = os.environ.copy()
            env.update({
                'PATH': ';'.join(['C:/Program Files/Git/cmd', 'C:/Users/cent/AppData/Local/Microsoft/WinGet/Links', 'C:/Windows/System32']),
                'TEMP': str(root), 'TMP': str(root),
                'GIT_CONFIG_NOSYSTEM': '1', 'GIT_CONFIG_GLOBAL': str(config),
            })
            args = [str(PAGER), 'example.xlsx', str(root / 'old.xlsx'), 'oldhash', '100644', str(root / 'new.xlsx'), 'newhash', '100644']
            proc = subprocess.run(args, cwd=root, env=env, capture_output=True, timeout=35)
            stdout = proc.stdout.decode('utf-8', errors='replace')
            stderr = proc.stderr.decode('gbk', errors='replace')
            self.assertEqual(proc.returncode, 0, f'exit={proc.returncode}\nstdout={stdout}\nstderr={stderr}')
            self.assertIn('BEFORE_FIXTURE', stdout, f'old cell absent: {stdout} / {stderr}')
            self.assertIn('AFTER_FIXTURE', stdout, f'new cell absent: {stdout} / {stderr}')

    def test_git_external_diff_with_no_pwsh_in_path(self):
        with tempfile.TemporaryDirectory(prefix='lazygit-xlsx-git-', dir=SCRATCH) as temp:
            root = Path(temp)
            attrs = root / 'attributes'
            attrs.write_text('*.xlsx diff=xlsx\n', encoding='utf-8')
            config = root / 'gitconfig'
            config.write_text(
                '[core]\n\tattributesfile = ' + attrs.as_posix() + '\n'
                '[diff "xlsx"]\n\ttextconv = "' + CONVERTER_PYTHON.as_posix() + ' ' + CONVERTER.as_posix() + '"\n',
                encoding='utf-8',
            )
            env = os.environ.copy()
            env.update({
                'PATH': ';'.join(['C:/Program Files/Git/cmd', 'C:/Users/cent/AppData/Local/Microsoft/WinGet/Links', 'C:/Windows/System32']),
                'TEMP': str(root), 'TMP': str(root),
                'GIT_CONFIG_NOSYSTEM': '1', 'GIT_CONFIG_GLOBAL': str(config),
                'GIT_EXTERNAL_DIFF': PAGER.as_posix(),
            })
            git = 'C:/Program Files/Git/cmd/git.exe'

            def run_git(*args):
                return subprocess.run([git, *args], cwd=root, env=env, capture_output=True, timeout=35)

            def save_workbook(value):
                workbook = Workbook()
                sheet = workbook.active
                for row in [('table',), ('key', 'value'), ('type',), ('desc',), ('1', value)]:
                    sheet.append(row)
                workbook.save(root / 'sample.xlsx')
                workbook.close()

            self.assertEqual(run_git('init', '-q').returncode, 0)
            save_workbook('BEFORE_GIT_FIXTURE')
            self.assertEqual(run_git('add', '--', 'sample.xlsx').returncode, 0)
            save_workbook('AFTER_GIT_FIXTURE')
            proc = run_git('diff', '--ext-diff', '--', 'sample.xlsx')
            stdout = proc.stdout.decode('utf-8', errors='replace')
            stderr = proc.stderr.decode('gbk', errors='replace')
            self.assertEqual(proc.returncode, 0, f'exit={proc.returncode}\nstdout={stdout}\nstderr={stderr}')
            self.assertIn('BEFORE_GIT_FIXTURE', stdout, f'old cell absent: {stdout} / {stderr}')
            self.assertIn('AFTER_GIT_FIXTURE', stdout, f'new cell absent: {stdout} / {stderr}')


if __name__ == '__main__':
    unittest.main(verbosity=2)

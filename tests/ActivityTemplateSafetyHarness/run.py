"""Run verbatim current update/generation and output queue against controlled host doubles.

The method bodies are copied unmodified from the repository into an isolated scratch
project for compilation. No Excel, user workbooks, package/install/deploy, or UI is used.
"""
from pathlib import Path
import os
import shutil
import subprocess
import tempfile
import sys

repo = Path(__file__).resolve().parents[2]
scratch_parent = Path(os.environ['TMPDIR'])
root = Path(tempfile.mkdtemp(prefix='activity-template-', dir=scratch_parent))
for name in ('Program.cs', 'ActivityTemplateSafetyHarness.csproj'):
    shutil.copy2(Path(__file__).parent / name, root / name)
if '--legacy' in sys.argv:
    helper = subprocess.check_output(['git', 'show', 'HEAD:NumDesTools/AutoInsert/ActivityDataUpdateHelper.cs'], cwd=repo)
    (root / 'ActivityDataUpdateHelper.cs').write_bytes(helper)
else:
    shutil.copy2(repo / 'NumDesTools/AutoInsert/ActivityDataUpdateHelper.cs', root / 'ActivityDataUpdateHelper.cs')
writer = (repo / 'NumDesTools/AutoInsert/ActivityTemplateWriteback.cs').read_text(encoding='utf-8-sig').replace('using ExcelDna.Integration;', '')
(root / 'ActivityTemplateWriteback.cs').write_text(writer, encoding='utf-8')

def between(path, start, end):
    source = (repo / path).read_text(encoding='utf-8-sig')
    return source[source.index(start):source.index(end, source.index(start))]

legacy = '--legacy' in sys.argv
if legacy:
    source = subprocess.check_output(['git', 'show', 'HEAD:NumDesTools/AutoInsert/ExcelDataAutoInsertActivityServer.cs'], cwd=repo).decode('utf-8-sig')
    start = source.index('    public static void ModeDataUpdate()')
    update = source[start:source.index('    internal static Dictionary<string, List<string>> BuildFollowUpTargetMap', start)]
else:
    update = between('NumDesTools/AutoInsert/ExcelDataAutoInsertActivityServer.cs',
                     '    public static void ModeDataUpdate()',
                     '    internal static Dictionary<string, List<string>> BuildFollowUpTargetMap')
queue = between('NumDesTools/ExcelRw.cs', '    public static void WriteExcelDataC(',
                '    public static Task<(')
convert = between('NumDesTools/ArrayConv.cs', '    public static object[,] DictionaryTo2DArray<TKey, TValue>(',
                  '    //字典二维数组化-带Key')
consumer = between('NumDesTools/ExcelRw.cs',
                   '    public static (List<object> sheetHeaderCol, List<List<object>> sheetData) ExcelDataToList(',
                   '    //public static (List<object> sheetHeaderCol, List<List<object>> sheetStrikethrough)')
(root / 'Generated.cs').write_text('using NumDesTools.AutoInsert;\nusing ListObject = FakeList;\nusing Range = FakeRange;\nnamespace NumDesTools.AutoInsert { public static class ExcelDataAutoInsertActivityServer {\n' + update + '\n} }\npartial class PubMetToExcel {\n' + queue + convert + consumer + '\n}\n', encoding='utf-8')
env = os.environ.copy()
for key in ('TMP', 'TEMP', 'TMPDIR'):
    env[key] = str(root)
env['DOTNET_PROCESSOR_COUNT'] = '2'
env['NUMDESTOOLS_CONFIG_PATH'] = str(root / 'config.json')
env['NUMDESTOOLS_LOG_PATH'] = str(root / 'plugin.log')
env.pop('ANTHROPIC_AUTH_TOKEN', None)
print('isolated harness:', root, flush=True)
build = subprocess.run(['dotnet', 'build', str(root / 'ActivityTemplateSafetyHarness.csproj'), '-c', 'Debug', '-m:1', '--artifacts-path', str(root / 'artifacts'), '-p:EnablePackaging=false', '-p:RunExcelDnaPack=false', '-p:RunPostBuildEvent=Never', '--nologo'], env=env)
if build.returncode:
    raise SystemExit(build.returncode)
dll = root / 'artifacts/bin/ActivityTemplateSafetyHarness/debug/ActivityTemplateSafetyHarness.dll'
raise SystemExit(subprocess.run(['dotnet', str(dll)] + (['legacy'] if legacy else []), env=env).returncode)

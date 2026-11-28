"""Build and run a narrow, fail-closed Scanner dispatch extraction; never the production executable."""
import http.server
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import threading

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')

HERE = Path(__file__).resolve().parent
REPO = HERE.parent.parent
BASE = Path(r'C:\Users\cent\AppData\Local\hermes\cache\scratch\scanner-isolation')
RUNS = BASE / 'runs'
BUILD = BASE / 'build'


def between(text, start, end):
    assert text.count(start) == 1 and text.count(end) == 1, (start, end)
    return text.split(start, 1)[1].split(end, 1)[0]


def prepare():
    for p in (RUNS, BUILD, BASE / 'home', BASE / 'tmp', BASE / 'config', BASE / 'logs', BASE / 'packages'):
        p.mkdir(parents=True, exist_ok=True)
        assert not (p.stat().st_file_attributes & 0x400), 'scratch path is a reparse point'
    core = REPO / 'NumDesTools.Core' / 'Scanner'
    reference = Path(r'C:\Users\cent\.nuget\packages\newtonsoft.json\13.0.4\lib\net6.0\Newtonsoft.Json.dll')
    expected_sha256 = 'a28c251dfe36d881e9e2462e171441b8b0ec156fe3f452602c9149b1b9efe05b'
    if not reference.is_file() or hashlib.sha256(reference.read_bytes()).hexdigest() != expected_sha256:
        raise RuntimeError('Pre-cached Newtonsoft.Json 13.0.4 missing or hash mismatch; no restore permitted.')
    dependency = BUILD / 'deps' / 'Newtonsoft.Json.dll'
    dependency.parent.mkdir(exist_ok=True)
    shutil.copyfile(reference, dependency)
    if hashlib.sha256(dependency.read_bytes()).hexdigest() != expected_sha256:
        raise RuntimeError('Isolated dependency copy failed verification.')
    dotnet_root = Path(os.environ.get('ProgramFiles', r'C:\Program Files')) / 'dotnet'
    assert (dotnet_root / 'sdk' / '9.0.101').is_dir(), 'SDK 9.0.101 not installed.'
    assert (dotnet_root / 'packs' / 'Microsoft.NETCore.App.Ref' / '9.0.0' / 'ref' / 'net9.0' / 'System.Runtime.dll').is_file(), 'Targeting pack 9.0.0 not installed.'
    sources = [HERE / 'Harness.cs'] + [core / (name + '.cs') for name in (
        'ScanOrchestrator', 'Models', 'TableMatcher', 'CommentBuilder', 'KnowledgeReviewer',
        'ScannerStateTransaction', 'ScannerOwnedFile', 'ValidatorModels')]
    for path in sources:
        text = path.read_text(encoding='utf-8-sig')
        for address in re.findall(r'https?://[^\s"\']+', text):
            assert path.name == 'Harness.cs' and address.startswith('http://127.0.0.1:'), (path.name, address)
        if path.name != 'Harness.cs':
            assert not re.search(r'\b(HttpClient|WebRequest|TcpClient|Socket|Process\.Start)\b', text), path.name
    program = (REPO / 'NumDesTools.Scanner' / 'Program.cs').read_text(encoding='utf-8-sig')
    helpers = (core / 'Helpers.cs').read_text(encoding='utf-8-sig')
    prepare_gate = '    internal static int? PrepareInvocation' + between(program, '    internal static int? PrepareInvocation', '    [STAThread]')
    gate = between(program, '        Console.OutputEncoding = Encoding.UTF8;', '        ExcelPackage.License.SetNonCommercialPersonal')
    declarations = between(program, '        bool releaseMode =', '        bool bugsMode =')
    declarations = '        bool releaseMode =' + declarations + '        bool bugsMode = args.Contains("--bugs");\n        bool forceMode = args.Contains("--force");\n'
    declarations += '        var xlsxIdx =' + between(program, '        var xlsxIdx =', '        var summaryApiKey =')
    declarations += '        string summaryApiKey = "";\n        string summaryBaseUrl = "";\n'
    setup = '        List<string>? itemIds = null;' + between(program, '        List<string>? itemIds = null;', '        if (reviewOnly)')
    sets = between(program, '        ScanOrchestrator.WarnIfConfigDirty(rules);', '        if (bugsMode)')
    sets = '        ScanOrchestrator.WarnIfConfigDirty(rules);' + sets
    bug = '        if (bugsMode)' + between(program, '        if (bugsMode)', '        if (itemIds != null || fetchAll)')
    story = '        if (itemIds != null || fetchAll)' + between(program, '        if (itemIds != null || fetchAll)', '\n        Console.WriteLine("[INFO] 请指定模式：')
    state_methods = '    internal static HashSet<string> LoadSet' + between(helpers, '    internal static HashSet<string> LoadSet', '    internal static (string mcpToken, string projectKey) LoadFeishuConfig()')
    generated = ('using System.Text;\nusing Newtonsoft.Json;\nusing NumDesTools.Config;\nnamespace NumDesTools.Scanner;\ninternal static class ExtractedDispatch\n{\n' + prepare_gate +
                 '\n    internal static async Task<int> Run(string[] args, Func<bool, bool> authorize)\n    {\n' +
                 '        bool interactiveConsole = Harness.Scenario is "cancel" or "bug-cancel";\n        Console.OutputEncoding = Encoding.UTF8;' + gate + declarations + setup + sets + bug + story +
                 '\n        return 1;\n    }\n}\ninternal static partial class Helpers\n{\n' + state_methods + '\n}\n')
    assert not re.search(r'https?://|ANTHROPIC|GetEnvironmentVariable|GitUserAuth|ExcelPackage', generated)
    output = BUILD / 'ExtractedDispatch.cs'
    output.write_text(generated, encoding='utf-8')
    # Zero NuGet package references: seed a framework-only assets file locally.
    # Never invoke restore or inspect NuGet configuration or existing feeds.
    clean_framework = {'framework': 'net9.0', 'targetAlias': 'net9.0',
                       'frameworkReferences': {'Microsoft.NETCore.App': {'privateAssets': 'all'}}}
    obj = BUILD / 'obj'
    obj.mkdir(exist_ok=True)
    assets = {'version': 3, 'targets': {'net9.0': {}}, 'libraries': {},
              'projectFileDependencyGroups': {'net9.0': []},
              'packageFolders': {str(BASE / 'packages') + os.sep: {}},
              'project': {'version': '1.0.0', 'restore': {'projectStyle': 'PackageReference', 'originalTargetFrameworks': ['net9.0'], 'frameworks': {'net9.0': {'targetAlias': 'net9.0', 'projectReferences': {}}}},
                          'frameworks': {'net9.0': clean_framework}}}
    (obj / 'project.assets.json').write_text(json.dumps(assets), encoding='utf-8')
    # SDK 9 matches the installed 9.0.0 targeting pack; SDK 10 otherwise asks for
    # a newer 9.0 targeting pack that is not installed.
    (BUILD / 'global.json').write_text(json.dumps({'sdk': {'version': '9.0.101', 'rollForward': 'disable'}}), encoding='utf-8')
    return output


def environment():
    # Explicit allowlist: neither inherited credentials nor user HOME/config are passed on.
    allow = ('SystemRoot', 'WINDIR', 'ComSpec', 'PATHEXT', 'PROCESSOR_ARCHITECTURE', 'PATH', 'DOTNET_ROOT')
    env = {k: os.environ[k] for k in allow if k in os.environ}
    home = str(BASE / 'home'); tmp = str(BASE / 'tmp'); cfg = str(BASE / 'config')
    env.update(HOME=home, USERPROFILE=home, APPDATA=cfg, LOCALAPPDATA=cfg,
               XDG_CONFIG_HOME=cfg, TMPDIR=tmp, TEMP=tmp, TMP=tmp,
               DOTNET_CLI_HOME=home, DOTNET_SKIP_FIRST_TIME_EXPERIENCE='1', DOTNET_CLI_TELEMETRY_OPTOUT='1',
               DOTNET_NOLOGO='1', NUGET_PACKAGES=str(BASE / 'packages'),
               DOTNET_PROCESSOR_COUNT='2',
               GIT_CONFIG_NOSYSTEM='1', GIT_CONFIG_GLOBAL='NUL', GIT_TERMINAL_PROMPT='0',
               DOTNET_CLI_WORKLOAD_UPDATE_NOTIFY_DISABLE='true')
    return env


class Server(http.server.ThreadingHTTPServer):
    daemon_threads = True
    def __init__(self, scenario):
        self.scenario = scenario
        self.operations = []
        self.items = []
        super().__init__(('127.0.0.1', 0), Handler)


class Handler(http.server.BaseHTTPRequestHandler):
    def do_POST(self):
        obj = json.loads(self.rfile.read(int(self.headers['Content-Length'])))
        self.server.operations.append(obj['operation'])
        self.server.items.append(obj['item'])
        fail_update = obj['operation'] == 'update' and (
            self.server.scenario in ('remote-fail', 'bug-remote-fail', 'summary-remote-fail', 'permission-fail') or
            (self.server.scenario == 'bug-skip-mixed' and obj['item'] == '126') or
            (self.server.scenario == 'mixed' and obj['item'] == '124'))
        self.send_response(400 if fail_update else 200)
        self.send_header('Content-Length', '2')
        self.end_headers()
        self.wfile.write(b'{}')
    def log_message(self, *_): pass


def run_case(dotnet, dll, scenario):
    root = Path(tempfile.mkdtemp(prefix=scenario + '-', dir=RUNS))
    original = b'{"old":"2020-01-01"}'
    target = root / 'written_items.json'
    target.write_bytes(original)
    if scenario == 'pre-corrupt':
        (root / 'no_permission_items.json').write_text('{BROKEN', encoding='utf-8')
    if scenario in ('skip-permission', 'skip-permission-removed', 'bug-skip-permission', 'bug-skip-mixed'):
        (root / 'no_permission_items.json').write_text('{"123":"fixture"}', encoding='utf-8')
    server = Server(scenario)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        child = subprocess.run([dotnet, str(dll), scenario, str(server.server_port), str(root)], cwd=root,
                               env=environment(), capture_output=True, text=True, encoding='utf-8', errors='replace', timeout=30)
    finally:
        server.shutdown(); server.server_close(); thread.join()
    out = child.stdout + child.stderr
    print(f'CASE {scenario}: exit={child.returncode} requests={len(server.operations)} operations={server.operations}')
    for line in out.splitlines():
        if any(x in line for x in ('[FAIL]', '[OK]', '写入完成', 'Partial success', '[test-entry exception]', 'Non-loopback rejected', '已取消', '跳过', '无权限', '测试模式')):
            print('  ' + line)
    expected_ops = [] if scenario in ('denied', 'pre-corrupt', 'endpoint-denied', 'preview', 'cancel', 'bug-preview', 'bug-cancel', 'skip-permission', 'skip-permission-removed', 'bug-skip-permission', 'bug-keyword-noperm-late', 'direct-unknown-skip', 'noperm-late', 'bug-summary-fail') else ['get', 'update', 'get', 'update'] if scenario in ('mixed', 'bug-skip-mixed') else ['get', 'update']
    failures = []
    if server.operations != expected_ops: failures.append(f'operations expected {expected_ops}')
    expected_exit = {'ok': 0, 'locked': 1, 'denied': 3, 'pre-corrupt': 1, 'remote-fail': 1, 'mixed': 1,
                     'bug-ok': 0, 'bug-remote-fail': 1, 'endpoint-denied': 0,
                     'skip-permission-removed': 0, 'bug-skip-permission': 0, 'bug-skip-mixed': 1, 'bug-keyword-noperm-late': 0, 'direct-unknown-skip': 0,
                     'preview': 0, 'cancel': 0, 'bug-preview': 0, 'bug-cancel': 0, 'skip-permission': 0, 'noperm-late': 0, 'permission-fail': 1,
                     'summary-success-fail': 1, 'summary-remote-fail': 1, 'bug-summary-fail': 1}[scenario]
    if child.returncode != expected_exit: failures.append(f'exit expected {expected_exit}')
    if scenario == 'bug-skip-mixed':
        state = json.loads(target.read_text(encoding='utf-8-sig'))
        if set(state) != {'old', '125'}: failures.append('mixed issue state must contain only original and successful ID')
        if server.items != ['125', '125', '126', '126']: failures.append('skipped issue was requested or request order changed')
        if '写入完成：成功 1，失败 1' not in out: failures.append('missing exact success/failure totals')
    elif scenario in ('ok', 'mixed', 'bug-ok', 'summary-success-fail'):
        try:
            state = json.loads(target.read_text(encoding='utf-8-sig'))
            if not {'old', '123'} <= set(state): failures.append('persisted entries missing')
            if scenario == 'mixed' and '124' in state: failures.append('failed item persisted')
        except Exception: failures.append('state not readable JSON')
    elif target.read_bytes() != original: failures.append('original state changed')
    if scenario == 'locked' and ('Partial success' not in out or '不要盲目重试' not in out): failures.append('missing partial-success guidance')
    if scenario == 'pre-corrupt' and ('no_permission_items.json' not in out or (root / 'no_permission_items.json').read_text(encoding='utf-8') != '{BROKEN'):
        failures.append('missing corrupt-state diagnostic or changed corrupt state')
    if scenario in ('remote-fail', 'mixed', 'bug-remote-fail', 'summary-remote-fail') and '[FAIL]' not in out: failures.append('missing remote failure diagnostic')
    if scenario in ('ok', 'mixed', 'bug-ok') and '[OK]' not in out: failures.append('missing success diagnostic')
    if scenario == 'endpoint-denied' and 'Non-loopback rejected before request.' not in out: failures.append('address rejection not observed')
    if scenario in ('preview', 'bug-preview') and '测试模式' not in out: failures.append('missing preview diagnostic')
    if scenario in ('cancel', 'bug-cancel') and '已取消' not in out: failures.append('missing cancellation diagnostic')
    if scenario in ('skip-permission', 'noperm-late', 'permission-fail'):
        if '123' not in json.loads((root / 'no_permission_items.json').read_text(encoding='utf-8-sig')): failures.append('missing permission progress')
        if scenario != 'skip-permission' and '无权限' not in out: failures.append('missing permission diagnostic')
        if scenario == 'skip-permission' and '跳过' not in out: failures.append('missing skip diagnostic')
    if scenario in ('skip-permission', 'skip-permission-removed', 'bug-skip-permission', 'bug-skip-mixed'):
        summaries = re.findall(r'(?m)^\[INFO\] 跳过 \d+ 条[^\r\n]*', out)
        permission_lines = [line for line in summaries if '无编辑权限' in line]
        keyword_lines = [line for line in summaries if '关键词未命中' in line]
        if len(permission_lines) != 1 or '跳过 1 条' not in permission_lines[0]: failures.append('expected exactly one permission skip summary with count 1')
        if scenario == 'bug-skip-mixed':
            if len(keyword_lines) != 1 or '跳过 1 条' not in keyword_lines[0]: failures.append('expected exactly one keyword skip summary with count 1')
        elif keyword_lines: failures.append('permission-only skip must not be labeled keyword-unmatched')
    if scenario == 'skip-permission-removed':
        if (root / 'no_permission_items.json').exists(): failures.append('fixture permission file should remain absent')
        if '已记录在 no_permission_items.json' in out: failures.append('missing permission file must not be claimed as recorded')
    if scenario == 'bug-keyword-noperm-late':
        if '跳过 1 条关键词未命中的缺陷' not in out or '跳过 1 条无编辑权限' in out: failures.append('explicit keyword skip must take precedence over a later permission record')
    if scenario == 'direct-unknown-skip':
        if '跳过 1 条其他原因不写入的工作项' not in out or '关键词未命中' in out or '无编辑权限' in out: failures.append('unknown skip reason must remain generic')
    if 'summary-' in scenario and 'synthetic summary failure' not in out: failures.append('missing summary exception diagnostic')
    print('  ' + ('PASS' if not failures else 'FAIL: ' + '; '.join(failures)))
    return not failures


def main():
    generated = prepare()
    dotnet = shutil.which('dotnet')
    assert dotnet, 'dotnet unavailable'
    project = HERE / 'ScannerExitIsolation.csproj'
    obj = str(BUILD / 'obj') + os.sep
    out = BUILD / 'out'
    cmd = [dotnet, 'build', str(project), '--no-restore', '-m:1', '-c', 'Debug',
           '-p:GeneratedDispatch=' + str(generated), '-p:NewtonsoftReference=' + str(BUILD / 'deps' / 'Newtonsoft.Json.dll'), '-p:BaseIntermediateOutputPath=' + obj,
           '-p:MSBuildProjectExtensionsPath=' + obj, '-p:OutputPath=' + str(out) + os.sep,
           '-p:RunPostBuildEvent=Never', '-p:EnablePackaging=false', '-p:UseSharedCompilation=false', '-nr:false', '-v:minimal']
    result = subprocess.run(cmd, env=environment(), cwd=BUILD, capture_output=True, text=True, encoding='utf-8', errors='replace', timeout=120)
    (BASE / 'logs' / 'build.log').write_text(result.stdout + result.stderr, encoding='utf-8')
    print(result.stdout + result.stderr)
    if result.returncode: return result.returncode
    results = [run_case(dotnet, out / 'ScannerExitIsolation.dll', scenario) for scenario in
               ('locked', 'ok', 'denied', 'pre-corrupt', 'remote-fail', 'mixed', 'bug-ok', 'bug-remote-fail', 'endpoint-denied',
                'preview', 'cancel', 'bug-preview', 'bug-cancel', 'skip-permission', 'skip-permission-removed', 'bug-skip-permission', 'bug-skip-mixed', 'bug-keyword-noperm-late', 'direct-unknown-skip', 'noperm-late', 'permission-fail', 'summary-success-fail', 'summary-remote-fail', 'bug-summary-fail')]
    return 0 if all(results) else 1


if __name__ == '__main__':
    sys.exit(main())

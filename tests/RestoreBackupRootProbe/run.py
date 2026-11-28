"""Run controlled restoration-path probes using an existing isolated source snapshot.

Requires NUMDES_SCRATCH_STAGE: an existing scratch stage containing src/ and artifacts/
with previously restored assets for NumDesTools and NumDesTools.Tests. No restore or
network. Only the explicitly listed, non-secret source files are copied from the repo.
The source instrumentation and presenter live in scratch, not in production.
"""
import os
from pathlib import Path
import shutil
import subprocess
import sys

repo = Path(__file__).resolve().parents[2]
stage = Path(os.environ['NUMDES_SCRATCH_STAGE']).resolve()
scratch = Path(os.environ['NUMDES_SCRATCH_ROOT']).resolve()
if not stage.is_relative_to(scratch) or stage == scratch:
    raise RuntimeError('stage must be a child of the supplied scratch root')
src, art = stage/'src', stage/'artifacts'
for d in ['home','appdata','localappdata','temp','output']:
    (stage/d).mkdir(parents=True, exist_ok=True)
for p in ['NumDesTools', 'NumDesTools.Tests']:
    if not (art/'obj'/p/'project.assets.json').is_file():
        raise RuntimeError('missing offline assets for ' + p)

backup_file = src/'NumDesTools/Activity/ActivityDataBackupTool.cs'
probe_file = src/'NumDesTools/Activity/RestoreBackupProbe.cs'
test_file = src/'NumDesTools.Tests/RestoreBackupRootProbeTests.cs'
paths = [backup_file, probe_file, test_file]
prior = {p: p.read_bytes() if p.exists() else None for p in paths}

def single_replace(s, old, new):
    if s.count(old) != 1:
        raise RuntimeError('instrumentation anchor is not unique: ' + old[:60])
    return s.replace(old, new)

try:
    code = (repo/'NumDesTools/Activity/ActivityDataBackupTool.cs').read_text(encoding='utf-8')
    start = code.index('    private static void Run(bool delete, List<Activity> activities)')
    end = code.index('    private static void UpdateStatusColumn(', start)
    before, section, after = code[:start], code[start:end], code[end:]
    if section.count('MessageBox.Show(') != 2:
        raise RuntimeError('unexpected Run presenter count')
    section = section.replace('MessageBox.Show(', 'RestoreBackupProbe.Show(')
    section = single_replace(section, 'UI.ActivityBackupReportWindow.Confirm(', 'RestoreBackupProbe.Confirm(')
    section = single_replace(section, 'UI.ActivityBackupReportWindow.ShowResult(', 'RestoreBackupProbe.ShowResult(')
    if section.count('UpdateStatusColumn(') not in (1, 2):
        raise RuntimeError('unexpected Run status boundary count')
    section = section.replace('UpdateStatusColumn(', 'RestoreBackupProbe.UpdateStatusColumn(')
    code = before + section + after
    if 'if (!Directory.Exists(backupRoot))' in code:
        code = single_replace(code, 'if (!Directory.Exists(backupRoot))', 'if (!RestoreBackupProbe.BackupRootExists(backupRoot))')
    if '备份根目录读取失败，未开始还原：' in code:
        code = single_replace(code, 'MessageBox.Show($"备份根目录读取失败，未开始还原：{ex.Message}",', 'RestoreBackupProbe.Show($"备份根目录读取失败，未开始还原：{ex.Message}",')
    code = single_replace(code, '(getAttributes ?? File.GetAttributes)(backupRoot)', '(getAttributes ?? RestoreBackupProbe.GetAttributes)(backupRoot)')
    code = single_replace(code, 'return Directory\n            .EnumerateFiles(backupRoot,', 'return RestoreBackupProbe\n            .EnumerateFiles(backupRoot,')
    code = single_replace(code, 'XlsxCrossSync.SaveWithFriendlyError(livePkg, livePath, "大文件备份")', 'RestoreBackupProbe.SaveWithFriendlyError(livePkg, livePath, "大文件备份")')
    backup_file.write_text(code, encoding='utf-8')
    shutil.copyfile(repo/'tests/RestoreBackupRootProbe/ProbeAdapter.cs', probe_file)
    shutil.copyfile(repo/'tests/RestoreBackupRootProbe/RestoreBackupRootProbeTests.cs', test_file)

    env = {k:v for k,v in os.environ.items() if k.upper() in {'PATH','SYSTEMROOT','WINDIR','COMSPEC','PATHEXT','SYSTEMDRIVE','PROGRAMFILES','PROGRAMFILES(X86)','PROGRAMW6432','PROCESSOR_ARCHITECTURE','NUMBER_OF_PROCESSORS'}}
    for key, value in {'HOME':stage/'home','USERPROFILE':stage/'home','DOTNET_CLI_HOME':stage/'home','APPDATA':stage/'appdata','LOCALAPPDATA':stage/'localappdata','TMP':stage/'temp','TEMP':stage/'temp','TMPDIR':stage/'temp','NUMDESTOOLS_CONFIG_PATH':stage/'config.json','NUMDESTOOLS_LOG_PATH':stage/'plugin.log','NUMDESTOOLS_TEST_REPO_ROOT':src,'NUGET_PACKAGES':'C:/Users/cent/.nuget/packages','GIT_CONFIG_GLOBAL':stage/'empty.gitconfig','GIT_CONFIG_SYSTEM':stage/'empty.gitconfig'}.items():
        env[key] = str(value)
    env.update({'GIT_CONFIG_NOSYSTEM':'1','GIT_TERMINAL_PROMPT':'0','DOTNET_PROCESSOR_COUNT':'2','DOTNET_GENERATE_ASPNET_CERTIFICATE':'false','DOTNET_SKIP_FIRST_TIME_EXPERIENCE':'1','DOTNET_CLI_TELEMETRY_OPTOUT':'1','DOTNET_NOLOGO':'1','NUMDESTOOLS_RUN_LOCAL_DATA':'0','HTTP_PROXY':'http://127.0.0.1:9','HTTPS_PROXY':'http://127.0.0.1:9','NO_PROXY':''})
    common = ['--no-restore','--artifacts-path',str(art),'--disable-build-servers','-m:1','-p:BuildProjectReferences=false','-p:NuGetPackageRoot=C:/Users/cent/.nuget/packages/','-p:EnablePackaging=false','-p:RunPostBuildEvent=Never','-p:RunExcelDnaBuild=false','-p:RunExcelDnaPack=false','-p:RunExcelDnaClean=false','-p:RunExcelDnaSetDebuggerOptions=false','-p:ConflictMenuPackagingInnerBuild=true','-p:NuGetAudit=false','-v:minimal']
    def run(label, args):
        log = stage/('restore-probe-'+label+'.log')
        with log.open('w', encoding='utf-8') as output:
            result = subprocess.run(args, cwd=src, env=env, stdout=output, stderr=subprocess.STDOUT, timeout=200)
        text = log.read_text(encoding='utf-8', errors='replace')
        print(label, 'exit', result.returncode, flush=True)
        for line in text.splitlines():
            if any(token in line for token in ['个警告','个错误','已通过!','失败!','[FAIL]','Access failure returned normally','error CS']):
                print(line, flush=True)
        return result.returncode
    build = run('build', ['dotnet','build','NumDesTools/NumDesTools.csproj','-c','Debug']+common)
    if build: sys.exit(build)
    result = run('test', ['dotnet','test','NumDesTools.Tests/NumDesTools.Tests.csproj','-c','Debug']+common+['--settings',str(stage/'runsettings.xml'),'--filter','FullyQualifiedName~RestoreBackupRootProbeTests'])
    sys.exit(result)
finally:
    for p, content in prior.items():
        if content is None: p.unlink(missing_ok=True)
        else: p.write_bytes(content)

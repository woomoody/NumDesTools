"""Fail-closed Windows Scanner TxF synthetic test command.

Tests and artifacts are confined to RUNNER_TEMP; no restore, packaging, deployment,
production CLI invocation or user configuration is performed. The CI workflow must
provide correctly restored assets before invoking this script.
"""
from __future__ import annotations
import argparse
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET

EXPECTED = 72
REQUIRED = ('MacroWorkbook_RealDispatch_MatchesFrozenLegacyPublisher',)
FILTER = ('FullyQualifiedName!~Dispatch_Success_ReopensValuesStylesMetadataAclAndAlternateStream'
          '&FullyQualifiedName!~Dispatch_ReadDenied_RefusesAndRestoresScratchAcl')
EXCLUDED = ('Dispatch_Success_ReopensValuesStylesMetadataAclAndAlternateStream',
            'Dispatch_ReadDenied_RefusesAndRestoresScratchAcl')
NS = {'t': 'http://microsoft.com/schemas/VisualStudio/TeamTest/2010'}
FLAGS = ['--no-restore', '--disable-build-servers', '-m:1',
         '-p:EnablePackaging=false', '-p:RunPostBuildEvent=Never',
         '-p:RunExcelDnaBuild=false', '-p:RunExcelDnaPack=false',
         '-p:RunExcelDnaClean=false', '-p:RunExcelDnaSetDebuggerOptions=false',
         '-p:ConflictMenuPackagingInnerBuild=true', '-p:NuGetAudit=false']


def commands(project: Path, artifacts: Path, results: Path, settings: Path):
    build = ['dotnet', 'build', str(project), '--artifacts-path', str(artifacts), *FLAGS, '-v:q']
    test = ['dotnet', 'test', str(project), '--no-build', '--artifacts-path', str(artifacts),
            *FLAGS, '--settings', str(settings), '--results-directory', str(results),
            '--filter', FILTER, '--logger', 'trx;LogFileName=scanner-txf.trx', '-v:normal']
    return build, test


def validate_results(path: Path, returncode: int) -> int:
    if returncode != 0:
        raise ValueError(f'dotnet test failed with exit code {returncode}')
    if not path.is_file():
        raise ValueError('test result TRX was not produced; zero tests is not success')
    try:
        tree = ET.parse(path)
        summary = tree.find('.//t:ResultSummary', NS)
        counters = tree.find('.//t:ResultSummary/t:Counters', NS)
        if summary is None or summary.attrib.get('outcome') != 'Completed':
            raise ValueError('TRX summary is not completed')
        if counters is None:
            raise ValueError('TRX counters missing')
        counts = {k: int(counters.attrib.get(k, '-1')) for k in ('total', 'executed', 'passed', 'failed', 'notExecuted')}
        exceptional = {k: int(counters.attrib.get(k, '0')) for k in ('error', 'timeout', 'aborted', 'inconclusive', 'passedButRunAborted', 'notRunnable', 'disconnected', 'inProgress', 'pending')}
        results = tree.findall('.//t:Results/t:UnitTestResult', NS)
    except (ET.ParseError, ValueError) as ex:
        raise ValueError(f'invalid test result: {ex}') from ex
    names = [item.attrib.get('testName', '') for item in results]
    if counts != {'total':EXPECTED, 'executed':EXPECTED, 'passed':EXPECTED, 'failed':0, 'notExecuted':0}:
        raise ValueError(f'unexpected TRX counters: {counts}')
    if any(exceptional.values()):
        raise ValueError(f'exceptional TRX counters: {exceptional}')
    if len(results) != EXPECTED or len(set(names)) != EXPECTED or any(item.attrib.get('outcome') != 'Passed' for item in results):
        raise ValueError('TRX individual results are incomplete, repeated or not passed')
    if any(not name or any(excluded in name for excluded in EXCLUDED) for name in names):
        raise ValueError('an excluded ACL test or unnamed test was executed')
    if any(sum(required in name for name in names) != 1 for required in REQUIRED):
        raise ValueError('required synthetic macro regression is missing or repeated')
    return len(results)


def run_suite(source: Path, runner_temp: Path, artifacts: Path) -> int:
    if not runner_temp.is_absolute() or not artifacts.is_absolute():
        raise ValueError('RUNNER_TEMP and artifacts must be absolute')
    runner_temp = runner_temp.resolve()
    artifacts = artifacts.resolve()
    if not runner_temp.is_absolute() or not artifacts.is_relative_to(runner_temp):
        raise ValueError('artifacts must be inside the absolute RUNNER_TEMP directory')
    source = source.resolve()
    project = source / 'tests/ActivityWriterRaceTests/ActivityWriterRaceTests.csproj'
    if not project.is_file():
        raise ValueError('Scanner TxF test project not found')
    packages = os.environ.get('NUGET_PACKAGES')
    if not packages or not Path(packages).is_absolute() or not Path(packages).is_dir():
        raise ValueError('NUGET_PACKAGES must identify the existing absolute local package cache')
    runner_temp.mkdir(parents=True, exist_ok=True)
    root = Path(tempfile.mkdtemp(prefix='scanner-txf-ci-', dir=runner_temp))
    for name in ('home', 'appdata', 'localappdata', 'temp', 'results'):
        (root/name).mkdir()
    settings = root/'serial.runsettings'
    settings.write_text('<RunSettings><RunConfiguration><MaxCpuCount>1</MaxCpuCount></RunConfiguration><xUnit><MaxParallelThreads>1</MaxParallelThreads><ParallelizeTestCollections>false</ParallelizeTestCollections></xUnit></RunSettings>', encoding='utf-8')
    empty_git = root/'empty-gitconfig'; empty_git.touch()
    # Do not inherit arbitrary CI/user credentials into the test host or its
    # owned subprocesses; keep only OS/tool discovery variables and local cache.
    allowed = {'PATH', 'SYSTEMROOT', 'WINDIR', 'SYSTEMDRIVE', 'PATHEXT', 'COMSPEC',
               'PROGRAMFILES', 'PROGRAMFILES(X86)', 'PROGRAMW6432', 'COMMONPROGRAMFILES',
               'COMMONPROGRAMFILES(X86)', 'COMMONPROGRAMW6432', 'PROCESSOR_ARCHITECTURE',
               'PROCESSOR_IDENTIFIER', 'PROCESSOR_LEVEL', 'PROCESSOR_REVISION',
               'NUMBER_OF_PROCESSORS', 'DOTNET_ROOT', 'DOTNET_ROOT(X86)', 'NUGET_PACKAGES'}
    env = {k: os.environ[k] for k in os.environ if k.upper() in allowed}
    env.update({'HOME':str(root/'home'), 'USERPROFILE':str(root/'home'), 'DOTNET_CLI_HOME':str(root/'home'),
                'APPDATA':str(root/'appdata'), 'LOCALAPPDATA':str(root/'localappdata'),
                'TMP':str(root/'temp'), 'TEMP':str(root/'temp'), 'TMPDIR':str(root/'temp'),
                'GIT_CONFIG_GLOBAL':str(empty_git), 'GIT_CONFIG_SYSTEM':str(empty_git), 'GIT_CONFIG_NOSYSTEM':'1',
                'GIT_TERMINAL_PROMPT':'0', 'DOTNET_PROCESSOR_COUNT':'2', 'DOTNET_CLI_TELEMETRY_OPTOUT':'1',
                'DOTNET_SKIP_FIRST_TIME_EXPERIENCE':'1', 'DOTNET_NOLOGO':'1', 'NUMDESTOOLS_RUN_LOCAL_DATA':'0',
                'NUMDESTOOLS_TEST_REPO_ROOT':str(source)})
    build, test = commands(project, artifacts, root/'results', settings)
    # Existing generated props may use $(UserProfile), which this runner isolates.
    # Explicitly point MSBuild at the already-populated local cache; never restore.
    package_property = '-p:NuGetPackageRoot=' + str(Path(packages).resolve()) + os.sep
    build.append(package_property)
    test.append(package_property)
    result = subprocess.run(build, cwd=root, env=env, check=False)
    if result.returncode:
        raise ValueError(f'dotnet build failed with exit code {result.returncode}; no test was run')
    result = subprocess.run(test, cwd=root, env=env, check=False)
    total = validate_results(root/'results/scanner-txf.trx', result.returncode)
    print(f'Scanner TxF: {total} passed; two ACL tests excluded. TRX: {root / "results/scanner-txf.trx"}', flush=True)
    return total


def main(argv=None):
    parser = argparse.ArgumentParser()
    parser.add_argument('--source-root', type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument('--artifacts', type=Path)
    args = parser.parse_args(argv)
    temp = os.environ.get('RUNNER_TEMP')
    if not temp or not Path(temp).is_absolute():
        print('RUNNER_TEMP must be an absolute isolated scratch directory', file=sys.stderr)
        return 2
    runner_temp = Path(temp)
    try:
        run_suite(args.source_root, runner_temp, args.artifacts or runner_temp/'numdestools-artifacts')
        return 0
    except (OSError, ValueError) as ex:
        print(f'Scanner TxF gate failed: {ex}', file=sys.stderr)
        return 1


if __name__ == '__main__':
    sys.exit(main())

"""Build and run the never-shown WPF harness under the shared Windows build lock."""
import msvcrt
import os
from pathlib import Path
import subprocess
import sys
import time

root = Path(__file__).resolve().parents[2]
scratch = Path(os.environ.get('NUMDESTOOLS_SUPERFIND_UI_SCRATCH', Path.home() / 'AppData/Local/hermes/cache/scratch/superfind-ui-harness'))
scratch.mkdir(parents=True, exist_ok=True)
config = scratch / 'NuGet.Config'
config.write_text('<configuration><packageSources><clear /></packageSources></configuration>', encoding='utf-8')
lockpath = scratch.parent / 'numdestools-superfind-shared-build.lock'
env = os.environ.copy()
env.update(DOTNET_CLI_HOME=str(scratch / 'home'), DOTNET_CLI_TELEMETRY_OPTOUT='1', DOTNET_NOLOGO='1', DOTNET_GENERATE_ASPNET_CERTIFICATE='false', DOTNET_SKIP_FIRST_TIME_EXPERIENCE='1', DOTNET_PROCESSOR_COUNT='2', TMPDIR=str(scratch), TEMP=str(scratch), TMP=str(scratch), NUMDESTOOLS_CONFIG_PATH=str(scratch / 'config.json'), NUMDESTOOLS_LOG_PATH=str(scratch / 'plugin.log'))
env.setdefault('NUGET_PACKAGES', str(Path.home() / '.nuget/packages'))
env.pop('ANTHROPIC_AUTH_TOKEN', None)
scenarios = 'undo-boundary redo-boundary redo-undo-boundary moved recreated partial-undo move-undo grouped-undo grouped-redo branch unsafe-branch multiple-boundaries insert-cr insert-undo reset replace multi-unsafe-undo text-after-unsafe'.split()
with open(lockpath, 'a+b') as lock:
    lock.seek(0, 2)
    if lock.tell() == 0:
        lock.write(b'0')
        lock.flush()
    deadline = time.monotonic() + 120
    while True:
        try:
            lock.seek(0)
            msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
            break
        except OSError:
            if time.monotonic() >= deadline:
                raise TimeoutError('shared build lock timed out')
            time.sleep(.25)
    try:
        print('Shared build lock acquired', flush=True)
        cmd = ['dotnet', 'build', 'tests/SuperFindUiHarness/SuperFindUiHarness.csproj', '--configfile', str(config), '--disable-build-servers', '-m:1', '-p:NuGetAudit=false', '-p:BaseIntermediateOutputPath=' + str(scratch / 'obj') + '/', '-p:OutputPath=' + str(scratch / 'bin') + '/', '-p:ImportDirectoryBuildProps=false', '-p:ImportDirectoryBuildTargets=false', '-p:GeneratePackageOnBuild=false', '-v:minimal']
        result = subprocess.run(cmd, cwd=root, env=env, timeout=120)
        if result.returncode:
            sys.exit(result.returncode)
        failures = []
        for scenario in scenarios:
            result = subprocess.run(['dotnet', str(scratch / 'bin/SuperFindUiHarness.dll'), scenario], cwd=root, env=env, timeout=25)
            if result.returncode:
                failures.append((scenario, result.returncode))
        print('RESULT:', len(scenarios) - len(failures), '/', len(scenarios), 'passed; failures:', failures, flush=True)
        if failures:
            sys.exit(1)
    finally:
        lock.seek(0)
        msvcrt.locking(lock.fileno(), msvcrt.LK_UNLCK, 1)
        print('Shared build lock released', flush=True)

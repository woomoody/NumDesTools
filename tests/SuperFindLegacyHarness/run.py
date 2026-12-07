"""Compile the live Ctrl+Alt+F command against fakes, without Excel or UI."""
from pathlib import Path
import os
import shutil
import subprocess
import sys

root = Path(__file__).resolve().parents[2]
scratch = Path(os.environ.get("NUMDESTOOLS_LEGACY_SCRATCH", Path.home() / "AppData/Local/hermes/cache/scratch/superfind-legacy-harness"))
scratch.mkdir(parents=True, exist_ok=True)
config = scratch / "NuGet.Config"
config.write_text("<configuration><packageSources><clear /></packageSources></configuration>", encoding="utf-8")
for name in ("Program.cs", "SuperFindLegacyHarness.csproj"):
    shutil.copyfile(Path(__file__).parent / name, scratch / name)
source = (root / "NumDesTools/NumDesAddIn.Commands.cs").read_text(encoding="utf-8-sig")
start = source.index('    [ExcelCommand(ShortCut = "^%f")]')
end = source.index('    private static UI.BatchReplacePanel', start)
(scratch / "ProductCommand.cs").write_text("using System.Diagnostics;\nusing System.Linq;\npublic partial class NumDesAddIn {\n" + source[start:end] + "}\n", encoding="utf-8")
env = os.environ.copy()
env.update(DOTNET_PROCESSOR_COUNT="2", TMPDIR=str(scratch), TEMP=str(scratch), TMP=str(scratch),
           NUMDESTOOLS_CONFIG_PATH=str(scratch / "config.json"), NUMDESTOOLS_LOG_PATH=str(scratch / "plugin.log"),
           DOTNET_CLI_HOME=str(scratch / "home"), DOTNET_GENERATE_ASPNET_CERTIFICATE="false",
           DOTNET_SKIP_FIRST_TIME_EXPERIENCE="1", DOTNET_CLI_TELEMETRY_OPTOUT="1", NUGET_PACKAGES=str(Path.home() / ".nuget/packages"))
command = ["dotnet", "build", str(scratch / "SuperFindLegacyHarness.csproj"), "--configfile", str(config),
           "-p:NuGetAudit=false", "-p:EnablePackaging=false", "-m:1", "--disable-build-servers", "--nologo", "--artifacts-path", str(scratch / "artifacts")]
subprocess.run(command, env=env, check=True)
dll = scratch / "artifacts/bin/SuperFindLegacyHarness/debug/SuperFindLegacyHarness.dll"
result = subprocess.run(["dotnet", str(dll), *sys.argv[1:]], env=env)
sys.exit(result.returncode)

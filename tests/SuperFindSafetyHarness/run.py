"""Run the exact live command body with managed boundaries; never start Excel or a UI."""
from pathlib import Path
import os
import shutil
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[2]
SCRATCH = Path(os.environ.get("NUMDESTOOLS_SUPERFIND_SCRATCH", Path.home() / "AppData/Local/hermes/cache/scratch/superfind-safety-harness"))
SCRATCH.mkdir(parents=True, exist_ok=True)
nuget_config = SCRATCH / "NuGet.Config"
nuget_config.write_text("<configuration><packageSources><clear /></packageSources></configuration>", encoding="utf-8")
for filename in ("Program.cs", "SuperFindSafetyHarness.csproj"):
    shutil.copyfile(Path(__file__).parent / filename, SCRATCH / filename)
source = (ROOT / "NumDesTools/NumDesAddIn.Commands.cs").read_text(encoding="utf-8-sig")
start = source.index('    [ExcelCommand(ShortCut = "^%f")]')
end = source.index('    private static UI.BatchReplacePanel', start)
(SCRATCH / "ProductCommand.cs").write_text(
    "using System.Diagnostics;\nusing System.Linq;\npublic partial class NumDesAddIn {\n" + source[start:end] + "}\n",
    encoding="utf-8",
)
env = os.environ.copy()
env.update(DOTNET_PROCESSOR_COUNT="2", TMPDIR=str(SCRATCH), TEMP=str(SCRATCH), TMP=str(SCRATCH),
           NUMDESTOOLS_CONFIG_PATH=str(SCRATCH / "config.json"), NUMDESTOOLS_LOG_PATH=str(SCRATCH / "plugin.log"),
           DOTNET_CLI_HOME=str(SCRATCH / "home"), DOTNET_GENERATE_ASPNET_CERTIFICATE="false",
           DOTNET_SKIP_FIRST_TIME_EXPERIENCE="1", DOTNET_CLI_TELEMETRY_OPTOUT="1")
env.setdefault("NUGET_PACKAGES", str(Path.home() / ".nuget/packages"))
env.pop("ANTHROPIC_AUTH_TOKEN", None)
artifacts = SCRATCH / "artifacts"
subprocess.run(["dotnet", "build", str(SCRATCH / "SuperFindSafetyHarness.csproj"),
                "--configfile", str(nuget_config), "-p:NuGetAudit=false",
                "--artifacts-path", str(artifacts), "-m:1", "--disable-build-servers", "--nologo"], env=env, check=True)
dll = artifacts / "bin/SuperFindSafetyHarness/debug/SuperFindSafetyHarness.dll"
scenarios = sys.argv[1:] or ["unchanged", "edit", "formula", "newline", "moved", "bulk-edit", "bulk-two", "single-text", "single-long", "single-unchanged", "single-formula", "single-number", "single-stale", "single-workbook", "single-array", "single-spill", "single-coerce", "single-inject", "single-writefail", "single-empty", "tx-clear", "tx-clear-fail", "tx-before", "tx-after", "tx-restorefail", "tx-restorethrows", "tx-stale", "tx-cancel", "tx-format", "tx-merged"]
status = 0
for scenario in scenarios:
    result = subprocess.run(["dotnet", str(dll), scenario], env=env)
    status |= result.returncode
sys.exit(status)

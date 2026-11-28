"""No-window STA: live command + actual WPF window, managed fake Excel boundary."""
from pathlib import Path
import os
import subprocess
import sys
root = Path(__file__).resolve().parents[2]
scratch = Path.home() / "AppData/Local/hermes/cache/scratch/superfind-integrated"
scratch.mkdir(parents=True, exist_ok=True)
source = (root / "NumDesTools/NumDesAddIn.Commands.cs").read_text(encoding="utf-8-sig")
start = source.index('    [ExcelCommand(ShortCut = "^%f")]')
end = source.index('    private static UI.BatchReplacePanel', start)
command = scratch / "ProductCommand.cs"
command.write_text("using System.Diagnostics;\nusing System.Linq;\nusing MessageBox = HarnessMessageBox;\npublic partial class NumDesAddIn {\n" + source[start:end] + "}\n", encoding="utf-8")
env = os.environ.copy()
env.update(DOTNET_PROCESSOR_COUNT="2", TMPDIR=str(scratch), TMP=str(scratch), TEMP=str(scratch), NUMDESTOOLS_CONFIG_PATH=str(scratch / "config.json"), NUMDESTOOLS_LOG_PATH=str(scratch / "plugin.log"))
env.pop("ANTHROPIC_AUTH_TOKEN", None)
project = Path(__file__).with_name("SuperFindIntegrationHarness.csproj")
artifacts = scratch / "artifacts"
subprocess.run(["dotnet", "build", str(project), "-c", "Debug", "--artifacts-path", str(artifacts), "-m:1", "--disable-build-servers", "-p:SuperFindCommandPath=" + str(command), "--nologo"], env=env, check=True)
dll = artifacts / "bin/SuperFindIntegrationHarness/debug/SuperFindIntegrationHarness.dll"
status = 0
for scenario in sys.argv[1:] or ["replace", "moved", "cancel"]:
    status |= subprocess.run(["dotnet", str(dll), scenario], env=env).returncode
sys.exit(status)

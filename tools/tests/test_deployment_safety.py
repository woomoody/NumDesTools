"""Real deploy.ps1 regression tests; ALL writes stay under TMPDIR scratch.
Run: python tools/tests/test_deployment_safety.py -v
Requires PowerShell 7; dotnet/cargo are disposable external command stubs.
"""
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest

REPO = Path(__file__).resolve().parents[2]
SCRIPT = REPO / "tools" / "deploy.ps1"


class DeploymentSafetyTests(unittest.TestCase):
    def setUp(self):
        scratch = os.environ.get("TMPDIR")
        if not scratch:
            self.fail("TMPDIR must point at an explicit scratch directory")
        self.temp = tempfile.TemporaryDirectory(prefix="ndt-deploy-", dir=scratch)
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.repo = self.root / "repo"
        self.home = self.root / "home"
        self.dest = self.home / ".local" / "bin"
        self.fixture = self.root / "fixture"
        self.mockbin = self.root / "mockbin"
        for directory in (self.repo / "tools", self.dest, self.fixture, self.mockbin):
            directory.mkdir(parents=True)
        # A copied REAL script also makes the pre-seam regression safe on old revisions.
        self.script = self.repo / "tools" / "deploy.ps1"
        shutil.copyfile(SCRIPT, self.script)
        self.log = self.root / "commands.jsonl"
        self.env = dict(os.environ, USERPROFILE=str(self.home), HOME=str(self.home),
                        TMP=str(self.root), TEMP=str(self.root), TMPDIR=str(self.root),
                        NDT_FIXTURE=str(self.fixture), NDT_COMMAND_LOG=str(self.log),
                        NDT_BUILD_EXIT="0")
        self.env["PATH"] = str(self.mockbin) + os.pathsep + os.environ["PATH"]
        mock = self.mockbin / "build.py"
        mock.write_text('''import json, os, pathlib, shutil, sys
args = sys.argv[1:]
with open(os.environ["NDT_COMMAND_LOG"], "a", encoding="utf-8") as log:
    log.write(json.dumps(args) + "\\n")
code = int(os.environ["NDT_BUILD_EXIT"])
if code:
    print("fixture build failed", file=sys.stderr)
    sys.exit(code)
if os.environ.get("NDT_NO_OUTPUT") == "1": sys.exit(0)
for flag in ("--output", "-o", "--target-dir"):
    if flag in args:
        target = pathlib.Path(args[args.index(flag) + 1])
        if flag == "--target-dir": target /= "release"
        shutil.copytree(os.environ["NDT_FIXTURE"], target, dirs_exist_ok=True)
        break
''', encoding="utf-8")
        for command in ("dotnet", "cargo"):
            (self.mockbin / (command + ".cmd")).write_text(
                f'@"{sys.executable}" "{mock}" {command} %*\n@exit /b %errorlevel%\n', encoding="utf-8")

    def scanner(self):
        project = self.repo / "NumDesTools.Scanner"
        project.mkdir()
        (project / "NumDesTools.Scanner.csproj").write_text("<Project />", encoding="utf-8")
        self.write(self.fixture / "NumDesTools.Scanner.exe", "apphost-same")
        self.write(self.fixture / "NumDesTools.Scanner.dll", "new-managed-code")
        self.write(self.fixture / "NumDesTools.Scanner.runtimeconfig.json", '{}')
        self.write(self.fixture / "NumDesTools.Scanner.deps.json", json.dumps({
            "targets": {".NETCoreApp,Version=v9.0": {
                "NumDesTools.Scanner/1.0.0": {"runtime": {"NumDesTools.Scanner.dll": {}}},
                "Dependency/1.0": {"runtime": {"Dependency.dll": {}},
                    "runtimeTargets": {"runtimes/win-x64/native/fixture.dll": {"assetType": "native", "rid": "win-x64"}}}}}}))
        self.write(self.fixture / "Dependency.dll", "new-dependency")
        self.write(self.fixture / "runtimes/win-x64/native/fixture.dll", "new-native")
        output = project / "bin/Debug/net9.0-windows"
        shutil.copytree(self.fixture, output)
        shutil.copytree(self.fixture, self.dest / "ScannerApp")
        self.write(self.dest / "ScannerApp/NumDesTools.Scanner.dll", "old-managed-code")
        self.write(self.dest / "ScannerApp/runtimes/win-x64/native/fixture.dll", "old-native")
        self.write(self.dest / "Scanner.cmd", "old shim")
        return output

    @staticmethod
    def write(path, text):
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(text, encoding="utf-8")

    @staticmethod
    def hashes(path):
        return {p.relative_to(path).as_posix(): hashlib.sha256(p.read_bytes()).hexdigest()
                for p in path.rglob("*") if p.is_file()}

    def deploy(self, tools, *extra, injection=""):
        wrapper = self.root / "run.ps1"
        wrapper.write_text("$ErrorActionPreference = 'Stop'\n" + injection + "\n& '" +
                           str(self.script).replace("'", "''") + "' -Tools '" + tools +
                           "' " + " ".join(extra) + "\n", encoding="utf-8")
        return subprocess.run(["pwsh", "-NoProfile", "-NonInteractive", "-File", str(wrapper)],
                              env=self.env, cwd=self.root, capture_output=True, text=True,
                              encoding="utf-8", errors="replace", timeout=40)

    def test_dll_only_change_deploys_full_tree_and_rechecks_hashes(self):
        self.scanner()
        expected = self.hashes(self.fixture)
        result = self.deploy("Scanner", "-SkipBuild")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertEqual(expected, self.hashes(self.dest / "ScannerApp"))
        self.assertIn("UPDATED", result.stdout)
        self.assertIn("verified", result.stdout)
        self.assertIn("NumDesTools.Scanner.exe", (self.dest / "Scanner.cmd").read_text())
        result = self.deploy("cs:Scanner", "-SkipBuild")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertIn("current", result.stdout)

    def test_missing_dependency_rejected_before_touching_installation(self):
        output = self.scanner()
        (output / "runtimes/win-x64/native/fixture.dll").unlink()
        before = self.hashes(self.dest)
        result = self.deploy("Scanner", "-SkipBuild")
        self.assertNotEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertIn("Missing dependency", result.stdout + result.stderr)
        self.assertEqual(before, self.hashes(self.dest))

    def test_interrupted_copy_preserves_existing_installation(self):
        self.scanner()
        before = self.hashes(self.dest)
        result = self.deploy("Scanner", "-SkipBuild", injection=r'''
function Copy-Item {
    [CmdletBinding()] param([Parameter(ValueFromPipeline=$true)] $InputObject,
        [string] $Destination, [switch] $Recurse, [switch] $Force)
    process {
        Microsoft.PowerShell.Management\Copy-Item -LiteralPath $InputObject.FullName -Destination $Destination -Recurse -Force
        if ($InputObject.Name -eq 'NumDesTools.Scanner.dll') { throw 'simulated interrupted copy' }
    }
}
''')
        self.assertNotEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertIn("simulated interrupted copy", result.stdout + result.stderr)
        self.assertEqual(before, self.hashes(self.dest))

    def test_target_readback_failure_rolls_back_installation(self):
        self.scanner()
        before = self.hashes(self.dest)
        result = self.deploy("Scanner", "-SkipBuild", injection=r'''
function Move-Item {
    [CmdletBinding()] param([string] $LiteralPath, [string] $Destination)
    Microsoft.PowerShell.Management\Move-Item -LiteralPath $LiteralPath -Destination $Destination
    if ($LiteralPath -like '*.stage-*' -and $Destination -like '*ScannerApp') {
        [IO.File]::WriteAllText((Join-Path $Destination 'NumDesTools.Scanner.dll'), 'corrupted-after-move')
    }
}
''')
        self.assertNotEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertIn("Payload verification failed", result.stdout + result.stderr)
        self.assertEqual(before, self.hashes(self.dest))

    def test_success_exit_without_fresh_output_is_not_success(self):
        self.scanner()
        tool = self.repo / "tools/lazytoken"
        self.write(tool / "Cargo.toml", '[package]\nname = "lazytoken"\n')
        self.write(tool / "target/release/lazytoken.exe", "stale build")
        self.write(self.dest / "lazytoken.exe", "installed")
        before = self.hashes(self.dest)
        self.env["NDT_NO_OUTPUT"] = "1"
        for alias in ("Scanner", "lazytoken"):
            with self.subTest(alias=alias):
                result = self.deploy(alias)
                self.assertNotEqual(0, result.returncode, result.stdout + result.stderr)
                self.assertIn("Missing build output", result.stdout + result.stderr)
                self.assertEqual(before, self.hashes(self.dest))

    def test_localized_dependency_uses_sdk_locale_directory(self):
        output = self.scanner()
        deps_path = output / "NumDesTools.Scanner.deps.json"
        deps = json.loads(deps_path.read_text())
        deps["targets"][".NETCoreApp,Version=v9.0"]["Dependency/1.0"]["resources"] = {
            "lib/net9.0/zh-Hans/Dependency.resources.dll": {"locale": "zh-Hans"}}
        self.write(deps_path, json.dumps(deps))
        self.write(output / "zh-Hans/Dependency.resources.dll", "localized fixture")
        result = self.deploy("Scanner", "-SkipBuild")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertEqual(self.hashes(output), self.hashes(self.dest / "ScannerApp"))

    def test_invalid_target_is_an_error_not_successful_skip(self):
        for target in ("ScannerTypo", "cs:Missing", "bad:Scanner", "rust:../outside"):
            with self.subTest(target=target):
                result = self.deploy(target, "-SkipBuild")
                self.assertNotEqual(0, result.returncode, result.stdout + result.stderr)
                self.assertEqual({}, self.hashes(self.dest))

    def test_fresh_build_isolated_and_disables_all_packaging(self):
        self.scanner()
        result = self.deploy("Scanner")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        command = json.loads(self.log.read_text().splitlines()[0])
        for flag in ("--artifacts-path", "--output", "-p:EnablePackaging=false",
                     "-p:RunExcelDnaPack=false", "-p:RunPostBuildEvent=Never",
                     "-p:RunExcelDnaSetDebuggerOptions=false", "-p:ConflictMenuPackagingInnerBuild=true"):
            self.assertIn(flag, command)
        self.assertTrue(Path(command[command.index("--output") + 1]).is_relative_to(self.root))
        self.assertEqual(self.hashes(self.fixture), self.hashes(self.dest / "ScannerApp"))

    def test_rust_copy_corruption_preserves_existing_installation(self):
        tool = self.repo / "tools/lazytoken"
        self.write(tool / "Cargo.toml", '[package]\nname = "lazytoken"\n')
        self.write(tool / "target/release/lazytoken.exe", "new build")
        self.write(self.dest / "lazytoken.exe", "installed")
        before = self.hashes(self.dest)
        result = self.deploy("lazytoken", "-SkipBuild", injection=r'''
function Copy-Item {
    param([string] $Path, [string] $Destination, [switch] $Force, [string] $LiteralPath)
    if (!$LiteralPath) { $LiteralPath = $Path }
    Microsoft.PowerShell.Management\Copy-Item -LiteralPath $LiteralPath -Destination $Destination -Force
    [IO.File]::WriteAllText($Destination, 'corrupted-copy')
}
''')
        self.assertNotEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertEqual(before, self.hashes(self.dest))

    def test_scanner_alias_and_explicit_roots_resolve_real_project(self):
        self.scanner()
        # Place the script outside the fixture repo so ignoring -RepoRoot is observable.
        detached = self.root / "detached/tools/deploy.ps1"
        detached.parent.mkdir(parents=True)
        shutil.copyfile(SCRIPT, detached)
        self.script = detached
        self.env["NDT_BUILD_EXIT"] = "43"
        for alias in ("Scanner", "cs:Scanner"):
            with self.subTest(alias=alias):
                if self.log.exists():
                    self.log.unlink()
                result = self.deploy(alias, f"-RepoRoot '{self.repo}'", f"-DestDir '{self.dest}'")
                self.assertNotEqual(0, result.returncode, result.stdout + result.stderr)
                self.assertTrue(self.log.exists(), "No build invoked for Scanner")
                commands = [json.loads(line) for line in self.log.read_text().splitlines()]
                self.assertEqual(1, len(commands))
                self.assertEqual(str(self.repo / "NumDesTools.Scanner/NumDesTools.Scanner.csproj"), commands[0][2])
                self.assertIn("43", result.stdout + result.stderr)

    def test_failed_dotnet_build_never_uses_old_output(self):
        self.scanner()
        before = self.hashes(self.dest)
        self.env["NDT_BUILD_EXIT"] = "41"
        result = self.deploy("cs:Scanner")
        self.assertNotEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertIn("41", result.stdout + result.stderr)
        self.assertEqual(before, self.hashes(self.dest))
        self.assertNotIn("current (", result.stdout)

    def test_failed_cargo_build_never_uses_old_output(self):
        tool = self.repo / "tools/lazytoken"
        self.write(tool / "Cargo.toml", '[package]\nname = "lazytoken"\n')
        self.write(tool / "target/release/lazytoken.exe", "stale build")
        self.write(self.dest / "lazytoken.exe", "installed")
        before = self.hashes(self.dest)
        self.env["NDT_BUILD_EXIT"] = "42"
        result = self.deploy("lazytoken")
        self.assertNotEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertIn("42", result.stdout + result.stderr)
        self.assertEqual(before, self.hashes(self.dest))


if __name__ == "__main__":
    unittest.main()

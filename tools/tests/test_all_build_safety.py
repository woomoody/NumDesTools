"""Exercise the actual WT launcher in a disposable repository, never launch Excel.
Native build commands are explicit fixture adapters; no claimed real build here.
"""
import ctypes
from contextlib import contextmanager
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest

REPO = Path(__file__).resolve().parents[2]


class AllBuildSafetyTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="ndt-all-", dir=os.environ["TMPDIR"])
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.repo = self.root / "fixture repo"
        self.tools = self.repo / "tools"
        self.tools.mkdir(parents=True)
        for source in (REPO / "tools").glob("*NumDesTools*.ps1"):
            shutil.copyfile(source, self.tools / source.name)
        self.script = self.tools / "Debug-NumDesTools.ps1"
        (self.repo / "NumDesTools.sln").write_text("explicit solution fixture", encoding="utf-8")
        for project in ("NumDesTools", "NumDesTools.Scanner", "NumDesTools.Core"):
            folder = self.repo / project
            folder.mkdir()
            (folder / (project + ".csproj")).write_text("<Project />", encoding="utf-8")
        for name in ("conflict-tui", "future-tool"):
            self.crate(name)
        self.log = self.root / "calls.jsonl"
        self.native = self.root / "native.py"
        self.native.write_text('''import json, os, pathlib, sys
kind, *args = sys.argv[1:]
with open(os.environ["NDT_TEST_LOG"], "a", encoding="utf-8") as out:
    out.write(json.dumps({"kind": kind, "args": args,
                          "processor_count": os.environ.get("DOTNET_PROCESSOR_COUNT"),
                          "cargo_jobs": os.environ.get("CARGO_BUILD_JOBS"),
                          "cwd": str(pathlib.Path.cwd())}) + "\\n")
repo = pathlib.Path(os.environ["NDT_TEST_REPO"])
if kind == "cargo":
    if os.environ.get("NDT_TEST_CARGO_FAIL"):
        sys.exit(23)
    manifest = pathlib.Path(args[args.index("--manifest-path") + 1])
    target = pathlib.Path(args[args.index("--target-dir") + 1]) if "--target-dir" in args else manifest.parent / "target"
    exe = target / "release" / (manifest.parent.name + ".exe")
    exe.parent.mkdir(parents=True, exist_ok=True)
    exe.write_text("explicit rust output fixture", encoding="utf-8")
    if os.environ.get("NDT_TEST_NO_CARGO_OUTPUT") != "1":
        print(json.dumps({"reason": "compiler-artifact", "executable": str(exe)}))
        print(json.dumps({"reason": "build-finished", "success": True}))
elif kind == "dotnet":
    if os.environ.get("NDT_TEST_DOTNET_FAIL"):
        print("explicit fixture compiler error stdout", flush=True)
        print("explicit fixture compiler error stderr", file=sys.stderr, flush=True)
        sys.exit(24)
    config = args[args.index("-c") + 1]
    if os.environ.get("NDT_TEST_UTF8_OUTPUT") == "1":
        message = "\\u6b63\\u5728\\u6253\\u5305\\uff1a\\u4e2d\\u6587\\u8def\\u5f84\\uff0c\\u6784\\u5efa\\u6210\\u529f\\uff0c0 \\u4e2a\\u9519\\u8bef\\u3002"
        sys.stdout.buffer.write((message + "\\n").encode("utf-8"))
        sys.stdout.buffer.flush()
    xll = repo / "NumDesTools/bin" / config / "net9.0-windows/NumDesTools-AddIn64.xll"
    xll.parent.mkdir(parents=True, exist_ok=True)
    xll.write_text("explicit xll output fixture", encoding="utf-8")
''', encoding="utf-8")
        mock = self.root / "mockbin"
        mock.mkdir()
        for command in ("dotnet", "cargo"):
            (mock / (command + ".cmd")).write_text(
                f'@"{sys.executable}" "{self.native}" {command} %*\n@exit /b %errorlevel%\n', encoding="utf-8")
        self.env = dict(os.environ, PATH=str(mock) + os.pathsep + os.environ["PATH"],
                        USERPROFILE=str(self.root / "home"), HOME=str(self.root / "home"),
                        LOCALAPPDATA=str(self.root / "local"), TMP=str(self.root),
                        TEMP=str(self.root), TMPDIR=str(self.root),
                        NUMDESTOOLS_BUILD_LOCK_PATH=str(self.root / "build.lock"),
                        NDT_TEST_LOG=str(self.log), NDT_TEST_REPO=str(self.repo))
        self.env.pop("ANTHROPIC_AUTH_TOKEN", None)
        self.wrapper = self.root / "invoke.ps1"
        self.wrapper.write_text(r'''$ErrorActionPreference = 'Stop'
if ($env:NDT_TEST_LEGACY_ENCODING -eq '1') {
    $legacy = [Text.Encoding]::GetEncoding(936)
    [Console]::InputEncoding = $legacy
    [Console]::OutputEncoding = $legacy
    $OutputEncoding = [Text.UTF8Encoding]::new($false)
}
function Test-Path {
    [CmdletBinding()] param([Parameter(Position=0)] $Path, $LiteralPath, $PathType)
    if ($Path -like '*Office*EXCEL.EXE') { return $env:NDT_TEST_OFFICE_MISSING -ne '1' }
    if ($LiteralPath) { return Microsoft.PowerShell.Management\Test-Path -LiteralPath $LiteralPath }
    return Microsoft.PowerShell.Management\Test-Path -Path $Path
}
function Get-Process {
    [CmdletBinding()] param([Parameter(Position=0)] $Name, $Id)
    if ($env:NDT_TEST_EXCEL -eq '1' -and ($Name -contains 'EXCEL' -or $Name -eq 'EXCEL')) {
        return [pscustomobject]@{ Id=123456; ProcessName='EXCEL'; Name='EXCEL' }
    }
}
function Stop-Process { throw 'MUST NEVER TERMINATE A USER PROCESS' }
function Start-Process {
    [CmdletBinding()] param($FilePath, $ArgumentList, [switch] $PassThru, $WindowStyle)
    @{kind='launch'; path=$FilePath; args=$ArgumentList} | ConvertTo-Json -Compress | Add-Content $env:NDT_TEST_LOG
    if ($PassThru) { return [pscustomobject]@{ Id=987654 } }
}
try {
    & (Join-Path $env:NDT_TEST_REPO 'tools/Debug-NumDesTools.ps1') @args
} catch {
    # Preserve the entire path; PowerShell's rich error view wraps at spaces.
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
}
''', encoding="utf-8")

    def crate(self, name):
        folder = self.tools / name
        folder.mkdir()
        (folder / "Cargo.toml").write_text(f'[package]\nname = "{name}"\nversion = "0.1.0"\n', encoding="utf-8")
        (folder / "Cargo.lock").write_text("# explicit lock fixture\n", encoding="utf-8")

    def invoke(self, *args):
        return subprocess.run(["pwsh", "-NoProfile", "-NonInteractive", "-File", str(self.wrapper), *args],
                              env=self.env, cwd=self.root, capture_output=True, text=True,
                              encoding="utf-8", errors="replace", timeout=30)

    def calls(self):
        return [json.loads(line) for line in self.log.read_text(encoding="utf-8-sig").splitlines()] if self.log.exists() else []

    def test_native_utf8_chinese_survives_legacy_gbk_console(self):
        self.env["NDT_TEST_LEGACY_ENCODING"] = "1"
        self.env["NDT_TEST_UTF8_OUTPUT"] = "1"
        for args in (("-NoLaunch",), ("-Configuration", "Release")):
            with self.subTest(args=args):
                result = self.invoke(*args)
                self.assertEqual(0, result.returncode, result.stdout + result.stderr)
                self.assertIn("正在打包：中文路径，构建成功，0 个错误。", result.stdout)
                self.assertNotIn("\ufffd", result.stdout + result.stderr)

    def test_debug_builds_only_plugin_project_without_rust_or_launch(self):
        self.env["NDT_TEST_CARGO_FAIL"] = "1"
        result = self.invoke("-NoLaunch")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        calls = self.calls()
        self.assertEqual(["dotnet"], [c["kind"] for c in calls])
        command = calls[0]["args"]
        self.assertEqual("build", command[0])
        self.assertIn(str(self.repo / "NumDesTools/NumDesTools.csproj"), command)
        self.assertNotIn(str(self.repo / "NumDesTools.sln"), command)
        self.assertEqual("Debug", command[command.index("-c") + 1])
        self.assertIn("-p:EnablePackaging=false", command)
        self.assertIn("-p:RunExcelDnaPack=false", command)
        self.assertIn("-m:1", command)


    def test_debug_ignores_locked_rust_and_unrelated_scanner_outputs(self):
        with self.loaded_output("tools/conflict-tui/target/release/conflict-tui.exe"), \
                self.loaded_output("NumDesTools.Scanner/bin/Debug/net9.0-windows/NumDesTools.Scanner.dll"):
            result = self.invoke("-NoLaunch")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertEqual(["dotnet"], [c["kind"] for c in self.calls()])

    def test_debug_refuses_locked_plugin_or_core_before_compilation(self):
        self.env["NDT_TEST_EXCEL"] = "1"
        for relative in ("NumDesTools/bin/Debug/net9.0-windows/NumDesTools-AddIn64.xll",
                         "NumDesTools.Core/bin/Debug/net9.0-windows/NumDesTools.Core.dll"):
            with self.subTest(output=relative), self.loaded_output(relative) as target:
                result = self.invoke()
                self.assertNotEqual(0, result.returncode)
                self.assertEqual([], self.calls())
                self.assertIn(str(target), result.stdout + result.stderr)

    def test_isolated_debug_ignores_other_project_outputs(self):
        artifacts = self.repo / "isolated output"
        with self.loaded_output("isolated output/bin/NumDesTools.Scanner/debug_net9.0-windows/NumDesTools.Scanner.dll"):
            result = self.invoke("-NoLaunch", "-ArtifactsPath", str(artifacts))
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertEqual(["dotnet"], [c["kind"] for c in self.calls()])

    def test_release_packaging_allows_unrelated_running_excel(self):
        self.env["NDT_TEST_EXCEL"] = "1"
        result = self.invoke("-Configuration", "Release")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        calls = self.calls()
        self.assertEqual(["cargo", "cargo", "dotnet"], [c["kind"] for c in calls])
        self.assertIn("-p:EnablePackaging=true", calls[-1]["args"])

    def test_release_dotnet_failure_keeps_diagnostic_log_with_both_streams(self):
        self.env["NDT_TEST_DOTNET_FAIL"] = "1"
        result = self.invoke("-Configuration", "Release")
        self.assertNotEqual(0, result.returncode)
        logs = list((self.root / "local" / "NumDesTools" / "build").glob("csharp-failure-*.log"))
        self.assertEqual(1, len(logs), result.stdout + result.stderr)
        text = logs[0].read_text(encoding="utf-8-sig")
        self.assertIn("explicit fixture compiler error stdout", text)
        self.assertIn("explicit fixture compiler error stderr", text)
        self.assertIn(str(logs[0]), result.stdout + result.stderr)

    @contextmanager
    def loaded_output(self, relative_path):
        """An actual Windows read handle denying writes, never a user binary."""
        path = self.repo / relative_path
        path.parent.mkdir(parents=True, exist_ok=True)
        original = b"owned output fixture; must not change while loaded"
        path.write_bytes(original)
        kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel.CreateFileW.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_uint32,
                                      ctypes.c_void_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p]
        kernel.CreateFileW.restype = ctypes.c_void_p
        kernel.CloseHandle.argtypes = [ctypes.c_void_p]
        handle = kernel.CreateFileW(str(path), 0x80000000, 0x00000001, None, 3, 0x80, None)
        if handle == ctypes.c_void_p(-1).value:
            raise ctypes.WinError(ctypes.get_last_error())
        try:
            yield path
            self.assertEqual(original, path.read_bytes())
        finally:
            kernel.CloseHandle(handle)

    def test_release_packaging_refuses_actual_package_lock_before_compilers(self):
        with self.loaded_output("packFromBin/NumDesToolsPack64.xll") as target:
            result = self.invoke("-Configuration", "Release")
        self.assertNotEqual(0, result.returncode)
        self.assertEqual([], self.calls(), "A locked package must be detected before building either language")
        self.assertIn(str(target), result.stdout + result.stderr)

    def test_release_refuses_locked_shared_csharp_outputs_before_compilers(self):
        for relative in ("NumDesTools.Core/bin/Release/net9.0-windows/NumDesTools.Core.dll",
                         "NumDesTools.Scanner/bin/Release/net9.0-windows/NumDesTools.Scanner.exe",
                         "NumDesTools.Scanner/obj/ConflictMenuPublish/Release/NumDesTools.Scanner.exe"):
            with self.subTest(output=relative), self.loaded_output(relative) as target:
                result = self.invoke("-Configuration", "Release")
                self.assertNotEqual(0, result.returncode)
                self.assertEqual([], self.calls())
                self.assertIn(str(target), result.stdout + result.stderr)

    def test_compile_only_ignores_locked_package_and_other_configuration(self):
        with self.loaded_output("packFromBin/NumDesToolsPack64.xll"), \
                self.loaded_output("NumDesTools/bin/Debug/net9.0-windows/NumDesTools.dll"):
            result = self.invoke("-Configuration", "Release", "-NoPackaging")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)

    def test_isolated_release_csharp_build_still_protects_shared_rust_output(self):
        with self.loaded_output("tools/conflict-tui/target/release/conflict-tui.exe") as target:
            result = self.invoke("-Configuration", "Release", "-NoPackaging",
                                 "-ArtifactsPath", str(self.root / "isolated"))
        self.assertNotEqual(0, result.returncode)
        self.assertEqual([], self.calls())
        self.assertIn(str(target), result.stdout + result.stderr)

    def test_isolated_build_protects_its_existing_csharp_outputs(self):
        artifacts = self.repo / "isolated output"
        with self.loaded_output("isolated output/bin/NumDesTools/debug_net9.0-windows/NumDesTools.dll") as target:
            result = self.invoke("-NoLaunch", "-ArtifactsPath", str(artifacts))
        self.assertNotEqual(0, result.returncode)
        self.assertEqual([], self.calls())
        self.assertIn(str(target), result.stdout + result.stderr)

    def test_debug_launches_separate_instance_while_existing_excel_is_running(self):
        self.env["NDT_TEST_EXCEL"] = "1"
        result = self.invoke()
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        calls = self.calls()
        self.assertEqual(["dotnet", "launch"], [c["kind"] for c in calls])
        expected = self.repo / "NumDesTools/bin/Debug/net9.0-windows/NumDesTools-AddIn64.xll"
        self.assertEqual(["/x", '"' + str(expected) + '"'], calls[-1]["args"])
        self.assertNotIn("MUST NEVER TERMINATE", result.stdout + result.stderr)


    def test_another_build_lock_refuses_without_starting_tools(self):
        lock = self.root / "build.lock"
        with lock.open("w+b") as handle:
            handle.write(b"0")
            handle.flush()
            result = self.invoke("-NoLaunch")
        self.assertNotEqual(0, result.returncode)
        self.assertEqual([], self.calls())
        self.assertIn("build", (result.stdout + result.stderr).lower())


    def test_explicit_job_limit_applies_to_all_child_tools(self):
        self.env["DOTNET_PROCESSOR_COUNT"] = "32"
        self.env["CARGO_BUILD_JOBS"] = "32"
        result = self.invoke("-Configuration", "Release", "-BuildJobs", "1")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        for call in self.calls():
            self.assertEqual("1", call["processor_count"])
            self.assertEqual("1", call["cargo_jobs"])


    def test_release_builds_solution_once_with_packaging_and_without_office(self):
        self.env["NDT_TEST_OFFICE_MISSING"] = "1"
        result = self.invoke("-Configuration", "Release")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        calls = self.calls()
        self.assertEqual(["cargo", "cargo", "dotnet"], [c["kind"] for c in calls])
        args = calls[-1]["args"]
        self.assertEqual("Release", args[args.index("-c") + 1])
        self.assertIn(str(self.repo / "NumDesTools.sln"), args)
        manifests = [Path(c["args"][c["args"].index("--manifest-path") + 1]).parent.name for c in calls[:2]]
        self.assertEqual(["conflict-tui", "future-tool"], manifests)
        for call in calls[:2]:
            self.assertIn("--release", call["args"])
            self.assertIn("--locked", call["args"])
        self.assertIn("-p:EnablePackaging=true", args)
        self.assertNotIn("-p:RunPostBuildEvent=Never", args)
        self.assertNotIn("-p:ConflictMenuPackagingInnerBuild=true", args)

    def test_release_compile_only_disables_every_packaging_target(self):
        result = self.invoke("-Configuration", "Release", "-NoPackaging")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        args = self.calls()[-1]["args"]
        for flag in ("-p:EnablePackaging=false", "-p:RunExcelDnaPack=false",
                     "-p:RunPostBuildEvent=Never", "-p:ConflictMenuPackagingInnerBuild=true"):
            self.assertIn(flag, args)
        self.assertFalse(any(c["kind"] == "launch" for c in self.calls()))

    def test_failed_rust_stops_solution_and_releases_build_lock(self):
        self.env["NDT_TEST_CARGO_FAIL"] = "1"
        failed = self.invoke("-Configuration", "Release")
        self.assertNotEqual(0, failed.returncode)
        self.assertEqual(["cargo"], [c["kind"] for c in self.calls()])
        del self.env["NDT_TEST_CARGO_FAIL"]
        succeeded = self.invoke("-Configuration", "Release")
        self.assertEqual(0, succeeded.returncode, succeeded.stdout + succeeded.stderr)

    def test_successful_cargo_exit_without_artifact_report_is_refused(self):
        self.env["NDT_TEST_NO_CARGO_OUTPUT"] = "1"
        failed = self.invoke("-Configuration", "Release")
        self.assertNotEqual(0, failed.returncode)
        self.assertEqual(["cargo"], [c["kind"] for c in self.calls()])

    def test_failed_debug_plugin_build_never_launches_stale_xll(self):
        self.env["NDT_TEST_DOTNET_FAIL"] = "1"
        result = self.invoke()
        self.assertNotEqual(0, result.returncode)
        self.assertEqual(["dotnet"], [c["kind"] for c in self.calls()])

    def test_no_build_no_launch_skips_all_tools_and_office(self):
        self.env["NDT_TEST_OFFICE_MISSING"] = "1"
        result = self.invoke("-NoBuild", "-NoLaunch")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertEqual([], self.calls())

    def test_isolated_no_launch_build_leaves_existing_excel_alone(self):
        self.env["NDT_TEST_EXCEL"] = "1"
        artifacts = self.root / "isolated output"
        result = self.invoke("-NoLaunch", "-ArtifactsPath", str(artifacts))
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        calls = self.calls()
        self.assertEqual(["dotnet"], [c["kind"] for c in calls])
        self.assertIn(str(artifacts), calls[-1]["args"])

    def test_isolated_release_refuses_packaging_before_any_build(self):
        self.env["NDT_TEST_EXCEL"] = "1"
        artifacts = self.root / "isolated output"
        result = self.invoke("-Configuration", "Release", "-NoLaunch", "-ArtifactsPath", str(artifacts))
        self.assertNotEqual(0, result.returncode)
        self.assertEqual([], self.calls(), "Packaging writes shared paths even with an artifacts directory")
        self.assertIn("-NoPackaging", result.stdout + result.stderr)

    def test_isolated_release_compile_only_leaves_existing_excel_alone(self):
        self.env["NDT_TEST_EXCEL"] = "1"
        artifacts = self.root / "isolated output"
        result = self.invoke("-Configuration", "Release", "-NoLaunch", "-NoPackaging",
                             "-ArtifactsPath", str(artifacts))
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        calls = self.calls()
        self.assertEqual(["cargo", "cargo", "dotnet"], [c["kind"] for c in calls])
        args = calls[-1]["args"]
        self.assertIn(str(artifacts), args)
        self.assertIn("-p:EnablePackaging=false", args)
        self.assertIn("-p:ConflictMenuPackagingInnerBuild=true", args)

    def test_debug_launches_only_after_success_with_space_safe_xll_argument(self):
        result = self.invoke()
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        calls = self.calls()
        self.assertEqual(["dotnet", "launch"], [c["kind"] for c in calls])
        expected = self.repo / "NumDesTools/bin/Debug/net9.0-windows/NumDesTools-AddIn64.xll"
        self.assertEqual(["/x", '"' + str(expected) + '"'], calls[-1]["args"])


    def test_build_tools_use_repository_cwd_not_invoking_shell_directory(self):
        result = self.invoke("-Configuration", "Release")
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertTrue(all(Path(c["cwd"]) == self.repo for c in self.calls()))


    def test_ci_runs_the_launcher_safety_regressions(self):
        workflow = (REPO / ".github/workflows/test.yml").read_text(encoding="utf-8")
        self.assertIn("python tools/tests/test_all_build_safety.py -v", workflow)


if __name__ == "__main__":
    unittest.main()

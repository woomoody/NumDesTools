"""Evaluate real packaging switches without building or emitting XLL/MSI files."""
import copy
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET

REPO = Path(__file__).resolve().parents[2]


class PackagingSafetyTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="ndt-pack-", dir=os.environ["TMPDIR"])
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.env = dict(os.environ, TMP=str(self.root), TEMP=str(self.root), TMPDIR=str(self.root))

    def plugin_properties(self, *properties):
        result = subprocess.run(["dotnet", "msbuild", str(REPO / "NumDesTools/NumDesTools.csproj"),
            "-nologo", "-p:Configuration=Release", "-p:TargetFramework=net9.0-windows",
            f"-p:ArtifactsPath={self.root / 'artifacts'}", *properties,
            "-getProperty:EnablePackaging,RunExcelDnaPack,PostBuildEvent"],
            capture_output=True, text=True, encoding="utf-8", env=self.env, timeout=40)
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        return json.loads(result.stdout)["Properties"]

    def scanner_target(self, target, enabled):
        source = ET.parse(REPO / "NumDesTools.Scanner/NumDesTools.Scanner.csproj").getroot()
        sandbox = ET.Element("Project")
        for element in source:
            if element.tag == "PropertyGroup" or (element.tag == "Target" and element.get("Name", "").startswith("PackageConflictMenu")):
                sandbox.append(copy.deepcopy(element))
        # Exercise the real MSBuild target conditions, replacing only external package builders.
        # No original Exec can run and all RemoveDir paths resolve under this scratch project.
        for node in sandbox.iter("Exec"):
            node.tag = "Error"
            node.attrib.clear()
            node.set("Text", "PACKAGING_RAN")
        ET.SubElement(sandbox, "Target", {"Name": "Build"})
        ET.SubElement(sandbox, "Target", {"Name": "Publish"})
        path = self.root / "Scanner.proj"
        ET.ElementTree(sandbox).write(path, encoding="utf-8", xml_declaration=True)
        args = ["dotnet", "msbuild", str(path), "-nologo", f"-t:{target}", "-p:Configuration=Release",
                f"-p:PublishDir={self.root / 'publish'}"]
        if target == "Publish":
            args += ["-p:PublishSingleFile=true"]
        if enabled:
            args += ["-p:EnablePackaging=true"]
        return subprocess.run(args, capture_output=True, text=True, encoding="utf-8", env=self.env, timeout=40)

    def test_all_nested_packaging_execs_preserve_utf8_chinese(self):
        source = ET.parse(REPO / "NumDesTools.Scanner/NumDesTools.Scanner.csproj").getroot()
        execs = list(source.iter("Exec"))
        self.assertEqual(3, len(execs), "Cover nested publish and both MSI entry paths")
        sandbox = ET.Element("Project")
        for group in source.findall("PropertyGroup"):
            sandbox.append(copy.deepcopy(group))
        target = ET.SubElement(sandbox, "Target", {"Name": "Probe"})
        for node in execs:
            # Keep the actual commands and encoding options. Only the external
            # dotnet builders are replaced; MSBuild's real Exec decoder runs.
            target.append(copy.deepcopy(node))
        project = self.root / "Utf8Probe.proj"
        ET.ElementTree(sandbox).write(project, encoding="utf-8", xml_declaration=True)
        stdout = "正在确定要还原的项目，中文路径和标点完整。"
        stderr = "中文标准错误流：发布和打包消息完整。"
        probe = self.root / "native-utf8.py"
        probe.write_text(
            "import sys\n"
            f"sys.stdout.buffer.write(bytes.fromhex('{(stdout + chr(10)).encode('utf-8').hex()}'))\n"
            f"sys.stderr.buffer.write(bytes.fromhex('{(stderr + chr(10)).encode('utf-8').hex()}'))\n",
            encoding="utf-8")
        mock = self.root / "mockbin"
        mock.mkdir()
        (mock / "dotnet.cmd").write_text(
            f'@echo off\n@"{sys.executable}" "{probe}" %*\n@exit /b %errorlevel%\n',
            encoding="ascii")
        dotnet = shutil.which("dotnet")
        self.assertIsNotNone(dotnet)
        env = dict(self.env, PATH=str(mock) + os.pathsep + self.env["PATH"],
                   DOTNET_PROCESSOR_COUNT="2")
        # UTF-8 outer output alone cannot fix an inner Exec decoding as CP936.
        command = ("$utf8=[Text.UTF8Encoding]::new($false);"
                   "[Console]::InputEncoding=$utf8;[Console]::OutputEncoding=$utf8;"
                   "$OutputEncoding=$utf8;"
                   f"& '{dotnet}' msbuild '{project}' -nologo -t:Probe -m:1 '-p:DOTNET_HOST_PATH={mock / 'dotnet.cmd'}';"
                   "exit $LASTEXITCODE")
        result = subprocess.run(["pwsh", "-NoProfile", "-NonInteractive", "-Command", command],
                                env=env, cwd=self.root, capture_output=True, text=True,
                                encoding="utf-8", timeout=40)
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertEqual(len(execs), result.stdout.count(stdout), result.stdout + result.stderr)
        self.assertEqual(len(execs), result.stdout.count(stderr), result.stdout + result.stderr)

    def test_nested_packaging_uses_dotnet_host_when_path_lacks_dotnet(self):
        source = ET.parse(REPO / "NumDesTools.Scanner/NumDesTools.Scanner.csproj").getroot()
        sandbox = ET.Element("Project")
        for group in source.findall("PropertyGroup"):
            sandbox.append(copy.deepcopy(group))
        target = ET.SubElement(sandbox, "Target", {"Name": "Probe"})
        execs = list(source.iter("Exec"))
        self.assertEqual(3, len(execs))
        for node in execs:
            target.append(copy.deepcopy(node))
        project = self.root / "nested probe.proj"
        ET.ElementTree(sandbox).write(project, encoding="utf-8", xml_declaration=True)
        host = self.root / "host with spaces" / "dotnet.cmd"
        host.parent.mkdir()
        log = self.root / "host-calls.log"
        host.write_text('@echo %1 >> "%NDT_NESTED_LOG%"\n@exit /b 0\n', encoding="ascii")
        real_dotnet = shutil.which("dotnet")
        self.assertIsNotNone(real_dotnet)
        system32 = str(Path(os.environ["SystemRoot"]) / "System32")
        self.assertIsNone(shutil.which("dotnet", path=system32))
        env = dict(self.env, PATH=system32, NDT_NESTED_LOG=str(log))
        result = subprocess.run([real_dotnet, "msbuild", str(project), "-nologo", "-t:Probe",
                                 f"-p:DOTNET_HOST_PATH={host}"], cwd=self.root, env=env,
                                capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=40)
        self.assertEqual(0, result.returncode, result.stdout + result.stderr)
        self.assertEqual(["publish", "build", "build"], [line.strip() for line in log.read_text().splitlines()])

    def test_regular_release_build_does_not_package_addin(self):
        props = self.plugin_properties()
        self.assertEqual("false", props["RunExcelDnaPack"])
        self.assertEqual("", props["PostBuildEvent"])
        props = self.plugin_properties("-p:EnablePackaging=true")
        self.assertEqual("true", props["RunExcelDnaPack"])
        self.assertIn("ReNamePack.bat", props["PostBuildEvent"])

    def test_publish_scanner_entrypoint_explicitly_enables_packaging(self):
        pack = self.root / "packFromBin"
        pack.mkdir()
        script = pack / "PublishScanner.bat"
        script.write_bytes((REPO / "packFromBin/PublishScanner.bat").read_bytes())
        mock = self.root / "mockbin"
        mock.mkdir()
        log = self.root / "dotnet-args.txt"
        (mock / "dotnet.cmd").write_text(f'@echo %* > "{log}"\n@exit /b 0\n')
        env = dict(self.env, PATH=str(mock) + os.pathsep + self.env["PATH"])
        result = subprocess.run(["cmd.exe", "/d", "/c", str(script)], cwd=self.root, env=env,
                                input=b"\n", capture_output=True, timeout=30)
        self.assertEqual(0, result.returncode)
        self.assertIn("/p:EnablePackaging=true", log.read_text())

    def test_legacy_addin_pack_entry_rebuilds_with_explicit_opt_in(self):
        pack = self.root / "packFromBin"
        pack.mkdir()
        script = pack / "ReNamePack.bat"
        script.write_bytes((REPO / "packFromBin/ReNamePack.bat").read_bytes())
        mock = self.root / "mockbin"
        mock.mkdir()
        log = self.root / "dotnet-args.txt"
        (mock / "dotnet.cmd").write_text(f'@echo %* > "{log}"\n@exit /b 17\n')
        env = dict(self.env, PATH=str(mock) + os.pathsep + self.env["PATH"])
        result = subprocess.run(["cmd.exe", "/d", "/c", str(script)], cwd=self.root, env=env,
                                capture_output=True, timeout=30)
        self.assertTrue(log.exists(), "Manual packaging did not build; it could reuse stale output")
        self.assertIn("-p:EnablePackaging=true", log.read_text())
        self.assertNotEqual(0, result.returncode)

    def test_rename_uses_explicit_artifact_and_preserves_old_on_missing_source(self):
        pack = self.root / "packFromBin"
        pack.mkdir()
        script = pack / "ReNamePack.bat"
        script.write_bytes((REPO / "packFromBin/ReNamePack.bat").read_bytes())
        source = self.root / "source.fixture"
        destination = self.root / "published.fixture"
        destination.write_text("installed")
        result = subprocess.run(["cmd.exe", "/d", "/c", str(script), str(source), str(destination)],
                                cwd=self.root, env=self.env, capture_output=True, timeout=30)
        self.assertNotEqual(0, result.returncode)
        self.assertEqual("installed", destination.read_text())
        source.write_text("new package fixture")
        result = subprocess.run(["cmd.exe", "/d", "/c", str(script), str(source), str(destination)],
                                cwd=self.root, env=self.env, capture_output=True, timeout=30)
        self.assertEqual(0, result.returncode, (result.stdout + result.stderr).decode(errors="replace"))
        self.assertEqual(source.read_bytes(), destination.read_bytes())

    def test_rename_works_when_pwsh_is_missing_from_path(self):
        pack = self.root / "带空格 pack"
        pack.mkdir()
        script = pack / "ReNamePack.bat"
        script.write_bytes((REPO / "packFromBin/ReNamePack.bat").read_bytes())
        source = self.root / "带空格 source.xll"
        destination = self.root / "带空格 destination.xll"
        source.write_bytes(b"new package fixture")
        destination.write_bytes(b"prior package fixture")
        system32 = str(Path(os.environ["SystemRoot"]) / "System32")
        self.assertIsNone(shutil.which("pwsh", path=system32))
        # The actual WT/MSBuild chain inherits PowerShell 7's modules first;
        # those utility modules are not necessarily loadable by Windows PS 5.1.
        ps7 = subprocess.run(["pwsh", "-NoProfile", "-NonInteractive", "-Command", "$PSHOME"],
                             capture_output=True, text=True, encoding="utf-8", timeout=10, check=True)
        ps7_modules = Path(ps7.stdout.strip()) / "Modules"
        self.assertTrue((ps7_modules / "Microsoft.PowerShell.Utility").exists())
        env = dict(self.env, PATH=system32,
                   PSModulePath=str(ps7_modules) + os.pathsep + str(Path(system32) / "WindowsPowerShell/v1.0/Modules"))
        command = f'"{Path(system32) / "cmd.exe"}" /d /s /c ""{script}" "{source}" "{destination}""'
        result = subprocess.run(command, cwd=self.root, env=env,
                                capture_output=True, timeout=30)
        self.assertEqual(0, result.returncode, (result.stdout + result.stderr).decode(errors="replace"))
        self.assertEqual(source.read_bytes(), destination.read_bytes())

    def test_scanner_packaging_requires_explicit_opt_in(self):
        for target in ("Build", "Publish"):
            with self.subTest(target=target):
                regular = self.scanner_target(target, False)
                self.assertEqual(0, regular.returncode, regular.stdout + regular.stderr)
                optin = self.scanner_target(target, True)
                self.assertNotEqual(0, optin.returncode)
                self.assertIn("PACKAGING_RAN", optin.stdout + optin.stderr)


if __name__ == "__main__":
    unittest.main()

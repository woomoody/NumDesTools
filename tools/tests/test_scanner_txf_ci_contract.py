"""Offline contract tests for the Scanner TxF CI command, not Scanner product tests."""
import importlib.util
import re
import tempfile
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[2]
spec = importlib.util.spec_from_file_location('scanner_txf_ci', ROOT / 'tools' / 'scanner_txf_ci.py')
ci = importlib.util.module_from_spec(spec)
spec.loader.exec_module(ci)


def trx(total=72, passed=72, failed=0, skipped=0, declared=None):
    test_names = [ci.REQUIRED[0] if i == 0 else f'Synthetic.{i}' for i in range(total)]
    names = ''.join(f'<UnitTestResult testName="{name}" outcome="Passed"/>' for name in test_names)
    return f'''<TestRun xmlns="http://microsoft.com/schemas/VisualStudio/TeamTest/2010"><ResultSummary outcome="Completed"><Counters total="{total if declared is None else declared}" executed="{total}" passed="{passed}" failed="{failed}" notExecuted="{skipped}"/></ResultSummary><Results>{names}</Results></TestRun>'''


class ScannerTxFCIContract(unittest.TestCase):
    def test_only_two_acl_exclusions_and_no_restore_single_node(self):
        with tempfile.TemporaryDirectory() as d:
            root = Path(d)
            build, test = ci.commands(root/'project.csproj', root/'artifacts', root/'results', root/'single.runsettings')
            self.assertIn('--no-restore', build); self.assertIn('--no-restore', test)
            self.assertIn('-m:1', build); self.assertIn('-m:1', test)
            self.assertIn('-p:EnablePackaging=false', build)
            self.assertIn('-p:RunPostBuildEvent=Never', build)
            self.assertIn('-p:RunExcelDnaPack=false', build)
            self.assertIn('-p:RunExcelDnaBuild=false', build)
            self.assertIn('-p:RunExcelDnaClean=false', build)
            self.assertIn('-p:RunExcelDnaSetDebuggerOptions=false', build)
            self.assertIn('-p:ConflictMenuPackagingInnerBuild=true', build)
            self.assertEqual(ci.FILTER, 'FullyQualifiedName!~Dispatch_Success_ReopensValuesStylesMetadataAclAndAlternateStream&FullyQualifiedName!~Dispatch_ReadDenied_RefusesAndRestoresScratchAcl')
            self.assertEqual(test.count('--filter'), 1)
            self.assertEqual(test[test.index('--filter')+1], ci.FILTER)

    def test_fails_closed_without_trx_or_zero_tests(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d)/'results.trx'
            with self.assertRaises(ValueError): ci.validate_results(path, 0)
            path.write_text(trx(total=0,passed=0), encoding='utf-8')
            with self.assertRaises(ValueError): ci.validate_results(path, 0)

    def test_nonzero_command_is_never_accepted_even_with_72_passes(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d)/'results.trx'; path.write_text(trx(),encoding='utf-8')
            with self.assertRaises(ValueError): ci.validate_results(path, 3)
            self.assertEqual(ci.validate_results(path, 0), 72)

    def test_inconsistent_counts_fail_and_excluded_tests_cannot_run(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d)/'results.trx'
            path.write_text(trx(declared=71),encoding='utf-8')
            with self.assertRaises(ValueError): ci.validate_results(path, 0)
            path.write_text(trx().replace('Synthetic.1','Dispatch_ReadDenied_RefusesAndRestoresScratchAcl'),encoding='utf-8')
            with self.assertRaises(ValueError): ci.validate_results(path, 0)
            path.write_text(trx().replace('outcome="Passed"','outcome="Failed"',1),encoding='utf-8')
            with self.assertRaises(ValueError): ci.validate_results(path, 0)
            path.write_text(trx().replace('outcome="Completed"','outcome="Failed"'),encoding='utf-8')
            with self.assertRaises(ValueError): ci.validate_results(path, 0)
            path.write_text(trx().replace('notExecuted="0"','notExecuted="0" error="1"'),encoding='utf-8')
            with self.assertRaises(ValueError): ci.validate_results(path, 0)
            path.write_text(trx().replace(ci.REQUIRED[0], 'OtherSyntheticTest'), encoding='utf-8')
            with self.assertRaisesRegex(ValueError, 'macro regression'): ci.validate_results(path, 0)

    def test_artifacts_must_be_confined_and_build_failure_aborts(self):
        with tempfile.TemporaryDirectory() as d:
            root = Path(d); source = root/'source'; project = source/'tests/ActivityWriterRaceTests/ActivityWriterRaceTests.csproj'
            project.parent.mkdir(parents=True); project.write_text('<Project/>', encoding='utf-8')
            sandbox = root/'sandbox'; sandbox.mkdir()
            with self.assertRaises(ValueError): ci.run_suite(source, sandbox, root/'outside')
            with mock.patch.dict(ci.os.environ, {'NUGET_PACKAGES':str(root), 'CI_FAKE_TOKEN':'x', 'AWS_ACCESS_KEY_ID':'x'}):
                with mock.patch.object(ci.subprocess, 'run', return_value=mock.Mock(returncode=7)) as run:
                    with self.assertRaisesRegex(ValueError, 'build failed'): ci.run_suite(source, sandbox, sandbox/'artifacts')
                    self.assertEqual(run.call_count, 1)
                    self.assertNotEqual(run.call_args.kwargs['cwd'], source)
                    self.assertTrue(Path(run.call_args.kwargs['cwd']).is_relative_to(sandbox))
                    child_env = run.call_args.kwargs['env']
                    self.assertNotIn('CI_FAKE_TOKEN', child_env); self.assertNotIn('AWS_ACCESS_KEY_ID', child_env)
                    self.assertTrue(Path(child_env['TMPDIR']).is_relative_to(sandbox))
                    self.assertTrue(Path(child_env['USERPROFILE']).is_relative_to(sandbox))
                    self.assertEqual(child_env['GIT_CONFIG_NOSYSTEM'], '1')
                    self.assertTrue(Path(child_env['GIT_CONFIG_GLOBAL']).is_relative_to(sandbox))
                    self.assertEqual(child_env['NUMDESTOOLS_RUN_LOCAL_DATA'], '0')
                with mock.patch.object(ci.subprocess, 'run', side_effect=[mock.Mock(returncode=0), mock.Mock(returncode=3)]) as run:
                    with self.assertRaisesRegex(ValueError, 'dotnet test failed'): ci.run_suite(source, sandbox, sandbox/'artifacts')
                    self.assertEqual(run.call_count, 2)

    def test_workflow_contains_named_scanner_step(self):
        workflow = (ROOT/'.github/workflows/test.yml').read_text(encoding='utf-8')
        match = re.search(r'(?ms)^\s*- name: Windows Scanner TxF synthetic tests\s*\n(.*?)(?=^\s*- (?:name:|uses:)|\Z)', workflow)
        self.assertIsNotNone(match, 'Scanner TxF step is absent (not a runnable CI gate)')
        step = match.group(1)
        self.assertIn('scanner_txf_ci.py', step)
        self.assertNotRegex(step, r'continue-on-error:\s*(?:true|\$\{\{)')
        self.assertIn('test_scanner_txf_ci_contract.py', step)
        self.assertIn('if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }', step)
        self.assertIn('NUGET_PACKAGES:', step)
        self.assertIn('runner.temp', step)
        restore = re.search(r'(?ms)^\s*- name: Restore Windows Scanner TxF test dependencies\s*\n(.*?)(?=^\s*- (?:name:|uses:)|\Z)', workflow)
        self.assertIsNotNone(restore, 'Scanner TxF assets are not restored')
        preparation = restore.group(1)
        self.assertIn('tests/ActivityWriterRaceTests/ActivityWriterRaceTests.csproj', preparation)
        self.assertIn('--artifacts-path', preparation)
        self.assertIn('-m:1', preparation)
        self.assertIn('-p:EnablePackaging=false', preparation)
        self.assertIn('-p:NuGetAudit=false', preparation)
        self.assertIn('--disable-parallel', preparation)
        self.assertIn('if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }', preparation)
        self.assertIn('GITHUB_STEP_SUMMARY', workflow)
        self.assertEqual(ci.EXPECTED, 72)
        self.assertIn('requires 72 synthetic tests', workflow)
        self.assertIn('synthetic VBA', workflow)
        self.assertIn('Scanner TxF', workflow)
        self.assertIn('two ACL', workflow)
        self.assertIn('formal Scanner CLI', workflow)

    def test_fixture_sources_use_temp_and_injected_dispatch_not_real_auth(self):
        base = ROOT / 'tests/ActivityWriterRaceTests'
        paths = [base/'ActivityWriterRaceTests.cs', base/'ActivityWriterCollaborationTests.cs',
                 base/'ActivityWriterTxSafetyTests.cs', ROOT/'NumDesTools.Tests/ActivityWriterDispatchTests.cs']
        for path in paths:
            text = path.read_text(encoding='utf-8')
            with self.subTest(path=path.name):
                self.assertIn('Path.GetTempPath()', text)
                self.assertIn('GetMethod("Dispatch"', text)
                self.assertNotIn('GitUserAuth.EnsureAuthorized', text)
                self.assertNotIn('new HttpClient', text)
        child = (base/'RaceChild.cs').read_text(encoding='utf-8')
        self.assertIn('GetMethod("Dispatch"', child)
        self.assertNotIn('GitUserAuth.EnsureAuthorized', child)
        self.assertNotIn('new HttpClient', child)
        legacy = (base/'FrozenLegacyStagePublisher.cs').read_text(encoding='utf-8')
        self.assertIn('Path.GetTempPath()', legacy)
        self.assertIn('restricted to test scratch', legacy)
        self.assertIn('File.Replace(stage, fullTarget, null)', legacy)

if __name__ == '__main__': unittest.main()

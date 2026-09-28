using LibGit2Sharp;
using NumDesTools.Scanner;
using OfficeOpenXml;

namespace NumDesTools.Core.Tests;

public sealed class MergeAuditRunnerTests
{
    // 回退吞没落在非首个 sheet：表头按 sheet 取、历史按 probe 自身 sheet 查，否则漏报。
    [Fact]
    public void Run_RevertOnSecondSheet_IsReported()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        var root = Path.Combine(Path.GetTempPath(), "merge-audit-" + Guid.NewGuid().ToString("N"));
        var tables = Path.Combine(root, "Excels", "Tables");
        Directory.CreateDirectory(tables);
        var previousDir = Environment.CurrentDirectory;
        var previousOut = Console.Out;
        try
        {
            Repository.Init(root);
            using var repo = new Repository(root);
            var sig = new Signature("t", "t@example.invalid", DateTimeOffset.UtcNow);
            void Save(string cost)
            {
                using var pkg = new ExcelPackage();
                var first = pkg.Workbook.Worksheets.Add("Main");
                first.Cells[2, 2].Value = "id";
                first.Cells[2, 3].Value = "name";
                first.Cells[5, 2].Value = "1";
                first.Cells[5, 3].Value = "x";
                var second = pkg.Workbook.Worksheets.Add("Extra");
                second.Cells[2, 2].Value = "id";
                second.Cells[2, 3].Value = "remark";
                second.Cells[2, 4].Value = "cost";
                second.Cells[5, 2].Value = "7";
                second.Cells[5, 3].Value = "r";
                second.Cells[5, 4].Value = cost;
                pkg.SaveAs(new FileInfo(Path.Combine(tables, "$T.xlsx")));
            }
            Commit CommitAll(string msg, params Commit[] parents)
            {
                Commands.Stage(repo, "*");
                return parents.Length < 2
                    ? repo.Commit(msg, sig, sig)
                    : repo.ObjectDatabase.CreateCommit(
                        sig,
                        sig,
                        msg,
                        repo.ObjectDatabase.CreateTree(repo.Index),
                        parents,
                        false
                    );
            }

            Save("10");
            var baseCommit = CommitAll("base");
            var theirsBranch = repo.CreateBranch("theirs", baseCommit);
            Commands.Checkout(repo, theirsBranch);
            Save("99");
            CommitAll("theirs change");
            Save("10");
            var theirs = CommitAll("theirs revert");
            Commands.Checkout(repo, repo.CreateBranch("ours", baseCommit));
            Save("20");
            var ours = CommitAll("ours change");
            var merge = CommitAll("merge", ours, theirs);

            var output = new StringWriter();
            Console.SetOut(output);
            Environment.CurrentDirectory = root;

            MergeAuditRunner.Run(["--check-merge", merge.Sha]);

            var text = output.ToString();
            Assert.Contains("回退吞没 1", text);
            Assert.Contains("Extra#7 cost", text);
        }
        finally
        {
            Console.SetOut(previousOut);
            Environment.CurrentDirectory = previousDir;
            try
            {
                Directory.Delete(root, recursive: true);
            }
            catch { }
        }
    }
}

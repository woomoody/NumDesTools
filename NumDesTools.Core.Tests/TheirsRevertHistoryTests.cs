using LibGit2Sharp;
using NumDesTools.ConflictResolver;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class TheirsRevertHistoryTests
{
    [Fact]
    public void HistoryDistinguishesTheirsChangedThenRevertedFromUntouched()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        var root = Path.Combine(Environment.GetEnvironmentVariable("TMPDIR") ?? Path.GetTempPath(),
            "revert-history-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            Repository.Init(root);
            using var repo = new Repository(root);
            var path = Path.Combine(root, "ItemBuild.xlsx");
            var sig = new Signature("test", "test@example.invalid", DateTimeOffset.UtcNow);
            void Save(string value)
            {
                using var pkg = new ExcelPackage();
                var sheet = pkg.Workbook.Worksheets.Add("Sheet1");
                sheet.Cells[2, 1].Value = "#注";
                sheet.Cells[2, 2].Value = "id";
                sheet.Cells[2, 3].Value = "consumeData";
                sheet.Cells[5, 2].Value = "7641014775";
                sheet.Cells[5, 3].Value = value;
                pkg.SaveAs(new FileInfo(path));
            }
            Commit Commit(string message)
            {
                repo.Index.Add("ItemBuild.xlsx");
                repo.Index.Write();
                return repo.Commit(message, sig, sig);
            }
            Save("[2,10]");
            var ancestor = Commit("base");
            var theirsBranch = repo.CreateBranch("theirs", ancestor);
            Commands.Checkout(repo, theirsBranch);
            Save("[2,20]");
            Commit("theirs changes");
            Save("[2,10]");
            var theirs = Commit("theirs returns to base");
            var oursBranch = repo.CreateBranch("ours", ancestor);
            Commands.Checkout(repo, oursBranch);
            Save("[2,20]");
            Commit("ours changes");
            var untouchedBranch = repo.CreateBranch("theirs-untouched", ancestor);
            Commands.Checkout(repo, untouchedBranch);
            File.WriteAllText(Path.Combine(root, "unrelated.txt"), "other change");
            repo.Index.Add("unrelated.txt");
            repo.Index.Write();
            var untouched = repo.Commit("other file only", sig, sig);
            Commands.Checkout(repo, oursBranch);
            Save("[2,20]");

            using var untouchedHistory = TheirsRevertHistory.TryCreate(root, "ItemBuild.xlsx", untouched.Sha, ancestor.Sha);
            Assert.NotNull(untouchedHistory);
            var untouchedDiff = ExcelConflictDiffer.Diff(path, path, null);
            Assert.Equal(0, untouchedHistory.FlagReverts(untouchedDiff));

            using var history = TheirsRevertHistory.TryCreate(root, "ItemBuild.xlsx", theirs.Sha, ancestor.Sha);
            Assert.NotNull(history);

            var baseFile = Path.Combine(root, "base.xlsx");
            using (var source = new ExcelPackage())
            {
                var ws = source.Workbook.Worksheets.Add("Sheet1");
                ws.Cells[2, 1].Value = "#注";
                ws.Cells[2, 2].Value = "id";
                ws.Cells[2, 3].Value = "consumeData";
                ws.Cells[5, 2].Value = "7641014775";
                ws.Cells[5, 3].Value = "[2,10]";
                source.SaveAs(new FileInfo(baseFile));
            }
            var theirsFile = Path.Combine(root, "theirs.xlsx");
            using (var output = new FileStream(theirsFile, FileMode.Create))
            using (var input = ((Blob)theirs["ItemBuild.xlsx"].Target).GetContentStream())
                input.CopyTo(output);
            using (var inspect = new ExcelPackage(new FileInfo(path)))
                Assert.Equal("[2,20]", inspect.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
            using (var inspect = new ExcelPackage(new FileInfo(theirsFile)))
                Assert.Equal("[2,10]", inspect.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
            var diff = ExcelConflictDiffer.Diff(path, theirsFile, baseFile);
            Assert.Equal(0, untouchedHistory.FlagReverts(diff));
            Assert.False(diff.HasUnresolved);
            Assert.True(diff.HasChanges);
            Assert.Equal(1, history.FlagReverts(diff));
            Assert.True(diff.HasUnresolved);
            Assert.True(diff.Sheets.Single().Rows.Single(r => r.DiffType == RowDiffType.Modified)
                .Cells.Single().IsRevertSuspect);

            var driverOurs = Path.Combine(root, "driver-ours.xlsx");
            File.Copy(path, driverOurs);
            var before = File.ReadAllBytes(driverOurs);
            var result = NumDesTools.Scanner.XlsxMergeDriver.Resolve(baseFile, driverOurs, theirsFile,
                "ItemBuild.xlsx", root, theirs.Sha, ancestor.Sha);
            Assert.False(result.Success);
            Assert.Equal(before, File.ReadAllBytes(driverOurs));
        }
        finally
        {
            try { Directory.Delete(root, recursive: true); } catch { }
        }
    }

    [Fact]
    public void FormattedNumericCell_TheirsNeverTouched_IsNotRevertSuspect()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        var root = Path.Combine(Path.GetTempPath(), "revert-format-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            Repository.Init(root);
            using var repo = new Repository(root);
            var sig = new Signature("test", "test@example.invalid", DateTimeOffset.UtcNow);
            string Save(string file, double value, string other)
            {
                var path = Path.Combine(root, file);
                using var pkg = new ExcelPackage();
                var sheet = pkg.Workbook.Worksheets.Add("Sheet1");
                sheet.Cells[2, 1].Value = "#注";
                sheet.Cells[2, 2].Value = "id";
                sheet.Cells[2, 3].Value = "rate";
                sheet.Cells[2, 4].Value = "other";
                sheet.Cells[5, 2].Value = 1001;
                sheet.Cells[5, 3].Value = value;
                sheet.Cells[5, 3].Style.Numberformat.Format = "0.00";
                sheet.Cells[5, 4].Value = other;
                pkg.SaveAs(new FileInfo(path));
                return path;
            }
            Commit Commit(string message)
            {
                Commands.Stage(repo, "*");
                return repo.Commit(message, sig, sig);
            }
            Save("Rate.xlsx", 1.5, "a");
            var ancestor = Commit("base");
            Commands.Checkout(repo, repo.CreateBranch("theirs", ancestor));
            Save("Rate.xlsx", 1.5, "b");
            var theirs = Commit("theirs edits another column");

            var baseFile = Save("base.xlsx", 1.5, "a");
            var oursFile = Save("ours.xlsx", 2.5, "a");
            var theirsFile = Save("theirs.xlsx", 1.5, "b");
            var diff = ExcelConflictDiffer.Diff(oursFile, theirsFile, baseFile);
            Assert.False(diff.HasUnresolved);

            using var history = TheirsRevertHistory.TryCreate(root, "Rate.xlsx", theirs.Sha, ancestor.Sha);
            Assert.NotNull(history);
            Assert.Equal(0, history.FlagReverts(diff));
            Assert.False(diff.HasUnresolved);
        }
        finally
        {
            try { Directory.Delete(root, recursive: true); } catch { }
        }
    }
}

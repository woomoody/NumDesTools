using LibGit2Sharp;
using NumDesTools.ConflictResolver;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class InteractionInsertionSafetyTests
{
    [Fact]
    public void PendingInsert_SourceChangedWithSameLengthAndTimestamp_RefusesWithoutTargetOrIndexWrite()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var root = Path.Combine(
            Path.GetTempPath(),
            "InteractionSafety-" + Guid.NewGuid().ToString("N")
        );
        Directory.CreateDirectory(root);
        try
        {
            var ours = Path.Combine(root, "ours.xlsx");
            var theirs = Path.Combine(root, "theirs.xlsx");
            using (var p = InteractionInsertionTests.Package("10", "20"))
                p.SaveAs(ours);
            using (var p = InteractionInsertionTests.Package("10", "11", "12", "20"))
                p.SaveAs(theirs);
            Repository.Init(root);
            using (var repo = new Repository(root))
            {
                repo.Index.Add("ours.xlsx");
                repo.Index.Write();
            }
            var diff = ExcelConflictDiffer.Diff(ours, theirs, targetPath: ours);
            foreach (var row in diff.Sheets.SelectMany(s => s.Rows))
                row.RowChoice = ConflictChoice.Theirs;
            Assert.False(diff.HasUnresolved);
            var target = File.ReadAllBytes(ours);
            var indexPath = Path.Combine(root, ".git", "index");
            var index = File.ReadAllBytes(indexPath);
            var stamp = File.GetLastWriteTimeUtc(theirs);
            var sourceBytes = File.ReadAllBytes(theirs);
            var length = sourceBytes.Length;
            sourceBytes[^1] ^= 1;
            File.WriteAllBytes(theirs, sourceBytes);
            File.SetLastWriteTimeUtc(theirs, stamp);
            Assert.Equal(length, new FileInfo(theirs).Length);
            Assert.Equal(stamp, File.GetLastWriteTimeUtc(theirs));
            var error = Assert.Throws<InvalidOperationException>(() =>
                ConflictApplier.Apply(diff, ours, true)
            );
            Assert.Contains("来源", error.Message);
            Assert.Equal(target, File.ReadAllBytes(ours));
            Assert.Equal(index, File.ReadAllBytes(indexPath));
        }
        finally
        {
            foreach (var file in Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories))
                File.SetAttributes(file, FileAttributes.Normal);
            Directory.Delete(root, true);
        }
    }
}

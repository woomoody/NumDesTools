using NumDesTools.XlsxEditor;

namespace NumDesTools.Tests;

public sealed class TestPathsTests
{
    [Fact]
    public void RepositoryFile_ExplicitRootWorksWithExternalArtifacts()
    {
        var (root, file) = CreateSourceTree();
        var artifacts = TestEnvironment.UniquePath("external-artifacts");
        Directory.CreateDirectory(artifacts);

        Assert.Equal(file, TestPaths.ResolveRepositoryFile(root, artifacts, "source.txt"));
    }

    [Fact]
    public void RepositoryFile_ExplicitRootTakesPriorityOverOutputAncestors()
    {
        var (explicitRoot, explicitFile) = CreateSourceTree();
        var (otherRoot, _) = CreateSourceTree();

        Assert.Equal(explicitFile, TestPaths.ResolveRepositoryFile(explicitRoot, otherRoot, "source.txt"));
    }

    [Fact]
    public void RepositoryFile_WithoutOverrideFindsSourceAncestor()
    {
        var (root, file) = CreateSourceTree();
        var artifacts = Path.Combine(root, "arbitrary", "output", "depth");
        Directory.CreateDirectory(artifacts);

        Assert.Equal(file, TestPaths.ResolveRepositoryFile(null, artifacts, "source.txt"));
    }

    [Fact]
    public void RepositoryFile_MissingExplicitFileFailsWithoutAncestorFallback()
    {
        var (fallbackRoot, _) = CreateSourceTree();
        var explicitRoot = TestEnvironment.UniquePath("missing-source");
        Directory.CreateDirectory(explicitRoot);

        var error = Assert.Throws<FileNotFoundException>(() =>
            TestPaths.ResolveRepositoryFile(explicitRoot, fallbackRoot, "source.txt"));

        Assert.Equal(Path.Combine(explicitRoot, "source.txt"), error.FileName);
        Assert.Contains("NUMDESTOOLS_TEST_REPO_ROOT", error.Message);
    }

    [Fact]
    public void RepositoryFile_RelativeExplicitRootFailsWithoutAncestorFallback()
    {
        var (fallbackRoot, _) = CreateSourceTree();

        var error = Assert.Throws<ArgumentException>(() =>
            TestPaths.ResolveRepositoryFile("relative-root", fallbackRoot, "source.txt"));

        Assert.Contains("NUMDESTOOLS_TEST_REPO_ROOT", error.Message);
    }

    [Fact]
    public void RepositoryFile_MissingSourceRootFailsWithConfigurationHint()
    {
        var artifacts = TestEnvironment.UniquePath("external-artifacts");
        Directory.CreateDirectory(artifacts);

        var error = Assert.Throws<DirectoryNotFoundException>(() =>
            TestPaths.ResolveRepositoryFile(null, artifacts, "source.txt"));

        Assert.Contains("NUMDESTOOLS_TEST_REPO_ROOT", error.Message);
    }

    [Fact]
    public void RepositoryFile_MissingFileInLocatedSourceRootFails()
    {
        var (root, _) = CreateSourceTree();

        var error = Assert.Throws<FileNotFoundException>(() =>
            TestPaths.ResolveRepositoryFile(null, root, "missing.txt"));

        Assert.Equal(Path.Combine(root, "missing.txt"), error.FileName);
    }

    [Theory]
    [InlineData("NumDesTools.XlsxEditor.MainWindow")]
    [InlineData("NumDesTools.XlsxEditor.OoxmlLazyReader")]
    [InlineData("NumDesTools.XlsxEditor.CellEditRecord")]
    public void XlsxEditorType_UsesCurrentlyReferencedAssemblyWithoutConstructingUi(string fullName)
    {
        var type = TestPaths.XlsxEditorType(fullName);

        Assert.Equal(fullName, type.FullName);
        Assert.Same(typeof(ColumnStore).Assembly, type.Assembly);
    }

    private static (string Root, string File) CreateSourceTree()
    {
        var root = TestEnvironment.UniquePath("source");
        Directory.CreateDirectory(root);
        File.WriteAllText(Path.Combine(root, "NumDesTools.sln"), "fixture marker");
        var file = Path.Combine(root, "source.txt");
        File.WriteAllText(file, "source fixture");
        return (root, file);
    }
}

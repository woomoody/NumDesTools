using NumDesTools.XlsxEditor;

namespace NumDesTools.Tests;

/// <summary>Resolve source contracts separately from the current build's referenced assemblies.</summary>
internal static class TestPaths
{
    private const string RepositoryRootVariable = "NUMDESTOOLS_TEST_REPO_ROOT";

    public static string RepositoryFile(params string[] parts) =>
        ResolveRepositoryFile(
            Environment.GetEnvironmentVariable(RepositoryRootVariable),
            AppContext.BaseDirectory,
            parts
        );

    // Explicit inputs let fixture tests cover missing paths without changing process-wide state.
    internal static string ResolveRepositoryFile(
        string? configuredRoot,
        string baseDirectory,
        params string[] parts
    )
    {
        string root;
        if (!string.IsNullOrWhiteSpace(configuredRoot))
        {
            if (!Path.IsPathFullyQualified(configuredRoot))
                throw new ArgumentException($"{RepositoryRootVariable} must be an absolute source root.");
            root = configuredRoot;
        }
        else
        {
            var directory = new DirectoryInfo(baseDirectory);
            while (directory is not null && !File.Exists(Path.Combine(directory.FullName, "NumDesTools.sln")))
                directory = directory.Parent;
            root = directory?.FullName
                ?? throw new DirectoryNotFoundException(
                    $"Cannot locate the source tree from {baseDirectory}. Set {RepositoryRootVariable} explicitly."
                );
        }

        var path = Path.GetFullPath(Path.Combine([root, .. parts]));
        if (!File.Exists(path))
            throw new FileNotFoundException(
                $"Required repository file not found: {path}. Check {RepositoryRootVariable}; source-contract tests cannot be skipped.",
                path
            );
        return path;
    }

    // Never load a stale bin/Debug copy or create a WPF window just to reflect pure methods.
    public static Type XlsxEditorType(string fullName) =>
        typeof(ColumnStore).Assembly.GetType(fullName, throwOnError: true)!;
}

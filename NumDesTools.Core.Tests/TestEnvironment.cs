using System.Runtime.CompilerServices;

namespace NumDesTools.Core.Tests;

/// <summary>
/// Process-lifetime isolation, installed before any test/static fixture can load user settings.
/// Both test assemblies share this gate if a runner loads them into one process. Never restore
/// production paths or credentials while tests may still run; process exit discards the overrides.
/// Keep this bootstrap in sync with the other test assembly (no project-reference dependency).
/// </summary>
internal static class TestEnvironment
{
    private const string StateKey = "NumDesTools.Tests.IsolatedRoot";
    public static string Root => (string)AppContext.GetData(StateKey)!;
    public static string ConfigPath => Path.Combine(Root, "config.json");
    public static string LogPath => Path.Combine(Root, "plugin.log");
    public static string ConfigDiagnosticsPath => Path.Combine(Root, "config-diagnostics.log");

    [ModuleInitializer]
    internal static void Initialize()
    {
        lock (string.Intern(StateKey))
        {
            if (AppContext.GetData(StateKey) is string)
                return;

            var temp = Environment.GetEnvironmentVariable("TMPDIR");
            if (string.IsNullOrWhiteSpace(temp))
                temp = Environment.GetEnvironmentVariable("TEMP");
            if (string.IsNullOrWhiteSpace(temp) || !Path.IsPathFullyQualified(temp))
                throw new InvalidOperationException("Tests require an absolute TMPDIR or TEMP scratch path.");

            var root = Path.Combine(temp, $"NumDesTools.Tests-{Environment.ProcessId}-{Guid.NewGuid():N}");
            Directory.CreateDirectory(root);
            Environment.SetEnvironmentVariable("ANTHROPIC_AUTH_TOKEN", null);
            Environment.SetEnvironmentVariable("NUMDESTOOLS_CONFIG_PATH", Path.Combine(root, "config.json"));
            Environment.SetEnvironmentVariable("NUMDESTOOLS_LOG_PATH", Path.Combine(root, "plugin.log"));
            Environment.SetEnvironmentVariable("NUMDESTOOLS_CONFIG_DIAGNOSTICS_PATH", Path.Combine(root, "config-diagnostics.log"));
            // Default consumers must not send reports or workbook lookups back to user folders.
            File.WriteAllText(Path.Combine(root, "config.json"), System.Text.Json.JsonSerializer.Serialize(
                new Dictionary<string, string>
                {
                    ["OutputRootPath"] = Path.Combine(root, "output"),
                    ["BasePath"] = Path.Combine(root, "source-tables"),
                    ["TargetPath"] = Path.Combine(root, "target-tables"),
                }));
            AppContext.SetData(StateKey, root);
            AppDomain.CurrentDomain.ProcessExit += (_, _) =>
            {
                // Only this process owns this GUID directory. Never clean a shared temp parent.
                try { Directory.Delete(root, recursive: true); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            };
        }
    }

    public static string UniquePath(string name)
    {
        var dir = Path.Combine(Root, Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return Path.Combine(dir, name);
    }
}

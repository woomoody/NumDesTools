using System.Runtime.CompilerServices;

internal static class Isolation
{
    [ModuleInitializer]
    internal static void Initialize()
    {
        var root = Path.Combine(Environment.GetEnvironmentVariable("TMPDIR")
            ?? throw new InvalidOperationException("TMPDIR scratch required"), "auto-tests-" + Guid.NewGuid().ToString("N"));
        if (!Path.IsPathFullyQualified(root)) throw new InvalidOperationException("TMPDIR must be absolute");
        Directory.CreateDirectory(root);
        Environment.SetEnvironmentVariable("NUMDESTOOLS_CONFIG_PATH", Path.Combine(root, "config.json"));
        Environment.SetEnvironmentVariable("NUMDESTOOLS_LOG_PATH", Path.Combine(root, "plugin.log"));
        Environment.SetEnvironmentVariable("NUMDESTOOLS_CONFIG_DIAGNOSTICS_PATH", Path.Combine(root, "diagnostics.log"));
        Environment.SetEnvironmentVariable("ANTHROPIC_AUTH_TOKEN", null);
        File.WriteAllText(Path.Combine(root, "config.json"), System.Text.Json.JsonSerializer.Serialize(new Dictionary<string, string>
        {
            ["OutputRootPath"] = Path.Combine(root, "output"), ["BasePath"] = Path.Combine(root, "base"),
            ["TargetPath"] = Path.Combine(root, "target")
        }));
        typeof(NumDesTools.AutoInsert.ExcelDataAutoInsertMultiNew)
            .GetField("_saveFailurePresenter", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!
            .SetValue(null, (Action<string, string>)((_, _) => { }));
        AppDomain.CurrentDomain.ProcessExit += (_, _) => { try { Directory.Delete(root, true); } catch (IOException) { } catch (UnauthorizedAccessException) { } };
    }
}

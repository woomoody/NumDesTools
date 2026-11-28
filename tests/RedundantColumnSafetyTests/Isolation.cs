using System.Runtime.CompilerServices;
using Xunit;

[assembly: CollectionBehavior(DisableTestParallelization = true)]

internal static class Isolation
{
    [ModuleInitializer]
    internal static void Initialize()
    {
        var scratch = Environment.GetEnvironmentVariable("TMPDIR") ?? throw new InvalidOperationException("TMPDIR scratch required");
        if (!Path.IsPathFullyQualified(scratch)) throw new InvalidOperationException("TMPDIR must be absolute");
        var root = Path.Combine(scratch, "redundant-config-" + Guid.NewGuid().ToString("N"));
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
        AppDomain.CurrentDomain.ProcessExit += (_, _) => { try { Directory.Delete(root, true); } catch (IOException) { } catch (UnauthorizedAccessException) { } };
    }
}

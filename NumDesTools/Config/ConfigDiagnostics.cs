using System.Diagnostics;
using System.Text;

namespace NumDesTools.Config;

/// <summary>
/// Records configuration access failures without reading or logging configuration values.
/// The fallback log is deliberately outside Documents because Documents may be the denied path.
/// </summary>
internal static class ConfigDiagnostics
{
    private static readonly string DiagnosticPath =
        Environment.GetEnvironmentVariable("NUMDESTOOLS_CONFIG_DIAGNOSTICS_PATH") is { Length: > 0 } path
            ? Path.GetFullPath(path)
            : Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "NumDesTools",
                "config-diagnostics.log"
            );

    public static void LogFailure(string path, string phase, Exception error)
    {
        var fullPath = SafeFullPath(path);
        var parent = SafeDirectoryName(fullPath);
        var fileExists = SafeFileExists(fullPath);
        var directoryExists = SafeDirectoryExists(fullPath);
        var parentExists = SafeDirectoryExists(parent);
        var attributes = SafeAttributes(fullPath);
        var readProbe = ProbeRead(fullPath);
        var user = $"{SafeIdentityPart(Environment.UserDomainName)}\\{SafeIdentityPart(Environment.UserName)}";
        var documents = SafeFullPath(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments));
        var process = $"{Process.GetCurrentProcess().ProcessName}/{Environment.ProcessId}";
        var line =
            $"[ConfigDiagnostic] phase={phase}; user={user}; process={process}; "
            + $"path={fullPath}; documents={documents}; parent={parent}; "
            + $"fileExists={fileExists}; directoryExists={directoryExists}; parentExists={parentExists}; "
            + $"attributes={attributes}; readProbe={readProbe}; "
            + $"diagnosticLog={DiagnosticPath}; "
            + $"exception={error.GetType().FullName}; hresult=0x{unchecked((uint)error.HResult):X8}; "
            + $"message={Flatten(error.Message)}";

        // Keep the existing plugin log when it is available.
        try { PluginLog.Write(line); }
        catch { }

        // Debug.Print is useful during an attached Excel-DNA debug session even if Documents is denied.
        try { Debug.Print(line); }
        catch { }

        // Always attempt a per-user fallback file; PluginLog itself may use the denied Documents path.
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(DiagnosticPath)!);
            File.AppendAllText(DiagnosticPath, line + Environment.NewLine, Encoding.UTF8);
        }
        catch { }
    }

    private static string ProbeRead(string path)
    {
        if (string.IsNullOrEmpty(path))
            return "empty-path";
        try
        {
            using var stream = new FileStream(
                path,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete,
                bufferSize: 1,
                options: FileOptions.SequentialScan
            );
            return "readable";
        }
        catch (Exception ex)
        {
            return $"{ex.GetType().Name}/0x{unchecked((uint)ex.HResult):X8}";
        }
    }

    private static string SafeAttributes(string path)
    {
        try { return File.GetAttributes(path).ToString(); }
        catch (Exception ex) { return $"unavailable:{ex.GetType().Name}"; }
    }

    private static bool SafeFileExists(string path)
    {
        try { return File.Exists(path); }
        catch { return false; }
    }

    private static bool SafeDirectoryExists(string path)
    {
        try { return !string.IsNullOrEmpty(path) && Directory.Exists(path); }
        catch { return false; }
    }

    private static string SafeFullPath(string? path)
    {
        if (string.IsNullOrEmpty(path))
            return "<empty>";
        try { return Path.GetFullPath(path); }
        catch { return path; }
    }

    private static string SafeDirectoryName(string path)
    {
        try { return Path.GetDirectoryName(path) ?? "<none>"; }
        catch { return "<unavailable>"; }
    }

    private static string SafeIdentityPart(string? value) =>
        string.IsNullOrEmpty(value) ? "<unknown>" : Flatten(value);

    private static string Flatten(string? value) =>
        (value ?? "<none>").Replace('\r', ' ').Replace('\n', ' ');
}

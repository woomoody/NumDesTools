// Injected only into a disposable source snapshot by run.py; never compiled into production.
namespace NumDesTools.Activity;

internal static class RestoreBackupProbe
{
    internal static Func<string, FileAttributes>? Attributes;
    internal static Func<string, string, SearchOption, IEnumerable<string>>? Enumeration;
    internal static string? Message;
    internal static string? Confirmation;
    internal static string? Result;
    internal static bool ConfirmResult;
    internal static string? Status;
    internal static int StatusActivityCount;
    internal static string[]? StatusActivityIds;
    internal static string[]? StatusWrittenIds;
    internal static Exception? StatusFailure;
    internal static bool FailSave;
    internal static int AttributeCalls;

    // Model Directory.Exists swallowing an attribute failure; this is not an OS ACL test.
    internal static bool BackupRootExists(string path)
    {
        if (Attributes is null) return Directory.Exists(path);
        try { AttributeCalls++; return (Attributes(path) & FileAttributes.Directory) != 0; }
        catch (UnauthorizedAccessException) { return false; }
        catch (IOException) { return false; }
    }
    internal static FileAttributes GetAttributes(string path)
    { AttributeCalls++; return Attributes is null ? File.GetAttributes(path) : Attributes(path); }
    internal static IEnumerable<string> EnumerateFiles(string path, string pattern, SearchOption option) =>
        Enumeration is null ? Directory.EnumerateFiles(path, pattern, option) : Enumeration(path, pattern, option);
    internal static bool SaveWithFriendlyError(OfficeOpenXml.ExcelPackage pkg, string path, string caption) =>
        FailSave && Path.GetFileName(path) == "Icon.xlsx" ? false : NumDesTools.Sync.XlsxCrossSync.SaveWithFriendlyError(pkg, path, caption);
    internal static void Show(string message, string title) => Message = message;
    internal static bool Confirm(string title, string message) { Confirmation = message; return ConfirmResult; }
    internal static void ShowResult(string title, string message) => Result = title + ": " + message;
    internal static void UpdateStatusColumn(List<ActivityDataBackupTool.Activity> activities, string status)
    {
        Status = status; StatusActivityCount = activities.Count; StatusActivityIds = activities.Select(a => a.Id).ToArray();
        StatusWrittenIds = StatusFailure is null ? StatusActivityIds : StatusActivityIds.Take(1).ToArray();
        if (StatusFailure is not null) throw StatusFailure;
    }
    internal static void Reset()
    { Attributes = null; Enumeration = null; Message = null; Confirmation = null; Result = null; ConfirmResult = false; Status = null; StatusActivityCount = 0; StatusActivityIds = null; StatusWrittenIds = null; StatusFailure = null; FailSave = false; AttributeCalls = 0; }
}

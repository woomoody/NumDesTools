global using ExcelDna.Integration;
using Microsoft.Office.Interop.Excel;
using NumDesTools;
using OfficeOpenXml;

var root = Path.Combine(Path.GetTempPath(), "udf-lookup-" + Guid.NewGuid().ToString("N"));
var callerRoot = Path.Combine(root, "caller");
var activeRoot = Path.Combine(root, "active");
Directory.CreateDirectory(callerRoot);
Directory.CreateDirectory(activeRoot);
ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
void Fixture(string folder, string value, string name = "target.xlsx") {
    using var pkg = new ExcelPackage();
    var sheet = pkg.Workbook.Worksheets.Add("Sheet1");
    sheet.Cells[1, 1].Value = "id"; sheet.Cells[1, 2].Value = "field";
    sheet.Cells[2, 1].Value = "key"; sheet.Cells[2, 2].Value = value;
    pkg.SaveAs(new FileInfo(Path.Combine(folder, name)));
}
try {
    Fixture(callerRoot, "caller-value"); Fixture(activeRoot, "active-value");
    var caller = new Worksheet("Same", new Workbook("caller.xlsx", callerRoot), 7);
    var active = new Worksheet("Same", new Workbook("active.xlsx", activeRoot), 9);
    AppServices.App.Sheets[7] = caller; AppServices.App.Sheets[9] = active;
    AppServices.App.ActiveSheet = active; AppServices.App.ActiveWorkbook = active.Parent;
    XlCall.Caller = new ExcelReference(0, 0, 0, 0, (IntPtr)7);
    LookupQueryCache.Clear();
    if (ExcelUdf.FindKeyCol("target.xlsx", 0, "field") != 1) throw new Exception("column");
    if (ExcelUdf.FindKeyRow("target.xlsx", 0, "key") != 1) throw new Exception("row");
    if (ExcelUdf.FindKeyColToRow("target.xlsx", 0, 1, "field") != "caller-value") throw new Exception("column-to-row");
    if (ExcelUdf.FindKeyRowToCol("target.xlsx", 0, 1, "key") != "caller-value") throw new Exception("row-to-column");
    var loads = LookupQueryCache.WorkbookLoadCount;
    if (ExcelUdf.FindKeyRowToCol("target.xlsx", 0, 1, "key") != "caller-value" || LookupQueryCache.WorkbookLoadCount != loads) throw new Exception("warm lookup cache");
    using (var pkg = new ExcelPackage(new FileInfo(Path.Combine(callerRoot, "target.xlsx")))) {
        pkg.Workbook.Worksheets["Sheet1"].Cells[2, 2].Value = "changed-value"; pkg.Save();
    }
    if (ExcelUdf.FindKeyRowToCol("target.xlsx", 0, 1, "key") != "changed-value" || LookupQueryCache.WorkbookLoadCount != loads + 1) throw new Exception("stale lookup cache");
    Console.WriteLine("PASS four UDFs use caller scratch workbook; warm cache and file-change invalidation");
    var backups = Path.Combine(root, "backups"); Directory.CreateDirectory(backups);
    Fixture(callerRoot, "nearby", "Icon.xlsx"); Fixture(backups, "backup", "Icon.xlsx");
    NumDesTools.Activity.ActivityDataBackupTool.BackupRoot = backups;
    using (var locked = new FileStream(Path.Combine(callerRoot, "Icon.xlsx"), FileMode.Open, FileAccess.ReadWrite, FileShare.None)) {
        try { var result = ExcelUdf.FindKeyRowToCol("Icon.xlsx", 0, 1, "key"); throw new Exception($"locked primary silently returned {result}"); }
        catch (IOException) { }
    }
    Console.WriteLine("PASS tracked lookup rejects unreadable primary instead of returning backup success");
    using (var pkg = new ExcelPackage(new FileInfo(Path.Combine(callerRoot, "Icon.xlsx")))) {
        pkg.Workbook.Worksheets["Sheet1"].Cells[2, 1].Value = "other-key"; pkg.Save();
    }
    if (ExcelUdf.FindKeyRowToCol("Icon.xlsx", 0, 1, "key") != "backup") throw new Exception("confirmed primary miss must still try backup");
    Console.WriteLine("PASS tracked lookup preserves backup after confirmed primary miss");
    var denied = new UnauthorizedAccessException("controlled backup provider denial");
    NumDesTools.Activity.ActivityDataBackupTool.BackupFailure = denied;
    try {
        try { ExcelUdf.FindKeyRowToCol("Icon.xlsx", 0, 1, "key"); throw new Exception("backup failure was ignored"); }
        catch (UnauthorizedAccessException e) when (ReferenceEquals(e, denied)) { }
    } finally { NumDesTools.Activity.ActivityDataBackupTool.BackupFailure = null; }
    Console.WriteLine("PASS actual UDF propagates controlled backup-provider denial after primary miss");
    File.Delete(Path.Combine(callerRoot, "Icon.xlsx"));
    Directory.CreateDirectory(Path.Combine(callerRoot, "Icon.xlsx"));
    try { var result = ExcelUdf.FindKeyRowToCol("Icon.xlsx", 0, 1, "key"); throw new Exception($"invalid primary path silently returned {result}"); }
    catch (IOException) { }
    Console.WriteLine("PASS invalid primary path is not mistaken for an absent workbook");
    Directory.Delete(Path.Combine(callerRoot, "Icon.xlsx"));
    var live = Path.Combine(root, "live"); Directory.CreateDirectory(live);
    Fixture(live, "Error未找到", "Icon.xlsx");
    NumDesTools.Activity.ActivityDataBackupTool.LiveRoot = live;
    var literalRow = ExcelUdf.FindKeyRowToCol("Icon.xlsx", 0, 1, "key");
    if (literalRow != "Error未找到") throw new Exception($"literal sentinel row was replaced by {literalRow}");
    var literalCol = ExcelUdf.FindKeyColToRow("Icon.xlsx", 0, 1, "field");
    if (literalCol != "Error未找到") throw new Exception($"literal sentinel column was replaced by {literalCol}");
    Console.WriteLine("PASS live literal sentinel remains an actual match for both string UDFs");
    var badRoot = Path.Combine(root, "live-root-is-file");
    File.WriteAllText(badRoot, "not a directory");
    NumDesTools.Activity.ActivityDataBackupTool.LiveRoot = badRoot;
    using (var rootLock = new FileStream(badRoot, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) {
        try { var result = ExcelUdf.FindKeyRowToCol("Icon.xlsx", 0, 1, "key"); throw new Exception($"invalid locked live root silently returned {result}"); }
        catch (IOException) { }
    }
    Console.WriteLine("PASS invalid locked live root is rejected");
    NumDesTools.Activity.ActivityDataBackupTool.LiveRoot = Path.Combine(root, "missing-live");
    if (ExcelUdf.FindKeyRowToCol("Icon.xlsx", 0, 1, "key") != "backup") throw new Exception("missing live root must still allow backup");
    foreach (var failure in new Exception[] { new UnauthorizedAccessException("probe"), new IOException("device probe") }) {
        bool triedBackup = false;
        try {
            FormalTableLookupFallback.FindKeyRowToCol(callerRoot, "Icon.xlsx", 0, 1, "key", "Sheet1",
                rootsProvider: () => (backups, live),
                liveFileFinder: (r,n) => FormalTableLookupFallback.FindLiveFile(r,n, _ => throw failure, (_,_) => Array.Empty<string>()),
                backupCandidatesProvider: (_,_) => { triedBackup = true; return Array.Empty<string>(); });
            throw new Exception("live root attribute failure was ignored");
        } catch (Exception e) when (ReferenceEquals(e, failure)) { }
        if (triedBackup) throw new Exception("backup consulted after live root error");
    }
    var enumerationFailure = new IOException("enumeration probe");
    try {
        FormalTableLookupFallback.FindKeyRowToCol(callerRoot, "Icon.xlsx", 0, 1, "key", "Sheet1",
            rootsProvider: () => (backups, live),
            liveFileFinder: (r,n) => FormalTableLookupFallback.FindLiveFile(r,n, _ => FileAttributes.Directory, (_,_) => throw enumerationFailure));
        throw new Exception("live enumeration error ignored");
    } catch (IOException e) when (ReferenceEquals(e, enumerationFailure)) { }
    Console.WriteLine("PASS missing live root falls back; injected access/device/enumeration failures propagate");
} finally { Directory.Delete(root, true); }

namespace Newtonsoft.Json { public class Placeholder {} }
namespace NumDesTools.Activity { public static class ActivityDataBackupTool {
 public static string BackupRoot = "";
 public static string LiveRoot = "";
 public static bool IsTrackedTableFile(string name) => name == "Icon.xlsx";
 public static IReadOnlyList<string> FindAllBackups(string root,string name) => Directory.GetFiles(root, name);
 // Harness boundary double; production backup selection is covered by plugin tests.
 public static Exception? BackupFailure;
 public static IReadOnlyList<string> FindAllBackupsForLookup(string root,string name) =>
     BackupFailure is null ? FindAllBackups(root,name) : throw BackupFailure;
 public static (string BackupRoot,string LiveRoot) LoadRoots() => (BackupRoot, LiveRoot);
 public static string? FindFileUnder(string root,string name) => File.Exists(Path.Combine(root,name)) ? Path.Combine(root,name) : null;
} }
namespace ExcelDna.Integration {
 [AttributeUsage(AttributeTargets.Method)] public class ExcelFunctionAttribute : Attribute { public string Category {get;set;} = ""; public bool IsVolatile {get;set;} public bool IsMacroType {get;set;} public string Description {get;set;} = ""; }
 [AttributeUsage(AttributeTargets.Parameter)] public class ExcelArgumentAttribute : Attribute { public bool AllowReference {get;set;} public string Name {get;set;} = ""; public string Description {get;set;} = ""; }
 public sealed class ExcelEmpty { }
 public sealed class ExcelReference { public int RowFirst {get;} public int ColumnFirst {get;} public IntPtr SheetId {get;} public List<ExcelReference> InnerReferences => new(){this}; public ExcelReference(int rf,int rl,int cf,int cl,IntPtr id) { RowFirst=rf; ColumnFirst=cf; SheetId=id; } }
 public static class XlCall {
  public const int xlfCaller=1, xlfReftext=2, xlSheetId=3;
  public static object Caller {get;set;} = "";
  public static object Excel(int fn, params object[] args) {
   if (fn==xlfCaller) return Caller;
   if (fn==xlfReftext) { var r=(ExcelReference)args[0]; return $"{r.SheetId}:{r.RowFirst}:{r.ColumnFirst}"; }
   if (fn==xlSheetId) { var name=(string)args[0]; var sheet=NumDesTools.AppServices.App.Sheets.Values.Single(s=>$"[{s.Parent.Name}]{s.Name}"==name); return new ExcelReference(0,0,0,0,(IntPtr)sheet.Id); }
   throw new InvalidOperationException("Unexpected XlCall");
  }
 }
}
namespace Microsoft.Office.Interop.Excel {
 public class Workbook(string name,string path) { public string Name {get;} = name; public string Path {get;} = path; }
 public class Worksheet(string name, Workbook parent, int id) { public string Name {get;}=name; public Workbook Parent {get;}=parent; public int Id {get;}=id; public Cells Cells {get;} = new(); }
 public class RangeCollection { public Range this[string address] {get { var p=address.Split(':'); return new Range { Worksheet=NumDesTools.AppServices.App.Sheets[int.Parse(p[0])] }; }} }
 public class Cells { public Range this[int r,int c] => new(); }
 public class Range { public Worksheet Worksheet {get;set;} = null!; public object? Value {get;set;} }
}
namespace NumDesTools {
 public static class AppServices { public static TestApplication App {get;} = new(); }
 public class TestApplication { public Worksheet ActiveSheet {get;set;} = null!; public Workbook ActiveWorkbook {get;set;} = null!; public Dictionary<int,Worksheet> Sheets {get;} = new(); public IEnumerable<Workbook> Workbooks => Sheets.Values.Select(s=>s.Parent).Distinct(); public RangeCollection Range {get;} = new(); public Microsoft.Office.Interop.Excel.Range Union(Microsoft.Office.Interop.Excel.Range a, Microsoft.Office.Interop.Excel.Range b) => throw new NotSupportedException(); }
}

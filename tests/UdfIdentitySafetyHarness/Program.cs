global using ExcelDna.Integration;
using NumDesTools;
using Microsoft.Office.Interop.Excel;
using Range = Microsoft.Office.Interop.Excel.Range;

var active = new Worksheet("Same", new Workbook("active.xlsx", "wrong-root"), 9);
active.Cells[1, 1].Interior.Color = 0x030201;
var referenced = new Worksheet("Same", new Workbook("referenced.xlsx", @"C:\caller"), 7);
referenced.Cells[1, 1].Interior.Color = 0x060504;
AppServices.App.ActiveSheet = active;
AppServices.App.Sheets[7] = referenced;
AppServices.App.Sheets[9] = active;
var actual = ExcelUdf.GetCellColor(new ExcelReference(0, 0, 0, 0, (IntPtr)7));
if (actual != "4#5#6") throw new Exception($"GetCellColor selected wrong sheet: expected 4#5#6, got {actual}");
Console.WriteLine("PASS GetCellColor reference identity");
referenced.Cells[1, 2].Value = "referenced-nearest";
active.Cells[1, 2].Value = "active-nearest";
actual = ExcelUdf.FindKeyClose(new ExcelReference(2, 2, 1, 1, (IntPtr)7), true);
if (actual != "referenced-nearest") throw new Exception($"FindKeyClose wrong sheet: {actual}");
Console.WriteLine("PASS FindKeyClose reference identity and upward search");
XlCall.Caller = new ExcelReference(0, 0, 0, 0, (IntPtr)7);
ExcelUdf.FindKeyCol("other.xlsx", 0, "k");
if (LookupQueryCache.Root != @"C:\caller") throw new Exception($"FindKeyCol wrong root: {LookupQueryCache.Root}");
Console.WriteLine("PASS FindKeyCol caller root");
LookupQueryCache.Root = null;
ExcelUdf.FindKeyRow("other.xlsx", 0, "k");
if (LookupQueryCache.Root != @"C:\caller") throw new Exception($"FindKeyRow wrong root: {LookupQueryCache.Root}");
Console.WriteLine("PASS FindKeyRow caller root");
LookupQueryCache.Root = null;
ExcelUdf.FindKeyColToRow("other.xlsx", 0, 1, "k");
if (LookupQueryCache.Root != @"C:\caller") throw new Exception($"FindKeyColToRow wrong root: {LookupQueryCache.Root}");
Console.WriteLine("PASS FindKeyColToRow caller root");
LookupQueryCache.Root = null;
ExcelUdf.FindKeyRowToCol("other.xlsx", 0, 1, "k");
if (LookupQueryCache.Root != @"C:\caller") throw new Exception($"FindKeyRowToCol wrong root: {LookupQueryCache.Root}");
Console.WriteLine("PASS FindKeyRowToCol caller root");
ExcelUdf.SetCellColor("2");
if (referenced.Cells[1, 1].Interior.Color != 0x7FFFD4 || active.Cells[1, 1].Interior.Color != 0x030201)
    throw new Exception("SetCellColor did not write exclusively to the caller sheet");
Console.WriteLine("PASS SetCellColor caller identity");
referenced.Cells[1, 1].Interior.Color = 0;
referenced.Cells[1, 2].Interior.Color = 0;
referenced.Cells[2, 1].Interior.Color = 0;
referenced.Cells[2, 2].Interior.Color = 0;
referenced.Cells[4, 4].Interior.Color = 0;
referenced.Cells[3, 3].Interior.Color = 123;
XlCall.Caller = new ExcelReference(new[] { new[] {0, 1, 0, 1}, new[] {3, 3, 3, 3} }, (IntPtr)7);
ExcelUdf.SetCellColor("2");
foreach (var pos in new[] { (1,1), (1,2), (2,1), (2,2), (4,4) })
    if (referenced.Cells[pos.Item1, pos.Item2].Interior.Color != 0x7FFFD4)
        throw new Exception($"SetCellColor omitted caller area cell {pos}");
if (referenced.Cells[3, 3].Interior.Color != 123 || active.Cells[1, 1].Interior.Color != 0x030201)
    throw new Exception("SetCellColor wrote outside caller areas");
XlCall.Caller = new ExcelReference(0, 0, 0, 0, (IntPtr)7);
Console.WriteLine("PASS SetCellColor complete disjoint caller areas");
referenced.Cells[1,1].Interior.Color = 51;
referenced.Cells[4,4].Interior.Color = 52;
XlCall.Caller = new ExcelReference(new[] { new[] {0, 1, 0, 1}, new[] {3, 3, 3, 3} }, (IntPtr)7);
XlCall.FailRow = 3;
try { ExcelUdf.SetCellColor("2"); throw new Exception("unresolvable later area accepted"); }
catch (InvalidOperationException) { }
if (referenced.Cells[1,1].Interior.Color != 51 || referenced.Cells[4,4].Interior.Color != 52) throw new Exception("partial range modified before area resolution");
XlCall.FailRow = null;
XlCall.Caller = new ExcelReference(0, 0, 0, 0, (IntPtr)7);
Console.WriteLine("PASS unresolvable later area rejects without writing");
referenced.Cells[3, 1].Value = "left-nearest";
actual = ExcelUdf.FindKeyClose(new ExcelReference(2, 2, 2, 2, (IntPtr)7), false);
if (actual != "left-nearest") throw new Exception($"FindKeyClose left search: {actual}");
referenced.Cells[3, 3].Value = "self";
if (ExcelUdf.FindKeyClose(new ExcelReference(2, 2, 2, 2, (IntPtr)7), false) != "self") throw new Exception("FindKeyClose own value");
Console.WriteLine("PASS FindKeyClose left and self semantics");
var unsaved = new Worksheet("Same", new Workbook("Book1", ""), 12);
AppServices.App.Sheets[12] = unsaved;
XlCall.Caller = new ExcelReference(0, 0, 0, 0, (IntPtr)12);
Action[] calls = {
    () => ExcelUdf.FindKeyCol("other.xlsx", 0, "k"),
    () => ExcelUdf.FindKeyRow("other.xlsx", 0, "k"),
    () => ExcelUdf.FindKeyColToRow("other.xlsx", 0, 1, "k"),
    () => ExcelUdf.FindKeyRowToCol("other.xlsx", 0, 1, "k")
};
foreach (var call in calls) {
    LookupQueryCache.Root = null;
    try { call(); throw new Exception("unsaved workbook was accepted"); }
    catch (InvalidOperationException) { }
    if (LookupQueryCache.Root != null) throw new Exception("unsaved workbook reached cache");
}
XlCall.Caller = "not a reference";
try { calls[0](); throw new Exception("invalid caller was accepted"); }
catch (InvalidOperationException) { }
XlCall.Caller = new ExcelReference(0, 0, 0, 0, (IntPtr)7);
AppServices.App.Redirect = 9;
try { calls[0](); throw new Exception("mismatched sheet identity was accepted"); }
catch (InvalidOperationException) { }
AppServices.App.Redirect = null;
Console.WriteLine("PASS unsaved, unknown caller and mismatched identity rejected");
var ambiguous = new Worksheet("Same", new Workbook("referenced.xlsx", @"D:\other"), 13);
AppServices.App.Sheets[13] = ambiguous;
AppServices.App.Redirect = 13;
try { calls[0](); throw new Exception("ambiguous workbook identity was accepted"); }
catch (InvalidOperationException) { }
AppServices.App.Redirect = null;
AppServices.App.Sheets.Remove(13);
Console.WriteLine("PASS ambiguous duplicate workbook names rejected");
NumDesTools.Activity.ActivityDataBackupTool.Tracked = true;
foreach (var call in calls) {
    FormalTableLookupFallback.Root = null;
    call();
    if (FormalTableLookupFallback.Root != @"C:\caller") throw new Exception("tracked lookup used wrong caller root");
}
NumDesTools.Activity.ActivityDataBackupTool.Tracked = false;
Console.WriteLine("PASS all four tracked-table branches use caller root");

namespace Newtonsoft.Json { public class Placeholder {} }
namespace NPOI.XSSF.UserModel { public class Placeholder {} }
namespace NumDesTools.Activity { public static class ActivityDataBackupTool { public static bool Tracked; public static bool IsTrackedTableFile(string name) => Tracked; } }
namespace ExcelDna.Integration {
 [AttributeUsage(AttributeTargets.Method)] public class ExcelFunctionAttribute : Attribute { public string Category {get;set;} public bool IsVolatile {get;set;} public bool IsMacroType {get;set;} public string Description {get;set;} }
 [AttributeUsage(AttributeTargets.Parameter)] public class ExcelArgumentAttribute : Attribute { public bool AllowReference {get;set;} public string Name {get;set;} public string Description {get;set;} }
 public sealed class ExcelEmpty { }
 public sealed class ExcelReference { public int RowFirst {get;} public int RowLast {get;} public int ColumnFirst {get;} public int ColumnLast {get;} public IntPtr SheetId {get;} public List<ExcelReference> InnerReferences {get;}
  public ExcelReference(int rf,int rl,int cf,int cl,IntPtr id) { RowFirst=rf; RowLast=rl; ColumnFirst=cf; ColumnLast=cl; SheetId=id; InnerReferences=new(){this}; }
  public ExcelReference(int[][] areas,IntPtr id) : this(areas[0][0],areas[0][1],areas[0][2],areas[0][3],id) { InnerReferences=areas.Select(a=>new ExcelReference(a[0],a[1],a[2],a[3],id)).ToList(); }
 }
 public static class XlCall {
  public const int xlfCaller=1, xlfReftext=2, xlSheetId=3;
  public static object Caller {get;set;}
  public static int? FailRow {get;set;}
  public static object Excel(int fn, params object[] args) {
   if (fn==xlfCaller) return Caller;
   if (fn==xlfReftext) { var r=(ExcelReference)args[0]; if (r.RowFirst==FailRow) throw new InvalidOperationException("unresolvable reference"); return $"{r.SheetId}:{r.RowFirst}:{r.RowLast}:{r.ColumnFirst}:{r.ColumnLast}"; }
   if (fn==xlSheetId) { var name=(string)args[0]; var sheet=NumDesTools.AppServices.App.Sheets.Values.First(s=>$"[{s.Parent.Name}]{s.Name}"==name); return new ExcelReference(0,0,0,0,(IntPtr)sheet.Id); }
   throw new InvalidOperationException("Unexpected XlCall");
  }
 }
}
namespace Microsoft.Office.Interop.Excel {
 public class Workbook { public Workbook(string name,string path){Name=name; Path=path;} public string Name {get;} public string Path {get;} }
 public class Worksheet { public Worksheet(string name,Workbook parent,int id){Name=name;Parent=parent;Id=id;} public string Name {get;} public Workbook Parent {get;} public int Id {get;} public Cells Cells {get;} = new(); public RangeCollection Range => new(this); }
 public class RangeCollection { private readonly Worksheet owner; public RangeCollection(Worksheet owner=null){this.owner=owner;} public Range this[string address] {get { var p=address.Split(':'); var sheet=owner ?? NumDesTools.AppServices.App.Sheets[NumDesTools.AppServices.App.Redirect ?? int.Parse(p[0])]; var cells=new List<Range>(); for(int r=int.Parse(p[1])+1;r<=int.Parse(p[2])+1;r++) for(int c=int.Parse(p[3])+1;c<=int.Parse(p[4])+1;c++){var cell=sheet.Cells[r,c]; cell.Worksheet=sheet; cells.Add(cell);} return Range.Group(sheet, cells); }} }
 public class Cells { private readonly Dictionary<(int,int),Range> cells = new(); public Range this[int r,int c] {get { if (!cells.TryGetValue((r,c),out var cell)) cells[(r,c)]=cell=new(); return cell; }} }
 public class Range { public Worksheet Worksheet {get;set;} public Interior Interior {get;set;} = new(); public object Value {get;set;} public List<Range> Members {get;set;}
  public static Range Group(Worksheet sheet,List<Range> cells) => new() { Worksheet=sheet, Members=cells, Interior=new Interior(value=>{foreach(var cell in cells) cell.Interior.Color=value;}, ()=>cells[0].Interior.Color) };
 }
 public class Interior { private int color; private readonly Action<int> write; private readonly Func<int> read; public Interior(Action<int> write=null,Func<int> read=null){this.write=write;this.read=read;} public int Color {get=>read==null?color:read();set {color=value;write?.Invoke(value);}} }
}
namespace NumDesTools {
 public static class AppServices { public static TestApplication App {get;} = new(); }
 public class TestApplication { public Worksheet ActiveSheet {get;set;} public Dictionary<int,Worksheet> Sheets {get;} = new(); public IEnumerable<Workbook> Workbooks => Sheets.Values.Select(s=>s.Parent).Distinct(); public int? Redirect {get;set;} public Workbook ActiveWorkbook {get;set;} = new("active.xlsx", "wrong-root"); public RangeCollection Range {get;} = new(); public Range Union(Range a,Range b) => Microsoft.Office.Interop.Excel.Range.Group(a.Worksheet, a.Members.Concat(b.Members).ToList()); }
 public static class LookupQueryCache { public static string Root; public static int FindKeyCol(string a,string b,int c,string d,string e){Root=a; return -1;} public static int FindKeyRow(string a,string b,int c,string d,string e){Root=a; return -1;} public static string FindKeyColToRow(string a,string b,int c,int d,string e,string f){Root=a; return "";} public static string FindKeyRowToCol(string a,string b,int c,int d,string e,string f){Root=a; return "";} }
 public static class FormalTableLookupFallback { public static string Root; public static int FindKeyCol(string a,string b,int c,string d,string e){Root=a; return -1;} public static int FindKeyRow(string a,string b,int c,string d,string e){Root=a; return -1;} public static string FindKeyColToRow(string a,string b,int c,int d,string e,string f){Root=a; return "";} public static string FindKeyRowToCol(string a,string b,int c,int d,string e,string f){Root=a; return "";} }
}

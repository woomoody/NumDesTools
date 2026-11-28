// Controlled host boundary. Generated.cs contains the verbatim production update and queue methods.
using System.Collections;
using NumDesTools.AutoInsert;

static class Program
{
    static int Main(string[] args)
    {
        if (args.Contains("legacy"))
        {
            Host.Reset(missingReference: false);
            var g = (IDictionary<string,object>)Host.Sources["ActivityClientHierarchyGroupData.xlsx"].Last();
            g["hierarchyActivityIDs"] = "[hierarchy-1,missing]";
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            string[,] expected = {
                { "activity-1", "activity", "-1", "7", "2", "{}", "1", "34", "group-1" },
                { "group-1", "group", "-1", "7", "1", "{}", "1", "34", "group-1" },
            };
            for (int r=0;r<2;r++) for(int c=0;c<9;c++)
                Check(Host.Cells.TryGetValue((2+r,1+c), out var actual) && Equals(expected[r,c], actual), $"legacy ({r},{c}) mismatch");
            Console.WriteLine("PASS frozen HEAD skips unresolved reference and writes both complete rows");
            return 0;
        }
        var failures = 0;
        Run("silent resize failure is detected and restored", () =>
        {
            Host.Reset(missingReference: false);
            Host.Target.Range = new FakeRange(Host.Target.Parent,4,3,4,9);
            Host.Cells[(7,3)] = "old-third";
            var before = Host.Snapshot();
            Host.IgnoreResize = true;
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(before == Host.Snapshot(), "silent resize mismatch not restored");
            Check(Host.Messages.Any(m => m.Contains("失败") && m.Contains("范围")), "resize mismatch not reported");
        });
        Run("changed header during write is not reported as success", () =>
        {
            Host.Reset(missingReference: false);
            Host.CorruptHeaderOnWrite = true;
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Host.Messages.Any(m => m.Contains("失败") && m.Contains("表头")), "changed output headers not reported");
        });
        Run("table not at UsedRange origin refuses without mutation", () =>
        {
            Host.Reset(missingReference: false);
            Host.Target.Parent.UsedRange = new FakeRange(Host.Target.Parent,1,1,8,12);
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(before == Host.Snapshot(), "offset table changed data");
            Check(Host.Messages.Any(m => m.Contains("布局") || m.Contains("UsedRange")), "incompatible origin not reported");
        });
        Run("id and name outside first two UsedRange columns refuse", () =>
        {
            Host.Reset(missingReference: false);
            var headers = (object[,])Host.Target.HeaderRowRange.Value2;
            (headers[1,1], headers[1,3]) = (headers[1,3], headers[1,1]);
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(before == Host.Snapshot(), "incompatible column order changed data");
            Check(Host.Messages.Any(m => m.Contains("布局") || m.Contains("前两列")), "incompatible order not reported");
        });
        Run("numeric close default survives update and consumer addition", () =>
        {
            Host.Reset(missingReference: false);
            Host.EnumTable.DataBodyRange.Value2[0,2] = 7d;
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            var (header, rows) = PubMetToExcel.ExcelDataToList(Host.Target.Parent);
            var closeColumn = header.IndexOf("活动关闭时间");
            var idColumn = header.IndexOf("活动id");
            var matching = rows.Where(row => row[0] != null && row[1] != null)
                .Single(row => Equals(row[idColumn], "activity-1"));
            var close = matching[closeColumn];
            Check(close is double, "close time was not preserved as a number through ExcelDataToList");
            dynamic dynamicClose = close;
            Check(Equals(dynamicClose + 1, 8d), "Source-equivalent close plus one must be numeric 8");
        });
        Run("mixed references keep valid complete rows and report skips", () =>
        {
            Host.Reset(missingReference: false);
            var group = (IDictionary<string,object>)Host.Sources["ActivityClientHierarchyGroupData.xlsx"].Last();
            group["hierarchyActivityIDs"] = "[hierarchy-1,missing]";
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Check(Host.Queue.Count == 1, "valid rows were blocked by one missing hierarchy");
            Host.Drain();
            string[,] expected = {
                { "activity-1", "activity", "2", "-1", "7", "{}", "1", "34", "group-1" },
                { "group-1", "group", "1", "-1", "7", "{}", "1", "34", "group-1" },
            };
            for (int r=0;r<2;r++) for(int c=0;c<9;c++)
                Check(Host.Cells.TryGetValue((5+r,3+c), out var actual) && Equals(expected[r,c], actual), $"mixed ({r},{c}) mismatch");
            Check(Host.Messages.Any(m => m.Contains("跳过") && m.Contains("group-1") && m.Contains("missing")), "missing reference not reported as skipped");
        });
        Run("workbook switch while queued refuses write", () =>
        {
            Host.Reset(missingReference: false);
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Check(Host.Queue.Count == 1, "macro not queued");
            AppServices.App.ActiveWorkbook = new FakeWorkbook();
            Host.Drain();
            Check(before == Host.Snapshot(), "workbook switch changed target");
            Check(Host.Messages.Any(m => m.Contains("变化")), "workbook switch not reported");
        });
        Run("occupied expansion region refuses write", () =>
        {
            Host.Reset(missingReference: false);
            Host.Target.Range = new FakeRange(Host.Target.Parent,4,3,2,9);
            Host.Cells[(6,4)] = "occupied-outside-table";
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(before == Host.Snapshot(), "occupied expansion data changed");
            Check(Host.Messages.Any(m => m.Contains("扩展区域")), "occupied expansion not reported");
        });
        Run("new rejected request invalidates an older pending write", () =>
        {
            Host.Reset(missingReference: false);
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Check(Host.Queue.Count == 1, "first write not queued");
            var group = (IDictionary<string,object>)Host.Sources["ActivityClientHierarchyGroupData.xlsx"].Last();
            group.Remove("hierarchyActivityIDs");
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(before == Host.Snapshot(), "older request overwrote newer rejected request");
            Check(Host.Messages.Any(m => m.Contains("取代")), "supersession not reported");
        });
        Run("cell write mutation followed by failure is restored and reported", () =>
        {
            Host.Reset(missingReference: false);
            var before = Host.Snapshot();
            Host.FailWrites = 1;
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Check(Host.Queue.Count == 1, "writeback macro not queued for injected failure");
            Host.Drain();
            Check(before == Host.Snapshot(), "failed write was not restored");
            Check(Host.Messages.Any(m => m.Contains("失败") && m.Contains("恢复")), "failure and restoration were not reported");
        });
        Run("resize mutation followed by failure is restored and reported", () =>
        {
            Host.Reset(missingReference: false);
            Host.Target.Range = new FakeRange(Host.Target.Parent, 4, 3, 4, 9);
            Host.Cells[(7,3)] = "old-third-row";
            var before = Host.Snapshot();
            Host.FailResize = 1;
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Check(Host.Queue.Count == 1, "resize macro not queued for injected failure");
            Host.Drain();
            Check(before == Host.Snapshot(), "failed resize was not restored");
            Check(Host.Messages.Any(m => m.Contains("失败") && m.Contains("恢复")), "resize failure not reported");
        });
        Run("failed restoration warns of possible residual changes", () =>
        {
            Host.Reset(missingReference: false);
            Host.FailWrites = 2;
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Host.Messages.Any(m => m.Contains("残留")), "unverified rollback was not reported");
        });
        Run("changed target while queued is rejected without overwriting edits", () =>
        {
            Host.Reset(missingReference: false);
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Cells[(5,3)] = "external-edit";
            var before = Host.Snapshot();
            Host.Drain();
            Check(before == Host.Snapshot(), "stale queued write changed target");
            Check(Host.Messages.Any(m => m.Contains("变化")), "stale target not reported");
        });
        Run("missing target field rejects update", () =>
        {
            Host.Reset(missingReference: false);
            Host.Target.HeaderRowRange.Value2[1,8] = "missing";
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(before == Host.Snapshot(), "missing field changed target");
            Check(Host.Messages.Any(m => m.Contains("活动枚举类型")), "missing target field not identified");
        });
        Run("unresolved hierarchy is skipped without phantom group", () =>
        {
            Host.Reset(missingReference: true);
            var before = Host.Snapshot();
            string error = null;
            try { ExcelDataAutoInsertActivityServer.ModeDataUpdate(); }
            catch (Exception e) { error = e.Message; }
            Host.Drain();
            if (Host.Messages.Count != 0) error = string.Join(";", Host.Messages);
            Check(!string.IsNullOrWhiteSpace(error) && (error.Contains("hierarchy") || error.Contains("层级")), "missing hierarchy must be reported explicitly");
            Check(Equals(Host.Cells.GetValueOrDefault((5,3)), "activity-1") && !Host.Cells.ContainsKey((6,3)), "standalone activity or phantom group mismatch");
        });
        Run("offset table does not clear outside area", () =>
        {
            Host.Reset(missingReference: false);
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Equals(Host.Cells[(8, 12)], "outside"), "cell A2 outside offset table was changed");
        });
        Run("reordered offset table receives exact generated values in one macro", () =>
        {
            Host.Reset(missingReference: false);
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Check(before == Host.Snapshot(), "write occurred before macro execution");
            Check(Host.Queue.Count == 1, "one complete macro must be queued");
            Host.Drain();
            string[,] expected = {
                { "activity-1", "activity", "2", "-1", "7", "{}", "1", "34", "group-1" },
                { "group-1", "group", "1", "-1", "7", "{}", "1", "34", "group-1" },
            };
            for (var r=0; r<2; r++)
                for (var c=0; c<9; c++)
                    Check(Host.Cells.TryGetValue((5+r,3+c), out var actual) && Equals(expected[r,c], actual), $"cell ({5+r},{3+c}) expected {expected[r,c]}, got {actual}");
            Check(Equals(Host.Cells[(8,12)], "outside"), "outside sentinel changed");
        });
        Run("empty group hierarchy is reported and skipped", () =>
        {
            Host.Reset(missingReference: false);
            var group = (IDictionary<string, object>)Host.Sources["ActivityClientHierarchyGroupData.xlsx"].Last();
            group["hierarchyActivityIDs"] = "[]";
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Host.Messages.Any(m => m.Contains("层级") && m.Contains("group-1")), "empty group hierarchy must identify its group");
            Check(Equals(Host.Cells.GetValueOrDefault((5,3)), "activity-1") && !Host.Cells.ContainsKey((6,3)), "empty group produced phantom row");
        });
        Run("missing client reference after valid hierarchy preserves valid rows", () =>
        {
            Host.Reset(missingReference: false);
            var group = (IDictionary<string, object>)Host.Sources["ActivityClientHierarchyGroupData.xlsx"].Last();
            group["hierarchyActivityIDs"] = "[hierarchy-1,hierarchy-2]";
            Host.Sources["ActivityClientHierarchyData.xlsx"] = Host.Sources["ActivityClientHierarchyData.xlsx"].Concat(new object[] { new Dictionary<string,object> { ["id"] = "hierarchy-2", ["activityIds"] = "missing-client" } }).ToArray();
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Host.Messages.Any(m => m.Contains("hierarchy-2")), "missing client reference not identified");
            Check(Equals(Host.Cells.GetValueOrDefault((5,3)), "activity-1") && Equals(Host.Cells.GetValueOrDefault((6,3)), "group-1"), "valid group rows missing");
        });
        Run("all unresolved hierarchy and client references are listed", () =>
        {
            Host.Reset(missingReference: false);
            var group = (IDictionary<string, object>)Host.Sources["ActivityClientHierarchyGroupData.xlsx"].Last();
            group["hierarchyActivityIDs"] = "[missing-hierarchy,hierarchy-2]";
            Host.Sources["ActivityClientHierarchyData.xlsx"] = Host.Sources["ActivityClientHierarchyData.xlsx"].Concat(new object[] { new Dictionary<string,object> { ["id"] = "hierarchy-2", ["activityIds"] = "missing-client" } }).ToArray();
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            var errors = string.Join("\n", Host.Messages);
            Check(errors.Contains("group-1") && errors.Contains("missing-hierarchy") && errors.Contains("hierarchy-2") && errors.Contains("missing-client"), "report must list every unresolved hierarchy and client reference");
            Check(Equals(Host.Cells.GetValueOrDefault((5,3)), "activity-1") && !Host.Cells.ContainsKey((6,3)), "unresolved group produced phantom row");
        });
        Run("empty sources never clear a populated template", () =>
        {
            Host.Reset(missingReference: false);
            foreach (var key in Host.Sources.Keys.ToArray()) Host.Sources[key] = Host.Sources[key].Take(3).ToArray();
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Host.Messages.Any(m => m.Contains("空") || m.Contains("无数据")), "empty source must state why it is refused");
            Check(before == Host.Snapshot(), "empty sources changed target");
        });
        Run("missing enum table is reported before mutation", () =>
        {
            Host.Reset(missingReference: false);
            Host.MissingTable = "活动枚举";
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Host.Messages.Any(m => m.Contains("活动枚举")), "missing enum table not reported");
            Check(before == Host.Snapshot(), "missing enum table changed target");
        });
        Run("missing target table is reported before mutation", () =>
        {
            Host.Reset(missingReference: false);
            Host.MissingTable = "活动模板";
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Host.Messages.Any(m => m.Contains("活动模板")), "missing target table not reported");
            Check(before == Host.Snapshot(), "missing target table changed target");
        });
        Run("missing group source field is reported", () =>
        {
            Host.Reset(missingReference: false);
            var group = (IDictionary<string,object>)Host.Sources["ActivityClientHierarchyGroupData.xlsx"].Last();
            group.Remove("hierarchyActivityIDs");
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Host.Messages.Any(m => m.Contains("hierarchyActivityIDs")), "missing group reference field was not reported");
            Check(before == Host.Snapshot(), "missing group reference field changed target");
        });
        Run("missing hierarchy source field is reported", () =>
        {
            Host.Reset(missingReference: false);
            var row = (IDictionary<string,object>)Host.Sources["ActivityClientHierarchyData.xlsx"].Last();
            row.Remove("activityIds");
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Host.Messages.Any(m => m.Contains("activityIds")), "missing hierarchy activity field was not reported");
            Check(before == Host.Snapshot(), "missing hierarchy activity field changed target");
        });
        Run("missing client source field is reported", () =>
        {
            Host.Reset(missingReference: false);
            var row = (IDictionary<string,object>)Host.Sources["ActivityClientData.xlsx"].Last();
            row.Remove("type");
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Host.Messages.Any(m => m.Contains("type")), "missing client type field was not reported");
            Check(before == Host.Snapshot(), "missing client type field changed target");
        });
        Run("missing enum field is reported without exception", () =>
        {
            Host.Reset(missingReference: false);
            Host.EnumTable.HeaderRowRange.Value2 = new object[,] { { "枚举类型", "前端可获取活动时间2", "活动关闭时间", "活动开启条件", "wrong" } };
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Host.Messages.Any(m => m.Contains("生命周期类型")), "missing field not reported");
            Check(before == Host.Snapshot(), "missing field changed target");
        });
        Run("missing workbook is reported without exception", () =>
        {
            Host.Reset(missingReference: false);
            AppServices.App.ActiveWorkbook = null;
            var before = Host.Snapshot();
            ExcelDataAutoInsertActivityServer.ModeDataUpdate();
            Host.Drain();
            Check(Host.Messages.Any(m => m.Contains("工作簿")), "missing workbook not reported");
            Check(before == Host.Snapshot(), "missing workbook changed target");
        });
        return failures;
        void Run(string name, Action test)
        {
            try { test(); Console.WriteLine("PASS " + name); }
            catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + ex.Message); }
        }
    }
    static void Check(bool ok, string message) { if (!ok) throw new Exception(message); }
}

static class Host
{
    public static Dictionary<(int,int),object> Cells = new();
    public static List<Action> Queue = new();
    public static List<string> Messages = new();
    public static FakeList EnumTable, Target;
    public static string MissingTable;
    public static int FailWrites, FailResize;
    public static bool IgnoreResize, CorruptHeaderOnWrite;
    public static Dictionary<string, IEnumerable<object>> Sources;
    public static void Reset(bool missingReference)
    {
        AppServices.App.ActiveWorkbook = new FakeWorkbook();
        Cells = new() { [(8,12)] = "outside", [(5,3)] = "old", [(6,4)] = "preserve" };
        Queue = new(); Messages = new(); MissingTable = null; FailWrites = 0; FailResize = 0; IgnoreResize = false; CorruptHeaderOnWrite = false;
        EnumTable = new FakeList { HeaderRowRange = new FakeRange { Value2 = new object[,] { { "枚举类型", "前端可获取活动时间2", "活动关闭时间", "活动开启条件", "生命周期类型" } } }, DataBodyRange = new FakeRange { Value2 = new object[,] { { "34", "-1", "7", "{}", "1" } } } };
        var headers = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 9 }, new[] { 1, 1 });
        var names = new[] { "活动id", "活动名称", "是否活动组", "前端可获取活动时间", "活动关闭时间", "活动开启条件", "生命周期类型", "活动枚举类型", "活动组id" };
        for (int i = 0; i < names.Length; i++) { headers[1, i + 1] = names[i]; Cells[(4,3+i)] = names[i]; }
        var wb = AppServices.App.ActiveWorkbook;
        var ws = new FakeWorksheet { Parent = wb };
        wb.Sheet = ws;
        ws.UsedRange = new FakeRange(ws,4,3,3,9);
        Target = new FakeList { Parent = ws, HeaderRowRange = new FakeRange { Value2 = headers }, Range = new FakeRange(ws,4,3,3,9) };
        object[] Pad(params object[] rows) => new object[] { null, null, null }.Concat(rows).ToArray();
        Dictionary<string,object> Row(params string[] pairs) { var r = new Dictionary<string,object>(); for (var i=0;i<pairs.Length;i+=2) r[pairs[i]]=pairs[i+1]; return r; }
        Sources = new() {
            ["ActivityClientHierarchyGroupData.xlsx"] = Pad(Row("id","group-1","hierarchyActivityIDs",missingReference ? "[missing]" : "[hierarchy-1]","#备注","group")),
            ["ActivityClientHierarchyData.xlsx"] = Pad(Row("id","hierarchy-1","activityIds","activity-1")),
            ["ActivityClientData.xlsx"] = Pad(Row("id","activity-1","type","34","#备注","activity")),
        };
    }
    public static void Drain() { while (Queue.Count > 0) { var a = Queue[0]; Queue.RemoveAt(0); a(); } }
    public static string Snapshot() => string.Join("|", Cells.OrderBy(x=>x.Key.Item1).ThenBy(x=>x.Key.Item2).Select(x=>$"{x.Key}:{x.Value}")) + $";table:{Target.Range.RowsCount},{Target.Range.ColsCount}";
}
class FakeApp { public FakeWorkbook ActiveWorkbook {get;set;} = new(); }
class FakeWorkbook
{
    public string Path => "scratch";
    public FakeWorksheet Sheet { get; set; }
    public FakeSheetLookup Worksheets => new(this);
}
class FakeSheetLookup(FakeWorkbook book)
{
    public FakeWorksheet this[string name] => name == "活动模板" ? book.Sheet : throw new Exception("missing sheet");
}
static class AppServices { public static FakeApp App {get;} = new(); }
class FakeCount(int count) { public int Count => count; }
class FakeWorksheet
{
    public FakeWorkbook Parent {get;set;}
    public FakeRange UsedRange {get;set;}
    public FakeCells Cells => new(this);
    public FakeRanges Range => new(this);
    public FakeCount Rows => new(1048576);
    public FakeCount Columns => new(16384);
    public FakeListLookup ListObjects => new();
}
class FakeListLookup { public FakeList this[string name] => name == "活动模板" ? Host.Target : throw new Exception("missing table"); }
class FakeCells(FakeWorksheet sheet) { public FakeRange this[int r, int c] => new(sheet,r,c,1,1); }
class FakeRanges(FakeWorksheet sheet) { public FakeRange this[FakeRange a, FakeRange b] => new(sheet,a.Row,a.Column,b.Row-a.Row+1,b.Column-a.Column+1); }
class FakeRange
{
    private object _value;
    private readonly FakeWorksheet _sheet;
    public int Row {get;} = 1;
    public int Column {get;} = 1;
    public int RowsCount = 1, ColsCount = 1;
    public FakeRange() { }
    public FakeRange(FakeWorksheet sheet, int row, int col, int rows, int cols) { _sheet=sheet; Row=row; Column=col; RowsCount=rows; ColsCount=cols; }
    public dynamic Value => Value2;
    public dynamic Value2
    {
        get
        {
            if (_sheet == null) return _value;
            if (RowsCount == 1 && ColsCount == 1) return Host.Cells.GetValueOrDefault((Row,Column));
            var a = (object[,])Array.CreateInstance(typeof(object), new[] {RowsCount, ColsCount}, new[] {1,1});
            for (int r=0;r<RowsCount;r++) for (int c=0;c<ColsCount;c++) a[r+1,c+1]=Host.Cells.GetValueOrDefault((Row+r,Column+c));
            return a;
        }
        set
        {
            if (_sheet == null) { _value=value; return; }
            if (Host.CorruptHeaderOnWrite) { ((object[,])Host.Target.HeaderRowRange.Value2)[1,3] = "changed-header"; Host.CorruptHeaderOnWrite = false; }
            for (int r=0;r<RowsCount;r++) for(int c=0;c<ColsCount;c++)
            {
                object v = value is Array a ? a.GetValue(a.GetLowerBound(0)+r,a.GetLowerBound(1)+c) : value;
                if (v == null) Host.Cells.Remove((Row+r,Column+c)); else Host.Cells[(Row+r,Column+c)] = v;
                if (Host.FailWrites > 0) { Host.FailWrites--; throw new InvalidOperationException("controlled write failure after mutation"); }
            }
        }
    }
    public object HasFormula => false;
    public object HasArray => false;
    public object MergeCells => false;
    public object HasSpill => false;
    public FakeCount Rows => new(RowsCount);
    public FakeCount Columns => new(ColsCount);
    public FakeResize Resize => new(this);
    public void ClearContents() { for(int r=0;r<RowsCount;r++) for(int c=0;c<ColsCount;c++) Host.Cells.Remove((Row+r,Column+c)); }
    public FakeRange WithSize(int rows, int cols) => new(_sheet,Row,Column,rows,cols);
}
class FakeResize(FakeRange original) { public FakeRange this[int rows, int cols] => original.WithSize(rows,cols); }
class FakeList
{
    public FakeWorksheet Parent {get;set;}
    public FakeRange HeaderRowRange {get;set;}
    public FakeRange DataBodyRange {get;set;}
    public FakeRange Range {get;set;}
    public bool ShowTotals => false;
    public void Resize(FakeRange range) { if (!Host.IgnoreResize) Range = range; if (Host.FailResize > 0) { Host.FailResize--; throw new InvalidOperationException("controlled resize failure after mutation"); } }
}
static class MiniExcel
{
    public static IEnumerable<object> Query(string path, string sheetName, string startCell, bool useHeaderRow) => Host.Sources.Single(p => path.EndsWith(p.Key)).Value;
}
static class MessageBox { public static void Show(string s) => Host.Messages.Add(s); }
static class XlCall
{
    public const int xlSheetId = 1;
    public static object Excel(int function, string sheet) => new ExcelReference(0,0,0,0,1);
}
class ExcelReference(int r1, int r2, int c1, int c2, int sheet)
{
    public int SheetId => sheet;
    public void SetValue(object[,] value)
    {
        for (int r = r1; r <= r2; r++)
        for (int c = c1; c <= c2; c++)
        {
            var key = (r + 1, c + 1);
            var v = value == null ? null : value[r-r1,c-c1];
            if (v == null) Host.Cells.Remove(key); else Host.Cells[key] = v;
        }
    }
}
static class ExcelAsyncUtil { public static void QueueAsMacro(Action callback) => Host.Queue.Add(callback); }
static partial class PubMetToExcel
{
    public static FakeList GetExcelListObjects(string sheetName, string listName)
    {
        if (Host.MissingTable == sheetName) throw new InvalidOperationException("controlled COM lookup failure");
        return sheetName == "活动枚举" ? Host.EnumTable : Host.Target;
    }
}

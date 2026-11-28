using NumDesTools.Export;

namespace NumDesTools.Com;

public class VstoExcel
{
    public static void FixHiddenCellVsto(string[] files)
    {
        var app = AppServices.App;
        var errors = new List<string>();
        void Report(string message)
        {
            errors.Add(message);
            try { PluginLog.Write("[隐藏行列] " + message); } catch { }
        }

        // Capture all values before changing any of them. Never hide the user's Excel.
        var visible = app.Visible;
        var screenUpdating = app.ScreenUpdating;
        var displayAlerts = app.DisplayAlerts;
        var enableEvents = app.EnableEvents;
        void Restore(System.Action action, string property)
        {
            try { action(); }
            catch (Exception ex) { Report($"恢复 {property} 失败：{ex.Message}"); }
        }

        try
        {
            app.ScreenUpdating = false;
            app.DisplayAlerts = false;
            app.EnableEvents = false;
            foreach (var file in files)
            {
                if (Path.GetFileName(file).Contains("~"))
                    continue;

                Workbook? book = null;
                var owned = false;
                try
                {
                    var existingBooks = new List<Workbook>();
                    foreach (Workbook openBook in app.Workbooks)
                    {
                        existingBooks.Add(openBook);
                        if (SamePath(openBook.FullName, file))
                        {
                            book = openBook;
                            break;
                        }
                    }
                    if (book == null)
                    {
                        book = app.Workbooks.Open(file);
                        if (book == null)
                            throw new InvalidOperationException("打开工作簿返回空值");
                        // Excel may return an already-open workbook for an alternate path.
                        owned = !existingBooks.Any(existing => ReferenceEquals(existing, book)
                            || SamePath(existing.FullName, book.FullName));
                    }
                    foreach (Worksheet sheet in book.Worksheets)
                    {
                        if (sheet == null)
                            continue;
                        sheet.Rows.Hidden = false;
                        sheet.Columns.Hidden = false;
                    }
                    // Borrowed workbooks may contain the user's unsaved changes.
                    if (owned)
                        book.Save();
                }
                catch (Exception ex)
                {
                    Report($"处理 {file} 失败：{ex.Message}");
                }
                finally
                {
                    if (owned && book != null)
                    {
                        try { book.Close(false); }
                        catch (Exception ex) { Report($"关闭 {file} 失败：{ex.Message}"); }
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Report($"设置 Excel 状态失败：{ex.Message}");
        }
        finally
        {
            Restore(() => app.Visible = visible, "Visible");
            Restore(() => app.ScreenUpdating = screenUpdating, "ScreenUpdating");
            Restore(() => app.DisplayAlerts = displayAlerts, "DisplayAlerts");
            Restore(() => app.EnableEvents = enableEvents, "EnableEvents");
        }

        if (errors.Count != 0)
        {
            try
            {
                ErrorLogCtp.DisposeCtp();
                ErrorLogCtp.CreateCtpNormal(string.Join("\n", errors));
            }
            catch (Exception ex)
            {
                try { PluginLog.Write("[隐藏行列] 显示错误失败：" + ex.Message); } catch { }
            }
            throw new InvalidOperationException("隐藏行列处理失败，详情见错误日志。\n" + string.Join("\n", errors));
        }
    }

    private static bool SamePath(string left, string right)
    {
        if (string.Equals(left, right, StringComparison.OrdinalIgnoreCase))
            return true;
        try
        {
            if (Uri.TryCreate(left, UriKind.Absolute, out var leftUri) && !leftUri.IsFile
                || Uri.TryCreate(right, UriKind.Absolute, out var rightUri) && !rightUri.IsFile)
                return false;
            return string.Equals(Path.GetFullPath(left), Path.GetFullPath(right), StringComparison.OrdinalIgnoreCase);
        }
        catch { return false; }
    }
}

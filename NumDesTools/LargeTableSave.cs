using System.Threading;
using NumDesTools.Xlsx;
using OfficeOpenXml;

namespace NumDesTools;

/// <summary>
/// 往大表（Item/Type/Icon/Drop/RewardGroup/FindTargetTemplateData 这类超过 1.2MB 的配置表）写数据后的统一保存：
/// 1. 顺带清掉条件格式——大表上的"重复值高亮"常铺到 1048576 行，是手改卡顿的主因；
/// 2. 调用方能提供写格记录且没插删行时走手术式写回（比 EPPlus 全量保存快 3~4 倍），否则 EPPlus。
/// 清掉的条件格式会弹一次提示（批量场景由调用方用 <see cref="Notice"/> 汇总后统一提示）。
/// </summary>
internal static class LargeTableSave
{
    /// 大表判定：文件体积（与"手改卡"的体感一致，也是手术式写回划算的门槛）
    internal const long LargeTableBytes = 1_200_000;

    internal static bool IsLarge(string path) =>
        File.Exists(path) && new FileInfo(path).Length >= LargeTableBytes;

    /// 普通写入点的替换：大表先清条件格式再 EPPlus 保存，清了就提示。
    /// 需要保留原有异常语义（文件占用等）的调用方，异常照常抛出。
    internal static void SaveAndNotify(ExcelPackage package, string caption)
    {
        var removed = StripConditionalFormats(package, onlySheets: null);
        package.Save();
        EpplusStyleRepair.FixDanglingNamedStyles(package.File.FullName);
        RecordNotice(package.File.Name, removed, caption);
    }

    internal static NumDesTools.XlsxEditor.AtomicWriteResult SaveAtomicAndNotify(
        ExcelPackage package, string path, NumDesTools.ConflictResolver.FileVersionSnapshot version, string caption,
        Action<string>? validateSaved = null)
    {
        var removed = StripConditionalFormats(package, onlySheets: null);
        var result = NumDesTools.XlsxEditor.AtomicFileWriter.Write(path, temp =>
        {
            package.SaveAs(new FileInfo(temp));
            EpplusStyleRepair.FixDanglingNamedStyles(temp);
            validateSaved?.Invoke(temp);
        }, version);
        if (result.Succeeded)
            RecordNotice(Path.GetFileName(path), removed, caption);
        return result;
    }

    private static void RecordNotice(string fileName, int removed, string caption)
    {
        if (removed <= 0)
            return;
        lock (BatchGate)
        {
            if (_batchDepth > 0)
            {
                _batchRemoved[fileName] = removed;
                return;
            }
        }
        ShowNotice(new Dictionary<string, int> { [fileName] = removed }, caption);
    }

    private static readonly object BatchGate = new();
    private static int _batchDepth;
    private static readonly Dictionary<string, int> _batchRemoved = new();

    /// 批量写多张表的循环外包一层：期间 <see cref="SaveAndNotify"/> 只记账，最外层结束时统一弹一次。
    internal static IDisposable BeginBatch(string caption)
    {
        lock (BatchGate)
            _batchDepth++;
        return new BatchScope(caption);
    }

    private sealed class BatchScope(string caption) : IDisposable
    {
        private int _disposed;

        public void Dispose()
        {
            if (Interlocked.Exchange(ref _disposed, 1) != 0)
                return;
            Dictionary<string, int>? done = null;
            lock (BatchGate)
                if (--_batchDepth == 0 && _batchRemoved.Count > 0)
                {
                    done = new Dictionary<string, int>(_batchRemoved);
                    _batchRemoved.Clear();
                }
            if (done is not null)
                ShowNotice(done, caption);
        }
    }

    /// <param name="writes">每个 sheet 的格子写入；null 表示有插删行等结构变更，只能 EPPlus</param>
    /// <returns>清掉的条件格式条数（非大表为 0）</returns>
    internal static int Save(
        ExcelPackage package,
        IReadOnlyDictionary<string, IReadOnlyList<CellWrite>>? writes
    )
    {
        var path = package.File.FullName;
        if (!IsLarge(path))
        {
            FileLockHelper.SaveWithRetry(package);
            return 0;
        }

        if (writes is { Count: > 0 })
        {
            try
            {
                var removed = SurgicalXlsxWriter.Write(
                    path,
                    writes,
                    removeConditionalFormats: true
                );
                PluginLog.Write(
                    $"[LargeTableSave] 手术式写回: {Path.GetFileName(path)} 清除条件格式 {removed} 处"
                );
                return removed;
            }
            catch (Exception ex) when (ex is SurgicalWriteUnsupportedException or IOException)
            {
                PluginLog.Write(
                    $"[LargeTableSave] 手术式写回不支持，回退 EPPlus: {Path.GetFileName(path)} ({ex.Message})"
                );
            }
        }

        var total = StripConditionalFormats(package, writes?.Keys.ToHashSet());
        FileLockHelper.SaveWithRetry(package);
        return total;
    }

    /// 大表才清；onlySheets 为 null 时清所有非 # 辅助 sheet
    internal static int StripConditionalFormats(ExcelPackage package, HashSet<string>? onlySheets)
    {
        if (!IsLarge(package.File.FullName))
            return 0;
        var total = 0;
        foreach (var ws in package.Workbook.Worksheets)
        {
            if (onlySheets is not null ? !onlySheets.Contains(ws.Name) : ws.Name.StartsWith('#'))
                continue;
            total += ws.ConditionalFormatting.Count;
            ws.ConditionalFormatting.RemoveAll();
        }
        if (total > 0)
            PluginLog.Write($"[LargeTableSave] {package.File.Name} 清除条件格式 {total} 处");
        return total;
    }

    /// 汇总提示文本；没有清除任何条件格式时返回 null
    internal static string? Notice(IReadOnlyDictionary<string, int> removedByFile)
    {
        var hit = removedByFile.Where(kv => kv.Value > 0).ToList();
        if (hit.Count == 0)
            return null;
        return "以下大表（超过 1.2MB）写入时已清除条件格式，大表上的条件格式会让手动编辑明显卡顿：\n\n"
            + string.Join("\n", hit.Select(kv => $"  {kv.Key}：{kv.Value} 处"));
    }

    internal static void ShowNotice(IReadOnlyDictionary<string, int> removedByFile, string caption)
    {
        if (Notice(removedByFile) is { } text)
            MessageBox.Show(
                text,
                $"{caption} —— 已清除大表条件格式",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            );
    }
}

using NumDesTools.ConflictResolver;

namespace NumDesTools.XlsxEditor;

public partial class MainWindow
{
    // A single preview version per normalized workbook path, shared by all sheet tabs.
    private readonly Dictionary<string, FileVersionSnapshot> _fileVersions =
        new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _loadingFiles = new(StringComparer.OrdinalIgnoreCase);
    private bool _windowClosed;

    // Optional no-window test adapter avoids reading real user freeze settings.
    internal Func<string, string, (int Cols, int Rows)>? FreezeLookup { get; set; }
    internal Action? BeforeLoadRead { get; set; }
}

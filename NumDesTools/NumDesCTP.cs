using System.Diagnostics.CodeAnalysis;
using System.Windows.Forms.Integration;
using Font = System.Drawing.Font;
using ListBox = System.Windows.Forms.ListBox;
using UserControl = System.Windows.Forms.UserControl;

#pragma warning disable CA1416

namespace NumDesTools;

[ComVisible(true)]
#region 升级net6后带来的问题，UserControl需要一个显示的"默认接口"

public interface ISelfControl { }

[Guid("1a8ae86d-ac44-44cb-8b60-c9b30264be15")]
[ComDefaultInterface(typeof(ISelfControl))]
public class SelfControl : UserControl, ISelfControl;

#endregion

[SuppressMessage("ReSharper", "InconsistentNaming")]
public partial class NumDesCTP
{
    private static readonly Dictionary<string, CustomTaskPane> ctpsWF = new();
    private static readonly Dictionary<string, CustomTaskPane> ctpsWPF = new();
    private static readonly object _ctpLock = new();
    private static readonly NumDesCtpLifetimeState _lifetime = new();

    // 每个 WPF CTP 独立持有自己的 SelfControl 宿主，不再共享静态单字段
    private static readonly Dictionary<string, SelfControl> _wpfHosts = new();
    private static readonly Dictionary<string, SelfControl> _wfHosts = new();

    private static bool _clearingPanels;

    public static object ShowCTP(
        int width,
        string name,
        bool isWPF,
        string eleTag,
        System.Windows.Controls.UserControl controlWPF,
        MsoCTPDockPosition dockPosition
    )
    {
        var generation = _lifetime.Capture();
        if (generation == null || _clearingPanels)
        {
            if (isWPF && controlWPF != null)
                DestroyUnadoptedContent(controlWPF);
            return null;
        }
        if (
            isWPF
            && controlWPF != null
            && IsBorrowedContent(controlWPF)
            && !(
                _wpfHosts.TryGetValue(name, out var contentHost)
                && ReferenceEquals(contentHost.Tag, controlWPF)
            )
        )
            throw new InvalidOperationException("CTP content already belongs to another host.");
        CustomTaskPane ctpWF;
        CustomTaskPane ctpWPF;
        if (!isWPF)
        {
            ThrowIfCleanupPending(false, name);
            if (_wfHosts.TryGetValue(name, out var disposedHost) && disposedHost.IsDisposed)
                DeleteCTP(false, name);
            if (!IsSessionCurrent(generation))
                return null;
            var request = ctpsWF.ContainsKey(name) ? null : _lifetime.BeginCreation(false, name);
            if (request != null)
            {
                try
                {
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        if (!IsCreationCurrent(request))
                            return;
                        SelfControl candidateHost = null;
                        CustomTaskPane candidatePane = null;
                        var published = false;
                        try
                        {
                            var excelApp = AppServices.App;
                            candidateHost = new SelfControl();
                            var ownedHost = candidateHost;
                            ownedHost.Disposed += (_, _) => OnWinFormsHostDisposed(name, ownedHost);
                            var listBoxSheet = new ListBox();

                            var contextMenu = new ContextMenuStrip();
                            var hideItem = new ToolStripMenuItem("隐藏");
                            var showItem = new ToolStripMenuItem("显示");
                            contextMenu.Items.AddRange(new ToolStripItem[] { hideItem, showItem });
                            listBoxSheet.ContextMenuStrip = contextMenu;

                            foreach (Worksheet worksheet in excelApp.ActiveWorkbook.Sheets)
                                listBoxSheet.Items.Add(worksheet.Name);

                            listBoxSheet.SelectedIndexChanged += (sender, _) =>
                            {
                                if (sender is ListBox listBox)
                                {
                                    var sheetName =
                                        listBox.SelectedItem.ToString()
                                        ?? throw new ArgumentNullException(nameof(excelApp));
                                    if (excelApp.Sheets[sheetName] is Worksheet sheet)
                                        sheet.Activate();
                                }
                            };

                            hideItem.Click += (_, _) =>
                            {
                                var sheetName =
                                    listBoxSheet.SelectedItem.ToString()
                                    ?? throw new ArgumentNullException(nameof(excelApp));
                                if (excelApp.Sheets[sheetName] is Worksheet sheet)
                                    sheet.Visible = XlSheetVisibility.xlSheetHidden;
                            };
                            showItem.Click += (_, _) =>
                            {
                                var sheetName =
                                    listBoxSheet.SelectedItem.ToString()
                                    ?? throw new ArgumentNullException(nameof(excelApp));
                                if (excelApp.Sheets[sheetName] is Worksheet sheet)
                                    sheet.Visible = XlSheetVisibility.xlSheetVisible;
                            };

                            listBoxSheet.ItemHeight = 20;
                            listBoxSheet.DrawMode = DrawMode.OwnerDrawFixed;
                            listBoxSheet.DrawItem += (_, e) =>
                            {
                                e.DrawBackground();
                                var sheetName = listBoxSheet.Items[e.Index].ToString();
                                var sheet = excelApp.Sheets[sheetName] as Worksheet;
                                var isHidden =
                                    sheet is { Visible: XlSheetVisibility.xlSheetHidden };
                                if (e.Font is not null)
                                {
                                    // ReSharper disable once PossibleLossOfFraction
                                    float verticalOffset = (e.Bounds.Height - e.Font.Height) / 2;
                                    var font = isHidden
                                        ? new Font(e.Font, FontStyle.Italic)
                                        : e.Font;
                                    Brush brush = new SolidBrush(e.ForeColor);
                                    e.Graphics.DrawString(
                                        sheetName,
                                        font,
                                        brush,
                                        new RectangleF(
                                            e.Bounds.X,
                                            e.Bounds.Y + verticalOffset,
                                            e.Bounds.Width,
                                            e.Bounds.Height
                                        ),
                                        StringFormat.GenericDefault
                                    );
                                }

                                e.DrawFocusRectangle();
                            };
                            candidateHost.Controls.Add(listBoxSheet);
                            ctpWF = candidatePane = CustomTaskPaneFactory.CreateCustomTaskPane(
                                candidateHost,
                                name
                            );
                            if (!IsCreationCurrent(request) || candidateHost.IsDisposed)
                                return;
                            if (
                                !ConfigureCandidate(
                                    ctpWF,
                                    candidateHost,
                                    width,
                                    dockPosition,
                                    request
                                )
                            )
                                return;
                            listBoxSheet.Dock = DockStyle.Fill;
                            if (!IsCreationCurrent(request) || candidateHost.IsDisposed)
                                return;
                            lock (_ctpLock)
                            {
                                ctpsWF[name] = ctpWF;
                                _wfHosts[name] = candidateHost;
                                published = true;
                            }
                        }
                        catch (Exception ex)
                        {
                            PluginLog.Write($"[CTP] create {name} failed: {ex.Message}");
                        }
                        finally
                        {
                            _lifetime.Complete(request);
                            if (!published)
                                DisposeCandidate(candidatePane, candidateHost, false, name);
                        }
                    });
                }
                catch
                {
                    _lifetime.Complete(request);
                    throw;
                }
            }
            else if (ctpsWF.TryGetValue(name, out ctpWF))
            {
                ctpWF.Visible = true;
            }
            return null;
        }

        NumDesCtpLifetimeState.Creation wpfRequest = null;
        SelfControl wpfCandidateHost = null;
        CustomTaskPane wpfCandidatePane = null;
        var wpfPublished = false;
        var contentAdopted = false;
        Exception adoptionFailure = null;
        try
        {
            ThrowIfCleanupPending(true, name);
            if (_wpfHosts.TryGetValue(name, out var disposedHost) && disposedHost.IsDisposed)
                DeleteCTP(true, name);
            if (!IsSessionCurrent(generation))
                return null;
            if (!ctpsWPF.TryGetValue(name, out ctpWPF))
            {
                wpfRequest = _lifetime.BeginCreation(true, name);
                if (wpfRequest == null)
                    return null;
                PluginLog.Verbose($"[ShowCTP] new host, name={name}");
                // 先断开该 name 旧宿主里的 ElementHost，防止 WPF 逻辑父元素残留
                if (_wpfHosts.Remove(name, out var oldHost))
                    DisposeWpfHost(oldHost, controlWPF);

                var host = wpfCandidateHost = new SelfControl();
                host.Disposed += (_, _) => OnWpfHostDisposed(name, host);

                PluginLog.Verbose($"[ShowCTP] new ElementHost, Child={controlWPF.GetType().Name}");
                var elementHost = new ElementHost { Dock = DockStyle.Fill, Tag = eleTag };
                host.Controls.Add(elementHost);
                if (
                    !TryAdoptWpfContent(
                        host,
                        elementHost,
                        controlWPF,
                        () => IsCreationCurrent(wpfRequest),
                        ref contentAdopted
                    )
                )
                    return null;
                contentAdopted = true;
                PluginLog.Verbose($"[ShowCTP] CreateCustomTaskPane");
                ctpWPF = wpfCandidatePane = CustomTaskPaneFactory.CreateCustomTaskPane(host, name);
                if (!IsCreationCurrent(wpfRequest) || host.IsDisposed)
                    return null;
                PluginLog.Verbose($"[ShowCTP] CTP created, setting DockPosition");
                if (!ConfigureCandidate(ctpWPF, host, width, dockPosition, wpfRequest))
                    return null;
                if (!IsCreationCurrent(wpfRequest) || host.IsDisposed)
                    return null;
                _wpfHosts[name] = host;
                ctpsWPF[name] = ctpWPF;
                wpfPublished = true;
                PluginLog.Verbose($"[ShowCTP] done, visible={ctpWPF.Visible}");
            }
            else
            {
                PluginLog.Verbose($"[ShowCTP] reuse existing CTP, eleTag={eleTag}");
                // 用该 name 自己的宿主查找 ElementHost，不影响其他 CTP
                if (_wpfHosts.TryGetValue(name, out var host))
                {
                    if (_contentRollbacks.ContainsKey(host))
                        throw new InvalidOperationException(
                            "CTP content rollback is pending; retry DeleteCTP first."
                        );
                    ElementHost elementHost = null;
                    foreach (Control control in host.Controls)
                    {
                        if (control is ElementHost h && (string)h.Tag == eleTag)
                        {
                            elementHost = h;
                            break;
                        }
                    }
                    if (elementHost == null)
                        throw new InvalidOperationException(
                            $"CTP element tag was not found: {eleTag}"
                        );
                    if (!ReferenceEquals(elementHost.Child, controlWPF))
                    {
                        if (
                            !TryAdoptWpfContent(
                                host,
                                elementHost,
                                controlWPF,
                                () => IsCurrentWpfPane(name, ctpWPF, generation),
                                ref contentAdopted
                            )
                        )
                            return null;
                        contentAdopted = true;
                    }
                    else
                        contentAdopted = true;
                }
                else
                    throw new InvalidOperationException($"CTP host was not found: {name}");
                if (!IsCurrentWpfPane(name, ctpWPF, generation))
                    return null;
                ctpWPF.Visible = true;
                if (!IsCurrentWpfPane(name, ctpWPF, generation))
                    return null;
                PluginLog.Verbose($"[ShowCTP] reuse done, visible={ctpWPF.Visible}");
            }
        }
        catch (Exception ex)
        {
            adoptionFailure = ex;
            PluginLog.Write($"[ShowCTP] 异常: {ex.GetType().Name}: {ex.Message}\n{ex.StackTrace}");
            if (!ctpsWPF.ContainsKey(name) && _wpfHosts.Remove(name, out var failedHost))
                DisposeWpfHost(failedHost);
            throw;
        }
        finally
        {
            _lifetime.Complete(wpfRequest);
            try
            {
                if (!wpfPublished)
                    DisposeCandidate(wpfCandidatePane, wpfCandidateHost, true, name);
            }
            catch (Exception cleanupFailure) when (adoptionFailure != null)
            {
                throw new AggregateException(
                    "CTP adoption and candidate cleanup failed.",
                    adoptionFailure,
                    cleanupFailure
                );
            }
            finally
            {
                if (!contentAdopted && controlWPF != null)
                    DestroyUnadoptedContent(controlWPF);
            }
        }
        return controlWPF;
    }

    public static void DisposeAll()
    {
        if (_clearingPanels)
            return;
        _clearingPanels = true;
        var failures = new List<Exception>();

        try
        {
            lock (_ctpLock)
            {
                _lifetime.Invalidate();
                CancelCloseChecks();
            }
            var names = ctpsWPF
                .Keys.Select(name => (Wpf: true, Name: name))
                .Concat(ctpsWF.Keys.Select(name => (Wpf: false, Name: name)))
                .Concat(_pendingCleanup.Select(owner => (owner.Wpf, owner.Name)))
                .Distinct()
                .ToArray();
            foreach (var key in names)
                Attempt(() => DeleteCTP(key.Wpf, key.Name));
        }
        finally
        {
            _clearingPanels = false;
        }
        if (failures.Count != 0)
            throw new AggregateException(
                "CTP cleanup is incomplete; owned failures retained for retry.",
                failures
            );
        return;

        void Attempt(System.Action cleanup)
        {
            try
            {
                cleanup();
            }
            catch (Exception ex)
            {
                failures.Add(ex);
            }
        }
    }

    public static bool TryGetCTP(string name, out CustomTaskPane pane)
    {
        if (
            ctpsWPF.TryGetValue(name, out pane)
            && _wpfHosts.TryGetValue(name, out var host)
            && !host.IsDisposed
        )
            return true;
        pane = null;
        return false;
    }

    public static void DeleteCTP(bool isWPF, string name)
    {
        CustomTaskPane pane;
        SelfControl host;
        List<NumDesCtpCleanupOwner<CustomTaskPane, SelfControl>> owners;
        lock (_ctpLock)
        {
            _lifetime.CancelCreation(isWPF, name);
            (isWPF ? ctpsWPF : ctpsWF).Remove(name, out pane);
            (isWPF ? _wpfHosts : _wfHosts).Remove(name, out host);
            owners = _pendingCleanup
                .Where(owner => owner.Wpf == isWPF && owner.Name == name)
                .ToList();
            if (pane != null || host != null)
            {
                var owner = new NumDesCtpCleanupOwner<CustomTaskPane, SelfControl>(
                    isWPF,
                    name,
                    pane,
                    host
                );
                _pendingCleanup.Add(owner);
                owners.Add(owner);
            }
        }
        CancelCloseCheck(pane);
        var failures = new List<Exception>();
        foreach (var owner in owners)
            try
            {
                RetryCleanup(owner);
            }
            catch (Exception ex)
            {
                failures.Add(ex);
            }
        if (failures.Count != 0)
            throw new AggregateException(
                "CTP named cleanup is incomplete; retry retained.",
                failures
            );
    }
}

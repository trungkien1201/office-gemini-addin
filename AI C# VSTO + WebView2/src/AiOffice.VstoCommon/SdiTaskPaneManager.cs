#nullable enable
using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using AiOffice.Core.Bridge;
using AiOffice.Core.Host;

namespace AiOffice.VstoCommon
{
    /// <summary>
    /// Strongly typed handle over a host CustomTaskPane so callers never use C# dynamic binding
    /// against VSTO's internal CustomTaskPaneImpl class (which throws RuntimeBinderException).
    /// </summary>
    public interface ITaskPaneHandle
    {
        bool Visible { get; set; }
        int Width { get; set; }
        object? Window { get; }
        object RawPane { get; }
    }

    /// <summary>
    /// Delegate-backed ITaskPaneHandle implementation requiring no VSTO assembly reference in VstoCommon.
    /// </summary>
    public sealed class DelegateTaskPaneHandle : ITaskPaneHandle
    {
        private readonly Func<bool> _getVisible;
        private readonly Action<bool> _setVisible;
        private readonly Func<int> _getWidth;
        private readonly Action<int> _setWidth;
        private readonly Func<object?> _getWindow;

        public DelegateTaskPaneHandle(
            object rawPane,
            Func<bool> getVisible,
            Action<bool> setVisible,
            Func<int> getWidth,
            Action<int> setWidth,
            Func<object?> getWindow)
        {
            RawPane = rawPane ?? throw new ArgumentNullException(nameof(rawPane));
            _getVisible = getVisible ?? throw new ArgumentNullException(nameof(getVisible));
            _setVisible = setVisible ?? throw new ArgumentNullException(nameof(setVisible));
            _getWidth = getWidth ?? throw new ArgumentNullException(nameof(getWidth));
            _setWidth = setWidth ?? throw new ArgumentNullException(nameof(setWidth));
            _getWindow = getWindow ?? throw new ArgumentNullException(nameof(getWindow));
        }

        public object RawPane { get; }

        public bool Visible
        {
            get => _getVisible();
            set => _setVisible(value);
        }

        public int Width
        {
            get => _getWidth();
            set => _setWidth(value);
        }

        public object? Window => _getWindow();
    }

    /// <summary>
    /// Manages per-window CustomTaskPane + WebView2 TaskPaneHostControl instances across
    /// Microsoft Word and Excel SDI multi-window sessions (newly opened files, Read-Only files,
    /// Protected View transitions, and closing old document windows).
    /// </summary>
    public sealed class SdiTaskPaneManager : IDisposable
    {
        private sealed class PaneEntry
        {
            public long WindowKey { get; set; }
            public ITaskPaneHandle Pane { get; set; } = null!;
            public TaskPaneHostControl Control { get; set; } = null!;
            public Action<string, object>? EventForwarder { get; set; }
        }

        private readonly string _hostName;
        private readonly string _paneTitle;
        private readonly int _paneWidth;
        private readonly WebViewBridgeDispatcher _dispatcher;
        private readonly Func<object?> _getActiveWindow;
        private readonly Func<TaskPaneHostControl, object?, ITaskPaneHandle?> _addPane;
        private readonly Action<ITaskPaneHandle> _removePane;
        private readonly Func<object, long>? _getWindowKey;
        private readonly object _entriesSync = new object();
        private readonly List<PaneEntry> _entries = new List<PaneEntry>();
        private bool _desiredVisibility = true;
        private bool _disposed;

        public SdiTaskPaneManager(
            string hostName,
            string paneTitle,
            WebViewBridgeDispatcher dispatcher,
            Func<object?> getActiveWindow,
            Func<TaskPaneHostControl, object?, ITaskPaneHandle?> addPane,
            Action<ITaskPaneHandle> removePane,
            int paneWidth = 430,
            Func<object, long>? getWindowKey = null)
        {
            _hostName = string.IsNullOrWhiteSpace(hostName) ? "Word" : hostName.Trim();
            _paneTitle = string.IsNullOrWhiteSpace(paneTitle) ? $"Gemini AI Assistant — {_hostName}" : paneTitle;
            _dispatcher = dispatcher ?? throw new ArgumentNullException(nameof(dispatcher));
            _getActiveWindow = getActiveWindow ?? throw new ArgumentNullException(nameof(getActiveWindow));
            _addPane = addPane ?? throw new ArgumentNullException(nameof(addPane));
            _removePane = removePane ?? throw new ArgumentNullException(nameof(removePane));
            _paneWidth = paneWidth > 200 ? paneWidth : 430;
            _getWindowKey = getWindowKey;
        }

        public bool DesiredVisibility => _desiredVisibility;

        public Task EnsurePaneForWindowAsync(object? window, bool autoShowIfNew, bool forceShow = false)
        {
            if (_disposed) return Task.CompletedTask;
            PruneDeadPanes();

            var targetWindow = window ?? SafeGetActiveWindow();
            if (targetWindow == null)
            {
                // Startup in Protected View or zero open documents: no normal Window exists yet.
                return Task.CompletedTask;
            }

            var winKey = ResolveWindowKey(targetWindow);
            if (winKey == 0) return Task.CompletedTask;

            PaneEntry? existing;
            lock (_entriesSync)
            {
                existing = FindEntryLocked(winKey);
            }

            if (existing != null)
            {
                if (IsPaneAlive(existing))
                {
                    if (forceShow)
                    {
                        SetPaneVisibleSafe(existing.Pane, true);
                        _desiredVisibility = true;
                    }
                    if (autoShowIfNew || forceShow || GetPaneVisibleSafe(existing.Pane))
                    {
                        return existing.Control.InitializeAsync(_dispatcher, _hostName);
                    }
                    return Task.CompletedTask;
                }

                RemoveEntry(existing);
            }

            return CreateAndInitializePaneAsync(targetWindow, winKey, autoShowIfNew || forceShow);
        }

        public Task EnsureActiveWindowPaneAsync(bool respectDesiredVisibility = true)
        {
            var win = SafeGetActiveWindow();
            return EnsurePaneForWindowAsync(win, respectDesiredVisibility ? _desiredVisibility : true, forceShow: false);
        }

        public async Task ToggleActiveWindowAsync(Func<bool>? hasProtectedViewWindow = null)
        {
            if (_disposed) return;
            PruneDeadPanes();

            var activeWin = SafeGetActiveWindow();
            if (activeWin == null)
            {
                if (hasProtectedViewWindow != null && hasProtectedViewWindow())
                {
                    MessageBox.Show(
                        "Tài liệu này đang mở ở chế độ Protected View (Chế độ xem an toàn của Office).\r\n\r\n" +
                        "Hãy bấm nút 'Enable Editing' (Cho phép chỉnh sửa) ở thanh màu vàng phía trên rồi bấm lại 'Mở Trợ lý AI'.",
                        _paneTitle,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show(
                        "Chưa phát hiện cửa sổ tài liệu đang hoạt động để gắn Trợ lý AI. Hãy mở hoặc tạo mới một tài liệu rồi thử lại.",
                        _paneTitle,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
                return;
            }

            var winKey = ResolveWindowKey(activeWin);
            PaneEntry? existing;
            lock (_entriesSync)
            {
                existing = FindEntryLocked(winKey);
            }

            if (existing != null && IsPaneAlive(existing))
            {
                var nextVisible = !GetPaneVisibleSafe(existing.Pane);
                SetPaneVisibleSafe(existing.Pane, nextVisible);
                _desiredVisibility = nextVisible;
                if (nextVisible)
                {
                    await existing.Control.InitializeAsync(_dispatcher, _hostName);
                }
                return;
            }

            if (existing != null)
            {
                RemoveEntry(existing);
            }

            _desiredVisibility = true;
            await CreateAndInitializePaneAsync(activeWin, winKey, makeVisible: true);
        }

        public async Task EnsureActiveVisibleAndPostEventAsync(string eventName, object payload)
        {
            var activeWin = SafeGetActiveWindow();
            var winKey = ResolveWindowKey(activeWin);
            await EnsurePaneForWindowAsync(activeWin, autoShowIfNew: true, forceShow: true);

            if (winKey == 0 && activeWin != null)
            {
                winKey = ResolveWindowKey(activeWin);
            }
            PostEventToWindowKey(winKey, eventName, payload);
        }

        public void OpenTeacherWorkspace()
        {
            PruneDeadPanes();
            var activeWin = SafeGetActiveWindow();
            var activeKey = activeWin != null ? ResolveWindowKey(activeWin) : 0;

            TaskPaneHostControl? targetControl = null;
            lock (_entriesSync)
            {
                if (activeKey != 0)
                {
                    var match = FindEntryLocked(activeKey);
                    if (match != null && match.Control != null && !match.Control.IsDisposed)
                    {
                        targetControl = match.Control;
                    }
                }

                if (targetControl == null)
                {
                    for (var i = _entries.Count - 1; i >= 0; i--)
                    {
                        var ctrl = _entries[i].Control;
                        if (ctrl != null && !ctrl.IsDisposed)
                        {
                            targetControl = ctrl;
                            break;
                        }
                    }
                }
            }

            targetControl?.OpenTeacherWorkspaceWindow();
        }

        public void BroadcastEventToActiveOrAll(string eventName, object payload)
        {
            PruneDeadPanes();
            List<TaskPaneHostControl> controls;
            lock (_entriesSync)
            {
                controls = new List<TaskPaneHostControl>(_entries.Count);
                for (var i = 0; i < _entries.Count; i++)
                {
                    var ctrl = _entries[i].Control;
                    if (ctrl != null && !ctrl.IsDisposed && !ctrl.Disposing)
                    {
                        controls.Add(ctrl);
                    }
                }
            }

            for (var i = 0; i < controls.Count; i++)
            {
                controls[i].PostEvent(eventName, payload);
            }
        }

        public long TryResolveWindowKey(object? window = null)
        {
            var win = window ?? SafeGetActiveWindow();
            return ResolveWindowKey(win);
        }

        public bool PostEventToWindowKey(long windowKey, string eventName, object payload)
        {
            if (_disposed || windowKey == 0 || string.IsNullOrWhiteSpace(eventName)) return false;

            TaskPaneHostControl? targetControl = null;
            lock (_entriesSync)
            {
                for (var i = _entries.Count - 1; i >= 0; i--)
                {
                    var entry = _entries[i];
                    if (entry.WindowKey == windowKey &&
                        entry.Control != null &&
                        !entry.Control.IsDisposed &&
                        !entry.Control.Disposing)
                    {
                        targetControl = entry.Control;
                        break;
                    }
                }
            }

            if (targetControl == null) return false;

            // PostEvent checks _initialized and marshals via BeginInvoke onto the UI thread without touching COM.
            targetControl.PostEvent(eventName, payload);
            return true;
        }

        public bool PostEventToWindowPane(object? targetWindow, string eventName, object payload)
        {
            if (_disposed || string.IsNullOrWhiteSpace(eventName)) return false;
            var winKey = TryResolveWindowKey(targetWindow);
            return PostEventToWindowKey(winKey, eventName, payload);
        }

        public bool PostEventToActivePane(string eventName, object payload)
        {
            return PostEventToWindowPane(null, eventName, payload);
        }

        public void PruneDeadPanes()
        {
            List<PaneEntry> snapshot;
            lock (_entriesSync)
            {
                if (_entries.Count == 0) return;
                snapshot = new List<PaneEntry>(_entries);
            }

            for (var i = snapshot.Count - 1; i >= 0; i--)
            {
                if (!IsPaneAlive(snapshot[i]))
                {
                    RemoveEntry(snapshot[i]);
                }
            }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            List<PaneEntry> snapshot;
            lock (_entriesSync)
            {
                snapshot = new List<PaneEntry>(_entries);
                _entries.Clear();
            }

            for (var i = snapshot.Count - 1; i >= 0; i--)
            {
                CleanupEntry(snapshot[i]);
            }
        }

        private async Task CreateAndInitializePaneAsync(object targetWindow, long winKey, bool makeVisible)
        {
            var control = new TaskPaneHostControl();
            ITaskPaneHandle? pane = null;
            var usedFallbackNullWindow = false;
            try
            {
                pane = _addPane(control, targetWindow);
            }
            catch (Exception primaryEx)
            {
                LogDiagnostic($"AddPane(targetWindow) failed: {primaryEx.Message}");
                try
                {
                    pane = _addPane(control, null);
                    usedFallbackNullWindow = true;
                }
                catch (Exception fallbackEx)
                {
                    LogDiagnostic($"AddPane(null) failed: {fallbackEx}");
                    control.Dispose();
                    if (makeVisible) throw;
                    return;
                }
            }

            if (pane == null)
            {
                control.Dispose();
                return;
            }

            if (usedFallbackNullWindow)
            {
                try
                {
                    var actualWin = pane.Window;
                    var actualKey = ResolveWindowKey(actualWin);
                    if (actualKey != 0)
                    {
                        winKey = actualKey;
                    }
                }
                catch
                {
                    // Keep original winKey if pane.Window is unavailable
                }
            }

            try
            {
                pane.Width = _paneWidth;
            }
            catch (Exception ex)
            {
                LogDiagnostic($"Set Pane.Width failed: {ex.Message}");
            }

            try
            {
                pane.Visible = makeVisible;
            }
            catch (Exception ex)
            {
                LogDiagnostic($"Set Pane.Visible({makeVisible}) failed: {ex}");
                if (makeVisible) throw;
            }

            var entry = new PaneEntry
            {
                WindowKey = winKey,
                Pane = pane,
                Control = control
            };

            Action<string, object> forwarder = (evName, data) =>
            {
                if (!control.IsDisposed && !control.Disposing)
                {
                    control.PostEvent(evName, data);
                }
            };
            entry.EventForwarder = forwarder;
            _dispatcher.EventBroadcast += forwarder;
            lock (_entriesSync)
            {
                _entries.Add(entry);
            }

            if (makeVisible)
            {
                await control.InitializeAsync(_dispatcher, _hostName);
            }
        }

        private PaneEntry? FindEntryLocked(long winKey)
        {
            for (var i = _entries.Count - 1; i >= 0; i--)
            {
                if (_entries[i].WindowKey == winKey)
                {
                    return _entries[i];
                }
            }
            return null;
        }

        private long ResolveWindowKey(object? window)
        {
            if (window == null) return 0;
            if (_getWindowKey != null)
            {
                try
                {
                    var key = _getWindowKey(window);
                    if (key != 0) return key;
                }
                catch
                {
                    // Fallback to COM identity
                }
            }
            return TryGetComIdentity(window).ToInt64();
        }

        private void RemoveEntry(PaneEntry entry)
        {
            bool removed;
            lock (_entriesSync)
            {
                removed = _entries.Remove(entry);
            }
            if (removed)
            {
                CleanupEntry(entry);
            }
        }

        private void CleanupEntry(PaneEntry entry)
        {
            if (entry.EventForwarder != null)
            {
                try { _dispatcher.EventBroadcast -= entry.EventForwarder; } catch { }
            }
            try { _removePane(entry.Pane); } catch { }
            try
            {
                if (!entry.Control.IsDisposed) entry.Control.Dispose();
            }
            catch { }
        }

        private object? SafeGetActiveWindow()
        {
            try { return _getActiveWindow(); } catch { return null; }
        }

        private static bool IsPaneAlive(PaneEntry entry)
        {
            if (entry.Control == null || entry.Control.IsDisposed || entry.Control.Disposing) return false;
            try
            {
                return entry.Pane.Window != null;
            }
            catch
            {
                return false;
            }
        }

        private static bool GetPaneVisibleSafe(ITaskPaneHandle pane)
        {
            try
            {
                return pane.Visible;
            }
            catch
            {
                return false;
            }
        }

        private static void SetPaneVisibleSafe(ITaskPaneHandle pane, bool visible)
        {
            try
            {
                pane.Visible = visible;
            }
            catch (Exception ex)
            {
                LogDiagnostic($"SetPaneVisibleSafe({visible}) failed: {ex.Message}");
            }
        }

        public static void LogDiagnostic(string message)
        {
            try
            {
                var logDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "OfficeGemini",
                    "logs");
                OfficeRuntimeFiles.AppendDiagnostic(logDir, message);
            }
            catch
            {
                // Best-effort diagnostics only.
            }
        }

        private static IntPtr TryGetComIdentity(object? comObj)
        {
            if (comObj == null) return IntPtr.Zero;
            if (!Marshal.IsComObject(comObj)) return new IntPtr(comObj.GetHashCode());

            var ptr = IntPtr.Zero;
            try
            {
                ptr = Marshal.GetIUnknownForObject(comObj);
                return ptr;
            }
            catch
            {
                return IntPtr.Zero;
            }
            finally
            {
                if (ptr != IntPtr.Zero)
                {
                    Marshal.Release(ptr);
                }
            }
        }
    }
}

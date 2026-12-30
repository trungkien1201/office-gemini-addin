using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using AiOffice.Core.Bridge;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace AiOffice.VstoCommon
{
    /// <summary>
    /// Reusable WinForms UserControl hosting Microsoft Edge WebView2 inside Word and Excel Task Panes.
    /// Serves local UI files from virtual host app.local without Node.js or localhost HTTP servers.
    /// </summary>
    public class TaskPaneHostControl : UserControl
    {
        private static readonly ConcurrentDictionary<string, Task<CoreWebView2Environment>> SharedEnvironments =
            new ConcurrentDictionary<string, Task<CoreWebView2Environment>>(StringComparer.OrdinalIgnoreCase);
        private static int _diskCacheClearedOnce;

        private readonly WebView2 _webView;
        private readonly Panel _fallbackPanel;
        private readonly TextBox _errorTextBox;
        private readonly int _uiThreadId;
        private readonly string _paneId = Guid.NewGuid().ToString("N");
        private readonly CancellationTokenSource _paneLifetime = new CancellationTokenSource();
        private int _disposed;
        private WebViewBridgeDispatcher? _dispatcher;
        private string _hostName = "Word";
        private string? _resolvedUiDir;
        private string _relativeEntryPage = "taskpane.html";
        private bool _initialized;
        private bool _initializing;
        private TaskCompletionSource<bool>? _initTcs;

        public TaskPaneHostControl()
        {
            _uiThreadId = Thread.CurrentThread.ManagedThreadId;
            Width = 430;
            Height = 780;
            BackColor = Color.FromArgb(15, 23, 42);

            _webView = new WebView2
            {
                Dock = DockStyle.Fill,
                DefaultBackgroundColor = Color.FromArgb(15, 23, 42)
            };

            _fallbackPanel = new Panel
            {
                Dock = DockStyle.Fill,
                Visible = false,
                Padding = new Padding(12),
                BackColor = Color.FromArgb(15, 23, 42)
            };

            _errorTextBox = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(30, 41, 59),
                ForeColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };

            _fallbackPanel.Controls.Add(_errorTextBox);
            Controls.Add(_webView);
            Controls.Add(_fallbackPanel);
        }

        public void CancelActiveAgentRuns() => _dispatcher?.CancelPaneAgentRuns(_paneId);

        public async Task InitializeAsync(
            WebViewBridgeDispatcher dispatcher,
            string hostName,
            string? uiFolderPath = null,
            string relativeEntryPage = "taskpane.html")
        {
            if (_initialized) return;
            if (_initializing && _initTcs != null)
            {
                await _initTcs.Task.ConfigureAwait(false);
                return;
            }

            _initializing = true;
            _initTcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            _dispatcher = dispatcher ?? throw new ArgumentNullException(nameof(dispatcher));
            _hostName = string.IsNullOrWhiteSpace(hostName) ? "Word" : hostName.Trim();
            _relativeEntryPage = string.IsNullOrWhiteSpace(relativeEntryPage) ? "taskpane.html" : relativeEntryPage;

            try
            {
                if (!IsHandleCreated && Thread.CurrentThread.ManagedThreadId == _uiThreadId)
                {
                    _ = Handle;
                }

                var resolvedUiDir = ResolveUiFolderPath(uiFolderPath);
                _resolvedUiDir = resolvedUiDir;
                var userDataDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "OfficeGemini",
                    "WebView2Cache",
                    _hostName);
                Directory.CreateDirectory(userDataDir);

                var env = await GetOrCreateSharedEnvironmentAsync(userDataDir).ConfigureAwait(false);
                await WaitForHandleCreatedAsync().ConfigureAwait(false);

                await InvokeOnUiThreadAsync(async () =>
                {
                    if (IsDisposed || Disposing) return;
                    if (SynchronizationContext.Current == null)
                    {
                        SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
                    }
                    await _webView.EnsureCoreWebView2Async(env);
                    if (Interlocked.Exchange(ref _diskCacheClearedOnce, 1) == 0)
                    {
                        try
                        {
                            if (_webView.CoreWebView2?.Profile != null)
                            {
                                await _webView.CoreWebView2.Profile.ClearBrowsingDataAsync(CoreWebView2BrowsingDataKinds.DiskCache);
                            }
                        }
                        catch
                        {
                            // Best-effort cache flush; fallback query string below still busts cached UI bundles.
                        }
                    }
                    await InvokeOnUiThreadAsync(() =>
                    {
                        ConfigureAndNavigateCoreWebView2(resolvedUiDir, _relativeEntryPage);
                        return Task.CompletedTask;
                    });
                });
                _initTcs.TrySetResult(true);
            }
            catch (Exception ex)
            {
                ShowFallbackError($"Không khởi tạo được WebView2 UI cho {hostName}:\r\n{ex}");
                _initTcs.TrySetResult(false);
            }
            finally
            {
                _initializing = false;
            }
        }

        private static async Task<CoreWebView2Environment> GetOrCreateSharedEnvironmentAsync(string userDataDir)
        {
            var envTask = SharedEnvironments.GetOrAdd(
                userDataDir,
                dir => CoreWebView2Environment.CreateAsync(null, dir));
            try
            {
                return await envTask.ConfigureAwait(false);
            }
            catch
            {
                SharedEnvironments.TryRemove(userDataDir, out _);
                throw;
            }
        }

        private Task WaitForHandleCreatedAsync()
        {
            if (IsHandleCreated || IsDisposed || Disposing) return Task.CompletedTask;

            var tcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            EventHandler? handler = null;
            handler = (_, _) =>
            {
                HandleCreated -= handler;
                tcs.TrySetResult(true);
            };
            HandleCreated += handler;

            if (IsHandleCreated || IsDisposed || Disposing)
            {
                HandleCreated -= handler;
                tcs.TrySetResult(true);
            }
            return tcs.Task;
        }

        private void ConfigureAndNavigateCoreWebView2(string resolvedUiDir, string relativeEntryPage)
        {
            if (IsDisposed || Disposing || _webView.CoreWebView2 == null) return;

            _webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = true;
            _webView.CoreWebView2.Settings.AreDevToolsEnabled = false;
            _webView.CoreWebView2.Settings.IsStatusBarEnabled = false;
            _webView.CoreWebView2.Settings.IsScriptEnabled = true;

            _webView.CoreWebView2.SetVirtualHostNameToFolderMapping(
                "app.local",
                resolvedUiDir,
                CoreWebView2HostResourceAccessKind.Deny);

            _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;
            _webView.CoreWebView2.NavigationStarting += OnNavigationStarting;
            _webView.CoreWebView2.FrameNavigationStarting += OnFrameNavigationStarting;
            _webView.CoreWebView2.NewWindowRequested += OnNewWindowRequested;

            var entry = string.IsNullOrWhiteSpace(relativeEntryPage) ? "taskpane.html" : relativeEntryPage.TrimStart('/');
            var sep = entry.IndexOf('?') >= 0 ? "&" : "?";
            var uiVersion = ResolveUiVersionStamp(resolvedUiDir);
            _webView.CoreWebView2.Navigate($"https://app.local/{entry}{sep}host={Uri.EscapeDataString(_hostName)}&v={uiVersion}");
            _initialized = true;
        }

        private static string ResolveUiVersionStamp(string resolvedUiDir)
        {
            try
            {
                long maxTicks = 0;
                foreach (var name in new[] { "taskpane.html", "taskpane.js", "taskpane.css" })
                {
                    var full = Path.Combine(resolvedUiDir, name);
                    if (File.Exists(full))
                    {
                        var t = File.GetLastWriteTimeUtc(full).Ticks;
                        if (t > maxTicks) maxTicks = t;
                    }
                }
                return maxTicks > 0 ? maxTicks.ToString(System.Globalization.CultureInfo.InvariantCulture) : "1";
            }
            catch
            {
                return DateTime.UtcNow.Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture);
            }
        }

        private void OnNavigationStarting(object? sender, CoreWebView2NavigationStartingEventArgs e)
        {
            HandleDownloadIntercept(e.Uri, () => e.Cancel = true);
            if (!IsPaneEntry(e.Uri)) e.Cancel = true;
        }

        private bool IsPaneEntry(string? source) => OfficePaneBoundary.IsInternalPage(source) &&
            new Uri(source!).AbsolutePath == "/" + _relativeEntryPage.TrimStart('/').Split('?')[0];

        private void OnFrameNavigationStarting(object? sender, CoreWebView2NavigationStartingEventArgs e)
        {
            HandleDownloadIntercept(e.Uri, () => e.Cancel = true);
            if (!OfficePaneBoundary.IsInternalPage(e.Uri) && !OfficePaneBoundary.IsLocalPreview(e.Uri)) e.Cancel = true;
        }

        private static void OnNewWindowRequested(object? sender, CoreWebView2NewWindowRequestedEventArgs e) =>
            e.Handled = true;

        private void HandleDownloadIntercept(string? uri, Action cancelNavigation)
        {
            if (string.IsNullOrWhiteSpace(uri)) return;
            if (uri!.StartsWith("https://app.local/api/teacher/", StringComparison.OrdinalIgnoreCase) &&
                uri.IndexOf("/download", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                cancelNavigation();
                var relPath = uri.Substring("https://app.local".Length);
                var script = $@"(function() {{
                    var f = document.getElementById('teacher-frame');
                    if (f && f.contentWindow && typeof f.contentWindow.__vstoTriggerDownload === 'function') {{
                        f.contentWindow.__vstoTriggerDownload({JsonSerializer.Serialize(relPath)});
                    }} else if (typeof window.__vstoTriggerDownload === 'function') {{
                        window.__vstoTriggerDownload({JsonSerializer.Serialize(relPath)});
                    }}
                }})();";
                if (!IsDisposed && _webView.CoreWebView2 != null)
                {
                    _ = _webView.CoreWebView2.ExecuteScriptAsync(script);
                }
            }
        }

        public void OpenTeacherWorkspaceWindow()
        {
            if (_dispatcher == null || IsDisposed) return;
            void ShowWindow()
            {
                var form = new Form
                {
                    Text = "Soạn Giáo Án AI — Word / WebView2 Workspace",
                    Width = 1280,
                    Height = 860,
                    StartPosition = FormStartPosition.CenterScreen
                };
                var pane = new TaskPaneHostControl { Dock = DockStyle.Fill };
                form.Controls.Add(pane);
                Action<string, object> forwardEvent = (name, data) => pane.PostEvent(name, data);
                _dispatcher.EventBroadcast += forwardEvent;
                form.FormClosed += (_, _) => _dispatcher.EventBroadcast -= forwardEvent;
                form.Shown += async (_, _) => await pane.InitializeAsync(_dispatcher, _hostName, _resolvedUiDir, "teacher/index.html?v=3.0");
                form.Show();
            }

            if (InvokeRequired) BeginInvoke((Action)ShowWindow);
            else ShowWindow();
        }

        private static readonly JsonSerializerOptions CamelCaseJson = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase
        };

        public void PostEvent(string eventName, object payload)
        {
            if (!_initialized || IsDisposed || Disposing) return;

            var envelope = JsonSerializer.Serialize(new
            {
                type = "event",
                @event = eventName,
                data = payload
            }, CamelCaseJson);

            PostWebMessageSafe(envelope);
        }

        private void PostWebMessageSafe(string json)
        {
            RunOnUiThread(() =>
            {
                if (!IsDisposed && !Disposing && _webView.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.PostWebMessageAsJson(json);
                }
            });
        }

        private void RunOnUiThread(Action action)
        {
            if (action == null || IsDisposed || Disposing) return;
            if (Thread.CurrentThread.ManagedThreadId == _uiThreadId && !InvokeRequired)
            {
                action();
                return;
            }

            try
            {
                if (IsHandleCreated && !IsDisposed && !Disposing)
                {
                    BeginInvoke((Action)(() =>
                    {
                        if (!IsDisposed && !Disposing)
                        {
                            action();
                        }
                    }));
                }
            }
            catch (ObjectDisposedException) { }
            catch (InvalidOperationException) { }
        }

        private Task InvokeOnUiThreadAsync(Func<Task> func)
        {
            if (IsDisposed || Disposing) return Task.CompletedTask;
            if (Thread.CurrentThread.ManagedThreadId == _uiThreadId && !InvokeRequired)
            {
                return func();
            }

            var tcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            try
            {
                if (!IsHandleCreated || IsDisposed || Disposing)
                {
                    tcs.TrySetResult(false);
                    return tcs.Task;
                }

                BeginInvoke((Action)(async () =>
                {
                    if (IsDisposed || Disposing)
                    {
                        tcs.TrySetResult(false);
                        return;
                    }
                    try
                    {
                        await func();
                        tcs.TrySetResult(true);
                    }
                    catch (Exception ex)
                    {
                        tcs.TrySetException(ex);
                    }
                }));
            }
            catch (Exception ex)
            {
                tcs.TrySetException(ex);
            }

            return tcs.Task;
        }

        public static string ResolveUiFolderPath(string? preferredPath = null)
        {
            var candidates = new List<string?>();

            // Prefer CodeBase paths first (they point to the original bin\ folder instead of VSTO dl3 shadow copy)
            try { candidates.Add(GetCodeBaseDir(Assembly.GetCallingAssembly())); } catch { }
            try { candidates.Add(GetCodeBaseDir(typeof(TaskPaneHostControl).Assembly)); } catch { }

            try
            {
                foreach (var asm in AppDomain.CurrentDomain.GetAssemblies())
                {
                    var fullName = asm.FullName ?? string.Empty;
                    if (fullName.StartsWith("AiOffice.", StringComparison.OrdinalIgnoreCase))
                    {
                        candidates.Add(GetCodeBaseDir(asm));
                    }
                }
            }
            catch
            {
                // Best-effort assembly scan
            }

            candidates.Add(AppDomain.CurrentDomain.SetupInformation.ApplicationBase);
            candidates.Add(AppDomain.CurrentDomain.BaseDirectory);
            try { candidates.Add(Path.GetDirectoryName(typeof(TaskPaneHostControl).Assembly.Location)); } catch { }

            return UiAssetLocator.ResolveUiFolderPath(preferredPath, candidates);
        }

        private static string? GetCodeBaseDir(Assembly asm)
        {
            return UiAssetLocator.TryGetDirectoryFromCodeBase(asm.CodeBase);
        }

        private async void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            if (_dispatcher == null || !IsPaneEntry(e.Source)) return;
            try
            {
                var raw = e.WebMessageAsJson;
                var responseJson = await _dispatcher.DispatchPaneJsonAsync(raw, _paneId, evt =>
                    PostWebMessageSafe(JsonSerializer.Serialize(new
                    {
                        type = "event", paneId = evt.PaneId, runId = evt.RunId, @event = evt.Event, data = evt.Data
                    }, CamelCaseJson)), _paneLifetime.Token).ConfigureAwait(false);
                PostWebMessageSafe(responseJson);
            }
            catch (Exception ex)
            {
                var errJson = JsonSerializer.Serialize(new
                {
                    id = string.Empty,
                    ok = false,
                    statusCode = 500,
                    error = ex.Message
                });
                PostWebMessageSafe(errJson);
            }
        }

        private void ShowFallbackError(string text)
        {
            RunOnUiThread(() =>
            {
                _webView.Visible = false;
                _errorTextBox.Text = text;
                _fallbackPanel.Visible = true;
            });
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && Interlocked.Exchange(ref _disposed, 1) == 0)
            {
                _dispatcher?.ReleasePane(_paneId);
                _paneLifetime.Cancel();
                if (_webView.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.WebMessageReceived -= OnWebMessageReceived;
                    _webView.CoreWebView2.NavigationStarting -= OnNavigationStarting;
                    _webView.CoreWebView2.FrameNavigationStarting -= OnFrameNavigationStarting;
                    _webView.CoreWebView2.NewWindowRequested -= OnNewWindowRequested;
                }
                _webView.Dispose();
                _paneLifetime.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}

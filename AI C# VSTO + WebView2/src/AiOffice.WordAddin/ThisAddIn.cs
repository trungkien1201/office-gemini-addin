using System;
using System.Windows.Forms;
using AiOffice.Core.Bridge;
using AiOffice.Core.Config;
using AiOffice.Core.Gateway;
using AiOffice.VstoCommon;
using Microsoft.Office.Tools;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace AiOffice.WordAddin
{
    public partial class ThisAddIn
    {
        private SdiTaskPaneManager _taskPaneManager;
        private StaThreadInvoker _staInvoker;
        private WordComExecutor _wordExecutor;
        private SharedConfigService _configService;
        private AiGatewayClient _gatewayClient;
        private WebViewBridgeDispatcher _bridgeDispatcher;
        private OpenOfficeDocumentPipe _openDocuments;
        private RibbonWord _ribbon;
        private Exception _startupError;

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            _ribbon = new RibbonWord(
                togglePane: ToggleTaskPane,
                quickScan: QuickScanToPane,
                quickFormat: QuickStandardFormatWord);
            return _ribbon;
        }

        private async void ThisAddIn_Startup(object sender, EventArgs e)
        {
            try
            {
                AiOffice.Core.Host.OfficeRuntimeFiles.CleanExpired();
                _configService = new SharedConfigService();
                _gatewayClient = new AiGatewayClient();
                _staInvoker = StaThreadInvoker.CreatePersistent();
                _wordExecutor = new WordComExecutor(Application, _staInvoker);

                _bridgeDispatcher = new WebViewBridgeDispatcher(
                    _configService,
                    _gatewayClient,
                    _wordExecutor,
                    wordAdapter: _wordExecutor,
                    excelAdapter: null,
                    eventPublisher: null,
                    openExternalUrl: null,
                    teacherHandler: null,
                    openTeacherWindow: () => _taskPaneManager?.OpenTeacherWorkspace());

                _bridgeDispatcher.RenderAttachmentPdfPage = WindowsPdfPreview.RenderAttachmentPageAsync;
                _bridgeDispatcher.RenderSmartPreviewPage = WindowsPdfPreview.RenderSmartPageAsync;
                _bridgeDispatcher.ShowSmartPreviewWindow = _wordExecutor.ShowSmartPreviewWindowAsync;
                try
                {
                    _openDocuments = new OpenOfficeDocumentPipe("word",
                        _wordExecutor.ListOpenDocumentsAsync, _wordExecutor.ReadOpenDocumentAsync);
                    _bridgeDispatcher.OpenOfficeDocuments = _openDocuments;
                }
                catch (Exception ex)
                {
                    SdiTaskPaneManager.LogDiagnostic("Word open document connection unavailable: " + ex.GetType().Name);
                }

                _taskPaneManager = new SdiTaskPaneManager(
                    hostName: "Word",
                    paneTitle: "Gemini AI Assistant — Word",
                    dispatcher: _bridgeDispatcher,
                    getActiveWindow: () => Application.Documents.Count > 0 ? Application.ActiveWindow : null,
                    addPane: (ctrl, win) =>
                    {
                        var pane = win != null
                            ? CustomTaskPanes.Add(ctrl, "Gemini AI Assistant — Word", win)
                            : CustomTaskPanes.Add(ctrl, "Gemini AI Assistant — Word");
                        pane.VisibleChanged += (_, _) => { if (!pane.Visible) ctrl.CancelActiveAgentRuns(); };
                        return WrapTaskPane(pane);
                    },
                    removePane: p =>
                    {
                        if (p?.RawPane is CustomTaskPane ctp) CustomTaskPanes.Remove(ctp);
                    },
                    paneWidth: 430,
                    getWindowKey: w => w is Word.Window ww ? ww.Hwnd : 0L);

                Application.WindowActivate += OnWordWindowActivate;
                Application.DocumentOpen += OnWordDocumentOpen;
                ((Word.ApplicationEvents4_Event)Application).NewDocument += OnWordNewDocument;
                Application.DocumentChange += OnWordDocumentChange;
                Application.ProtectedViewWindowDeactivate += OnWordProtectedViewDeactivate;
            }
            catch (Exception ex)
            {
                _startupError = ex;
                SdiTaskPaneManager.LogDiagnostic($"Word ThisAddIn_Startup failed: {ex}");
                return;
            }

            try
            {
                await EnsurePaneAndNotifyDocumentChangedAsync();
            }
            catch (Exception ex)
            {
                SdiTaskPaneManager.LogDiagnostic($"Word Initial EnsureActiveWindowPaneAsync failed: {ex.Message}");
            }
        }

        private static ITaskPaneHandle WrapTaskPane(CustomTaskPane pane)
        {
            return new DelegateTaskPaneHandle(
                rawPane: pane,
                getVisible: () => pane.Visible,
                setVisible: value => pane.Visible = value,
                getWidth: () => pane.Width,
                setWidth: value => pane.Width = value,
                getWindow: () => pane.Window);
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            try
            {
                Application.WindowActivate -= OnWordWindowActivate;
                Application.DocumentOpen -= OnWordDocumentOpen;
                ((Word.ApplicationEvents4_Event)Application).NewDocument -= OnWordNewDocument;
                Application.DocumentChange -= OnWordDocumentChange;
                Application.ProtectedViewWindowDeactivate -= OnWordProtectedViewDeactivate;
            }
            catch { }

            _openDocuments?.Dispose();
            _taskPaneManager?.Dispose();
            _bridgeDispatcher?.Dispose();
            _gatewayClient?.Dispose();
        }

        private async System.Threading.Tasks.Task EnsurePaneAndNotifyDocumentChangedAsync(Word.Window targetWindow = null)
        {
            if (_taskPaneManager == null || _wordExecutor == null) return;

            object resolvedWindow = targetWindow;
            if (resolvedWindow == null)
            {
                try
                {
                    if (Application.Documents.Count > 0)
                    {
                        resolvedWindow = Application.ActiveWindow;
                    }
                }
                catch
                {
                    resolvedWindow = null;
                }
            }

            var winKey = _taskPaneManager.TryResolveWindowKey(resolvedWindow);
            await _taskPaneManager.EnsurePaneForWindowAsync(resolvedWindow, _taskPaneManager.DesiredVisibility);
            if (winKey == 0)
            {
                winKey = _taskPaneManager.TryResolveWindowKey(resolvedWindow);
            }
            if (winKey == 0) return;

            var identity = await _wordExecutor.GetDocumentIdentityForWindowAsync(resolvedWindow);
            _taskPaneManager.PostEventToWindowKey(winKey, "document_changed", identity);
        }

        private async void OnWordWindowActivate(Word.Document doc, Word.Window wn)
        {
            try
            {
                await EnsurePaneAndNotifyDocumentChangedAsync(wn);
            }
            catch { }
        }

        private async void OnWordDocumentOpen(Word.Document doc)
        {
            try
            {
                await EnsurePaneAndNotifyDocumentChangedAsync();
            }
            catch { }
        }

        private async void OnWordNewDocument(Word.Document doc)
        {
            try
            {
                await EnsurePaneAndNotifyDocumentChangedAsync();
            }
            catch { }
        }

        private async void OnWordDocumentChange()
        {
            try
            {
                await EnsurePaneAndNotifyDocumentChangedAsync();
            }
            catch { }
        }

        private async void OnWordProtectedViewDeactivate(Word.ProtectedViewWindow pvw)
        {
            try
            {
                await EnsurePaneAndNotifyDocumentChangedAsync();
            }
            catch { }
        }

        private async void ToggleTaskPane()
        {
            if (_taskPaneManager == null)
            {
                MessageBox.Show(
                    "Trợ lý AI chưa khởi tạo thành công lúc mở Word" +
                    (_startupError != null ? ":\r\n" + _startupError.Message : "."),
                    "Gemini AI Assistant — Word",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }
            try
            {
                await _taskPaneManager.ToggleActiveWindowAsync(IsProtectedViewActive);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Không thể mở khung Trợ lý AI trên cửa sổ Word này:\r\n" + ex.Message,
                    "Gemini AI Assistant — Word",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        private bool IsProtectedViewActive()
        {
            try
            {
                return Application.ProtectedViewWindows != null && Application.ProtectedViewWindows.Count > 0;
            }
            catch
            {
                return false;
            }
        }

        private async void QuickScanToPane()
        {
            if (_taskPaneManager == null || _wordExecutor == null) return;
            try
            {
                var scan = await _wordExecutor.ScanDocumentAsync();
                await _taskPaneManager.EnsureActiveVisibleAndPostEventAsync("host_quick_scan", scan);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Không thể quét tài liệu Word hiện tại:\r\n" + ex.Message,
                    "Gemini AI Assistant — Word",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        private async void QuickStandardFormatWord()
        {
            if (_wordExecutor == null) return;
            var res = await _wordExecutor.StandardFormatWordAsync(new Core.Host.WordFormatOptions());
            _taskPaneManager?.BroadcastEventToActiveOrAll("host_quick_format", res);
        }

        #region VSTO generated code
        private void InternalStartup()
        {
            this.Startup += new EventHandler(ThisAddIn_Startup);
            this.Shutdown += new EventHandler(ThisAddIn_Shutdown);
        }
        #endregion
    }
}

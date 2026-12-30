using System;
using System.Linq;
using AiOffice.Core.Host;
using System.Windows.Forms;
using AiOffice.Core.Bridge;
using AiOffice.Core.Config;
using AiOffice.Core.Gateway;
using AiOffice.VstoCommon;
using Microsoft.Office.Tools;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace AiOffice.ExcelAddin
{
    public partial class ThisAddIn
    {
        private SdiTaskPaneManager _taskPaneManager;
        private StaThreadInvoker _staInvoker;
        private ExcelComExecutor _excelExecutor;
        private SharedConfigService _configService;
        private AiGatewayClient _gatewayClient;
        private WebViewBridgeDispatcher _bridgeDispatcher;
        private OpenOfficeDocumentPipe _openDocuments;
        private RibbonExcel _ribbon;
        private Exception _startupError;

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            _ribbon = new RibbonExcel(
                togglePane: ToggleTaskPane,
                quickScan: QuickScanWorkbookToPane,
                quickFormat: QuickStandardFormatExcel);
            return _ribbon;
        }

        private async void ThisAddIn_Startup(object sender, EventArgs e)
        {
            try
            {
                OfficeRuntimeFiles.CleanExpired();
                _configService = new SharedConfigService();
                _gatewayClient = new AiGatewayClient();
                _staInvoker = StaThreadInvoker.CreatePersistent();
                _excelExecutor = new ExcelComExecutor(Application, _staInvoker);

                _bridgeDispatcher = new WebViewBridgeDispatcher(
                    _configService,
                    _gatewayClient,
                    _excelExecutor,
                    wordAdapter: null,
                    excelAdapter: _excelExecutor,
                    eventPublisher: null,
                    openExternalUrl: null,
                    teacherHandler: null,
                    openTeacherWindow: () => _taskPaneManager?.OpenTeacherWorkspace());

                _bridgeDispatcher.RenderAttachmentPdfPage = WindowsPdfPreview.RenderAttachmentPageAsync;
                try
                {
                    _openDocuments = new OpenOfficeDocumentPipe("excel",
                        async ct =>
                        (await _excelExecutor.ListOpenWorkbooksAsync(ct)).Select(book => new OpenOfficeDocument
                        {
                            Id = book.Id, Name = book.Name, Folder = book.Folder
                        }).ToArray(),
                    (request, ct) => request.SmartTemplate == null
                        ? _excelExecutor.ReadOpenWorkbookAsync(request.DocumentId, request.ToExcelRequest(), ct)
                        : _excelExecutor.ReadSmartTemplateSourceAsync(request, ct));
                    _bridgeDispatcher.OpenOfficeDocuments = _openDocuments;
                }
                catch (Exception ex)
                {
                    SdiTaskPaneManager.LogDiagnostic("Excel open document connection unavailable: " + ex.GetType().Name);
                }

                _taskPaneManager = new SdiTaskPaneManager(
                    hostName: "Excel",
                    paneTitle: "Gemini AI Assistant — Excel",
                    dispatcher: _bridgeDispatcher,
                    getActiveWindow: () => Application.ActiveWindow,
                    addPane: (ctrl, win) =>
                    {
                        var pane = win != null
                            ? CustomTaskPanes.Add(ctrl, "Gemini AI Assistant — Excel", win)
                            : CustomTaskPanes.Add(ctrl, "Gemini AI Assistant — Excel");
                        pane.VisibleChanged += (_, _) => { if (!pane.Visible) ctrl.CancelActiveAgentRuns(); };
                        return WrapTaskPane(pane);
                    },
                    removePane: p =>
                    {
                        if (p?.RawPane is CustomTaskPane ctp) CustomTaskPanes.Remove(ctp);
                    },
                    paneWidth: 430,
                    getWindowKey: w => w is Excel.Window ew ? ew.Hwnd : 0L);

                Application.WindowActivate += OnExcelWindowActivate;
                Application.WorkbookActivate += OnExcelWorkbookActivate;
                Application.WorkbookOpen += OnExcelWorkbookOpen;
                Application.WorkbookBeforeClose += OnSmartWorkbookClosing;
                ((Excel.AppEvents_Event)Application).NewWorkbook += OnExcelNewWorkbook;
                Application.ProtectedViewWindowDeactivate += OnExcelProtectedViewDeactivate;
            }
            catch (Exception ex)
            {
                _startupError = ex;
                SdiTaskPaneManager.LogDiagnostic($"Excel ThisAddIn_Startup failed: {ex}");
                return;
            }

            try
            {
                await EnsurePaneAndNotifyDocumentChangedAsync();
            }
            catch (Exception ex)
            {
                SdiTaskPaneManager.LogDiagnostic($"Excel Initial EnsureActiveWindowPaneAsync failed: {ex.Message}");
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
                Application.WindowActivate -= OnExcelWindowActivate;
                Application.WorkbookActivate -= OnExcelWorkbookActivate;
                Application.WorkbookOpen -= OnExcelWorkbookOpen;
                Application.WorkbookBeforeClose -= OnSmartWorkbookClosing;
                _excelExecutor?.ClearSmartWorkbookPins();
                ((Excel.AppEvents_Event)Application).NewWorkbook -= OnExcelNewWorkbook;
                Application.ProtectedViewWindowDeactivate -= OnExcelProtectedViewDeactivate;
            }
            catch { }

            _openDocuments?.Dispose();
            _taskPaneManager?.Dispose();
            _bridgeDispatcher?.Dispose();
            _gatewayClient?.Dispose();
        }

        private async System.Threading.Tasks.Task EnsurePaneAndNotifyDocumentChangedAsync(Excel.Window targetWindow = null)
        {
            if (_taskPaneManager == null || _excelExecutor == null) return;

            object resolvedWindow = targetWindow;
            if (resolvedWindow == null)
            {
                try
                {
                    resolvedWindow = Application.ActiveWindow;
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

            var identity = await _excelExecutor.GetDocumentIdentityForWindowAsync(resolvedWindow);
            _taskPaneManager.PostEventToWindowKey(winKey, "document_changed", identity);
        }

        private async void OnExcelWindowActivate(Excel.Workbook wb, Excel.Window wn)
        {
            try
            {
                await EnsurePaneAndNotifyDocumentChangedAsync(wn);
            }
            catch { }
        }

        private async void OnExcelWorkbookActivate(Excel.Workbook wb)
        {
            try
            {
                await EnsurePaneAndNotifyDocumentChangedAsync();
            }
            catch { }
        }

        private void OnSmartWorkbookClosing(Excel.Workbook workbook, ref bool cancel) =>
            _excelExecutor?.UnpinSmartWorkbook(workbook);

        private async void OnExcelWorkbookOpen(Excel.Workbook wb)
        {
            try
            {
                await EnsurePaneAndNotifyDocumentChangedAsync();
            }
            catch { }
        }

        private async void OnExcelNewWorkbook(Excel.Workbook wb)
        {
            try
            {
                await EnsurePaneAndNotifyDocumentChangedAsync();
            }
            catch { }
        }

        private async void OnExcelProtectedViewDeactivate(Excel.ProtectedViewWindow pvw)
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
                    "Trợ lý AI chưa khởi tạo thành công lúc mở Excel" +
                    (_startupError != null ? ":\r\n" + _startupError.Message : "."),
                    "Gemini AI Assistant — Excel",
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
                    "Không thể mở khung Trợ lý AI trên cửa sổ Excel này:\r\n" + ex.Message,
                    "Gemini AI Assistant — Excel",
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

        private async void QuickScanWorkbookToPane()
        {
            if (_taskPaneManager == null || _excelExecutor == null) return;
            try
            {
                var scan = await _excelExecutor.ScanWorkbookAsync();
                await _taskPaneManager.EnsureActiveVisibleAndPostEventAsync("host_quick_scan", scan);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Không thể quét Workbook hiện tại:\r\n" + ex.Message,
                    "Gemini AI Assistant — Excel",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        private async void QuickStandardFormatExcel()
        {
            if (_excelExecutor == null) return;
            var res = await _excelExecutor.StandardFormatExcelAsync(new Core.Host.ExcelFormatOptions());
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

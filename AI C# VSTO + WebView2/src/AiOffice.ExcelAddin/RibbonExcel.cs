using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Office = Microsoft.Office.Core;

namespace AiOffice.ExcelAddin
{
    /// <summary>
    /// Office Fluent Ribbon handler for the Excel Gemini AI Suite tab.
    /// </summary>
    [ComVisible(true)]
    public class RibbonExcel : Office.IRibbonExtensibility
    {
        private readonly Action _togglePane;
        private readonly Action _quickScan;
        private readonly Action _quickFormat;
        private Office.IRibbonUI _ribbon;

        public RibbonExcel(Action togglePane, Action quickScan, Action quickFormat)
        {
            _togglePane = togglePane;
            _quickScan = quickScan;
            _quickFormat = quickFormat;
        }

        public string GetCustomUI(string ribbonID)
        {
            var asm = Assembly.GetExecutingAssembly();
            foreach (var name in asm.GetManifestResourceNames())
            {
                if (name.EndsWith("RibbonExcel.xml", StringComparison.OrdinalIgnoreCase))
                {
                    using (var stream = asm.GetManifestResourceStream(name))
                    using (var reader = new StreamReader(stream))
                    {
                        return reader.ReadToEnd();
                    }
                }
            }
            return string.Empty;
        }

        public void OnRibbonLoad(Office.IRibbonUI ribbonUI)
        {
            _ribbon = ribbonUI;
        }

        public void OnToggleTaskPane(Office.IRibbonControl control) => _togglePane?.Invoke();

        public void OnQuickScanWorkbook(Office.IRibbonControl control) => _quickScan?.Invoke();

        public void OnQuickStandardFormat(Office.IRibbonControl control) => _quickFormat?.Invoke();
    }
}

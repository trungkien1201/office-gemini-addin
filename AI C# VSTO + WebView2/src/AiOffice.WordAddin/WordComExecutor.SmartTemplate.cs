#nullable enable
using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using AiOffice.Core.Word;
using Office = Microsoft.Office.Core;

namespace AiOffice.WordAddin
{
    public sealed partial class WordComExecutor : ISmartTemplateWordHost
    {
        public Task ShowSmartPreviewWindowAsync(byte[] png, CancellationToken ct) => _sta.InvokeAsync(() =>
        {
            using var stream = new MemoryStream(png);
            using var image = Image.FromStream(stream);
            using var dialog = new Form { Text = "Xem trước bản điền Word", StartPosition = FormStartPosition.CenterScreen,
                Width = 970, Height = 800, MinimizeBox = false };
            using var picture = new PictureBox { Dock = DockStyle.Fill, SizeMode = PictureBoxSizeMode.Zoom, Image = image };
            using var close = new Button { Text = "Đóng", Dock = DockStyle.Bottom, DialogResult = DialogResult.Cancel };
            dialog.Controls.Add(picture);
            dialog.Controls.Add(close);
            dialog.CancelButton = close;
            dialog.ShowDialog();
            return true;
        }, ct);

        public Task<bool> ConfirmSmartTemplateAsync(string title, string message, CancellationToken ct) =>
            _sta.InvokeAsync(() => MessageBox.Show(message, title, MessageBoxButtons.YesNo,
                MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes, ct);

        public Task<string?> PickSmartTemplateAsync(bool folder, CancellationToken ct) => _sta.InvokeAsync(() =>
        {
            if (folder)
            {
                using var picker = new FolderBrowserDialog { Description = "Chọn thư mục xuất tài liệu Word/PDF", ShowNewFolderButton = true };
                return picker.ShowDialog() == DialogResult.OK ? picker.SelectedPath : null;
            }
            using var files = new OpenFileDialog { Filter = "Mẫu Word (*.docx)|*.docx", CheckFileExists = true, Multiselect = false };
            return files.ShowDialog() == DialogResult.OK ? files.FileName : null;
        }, ct);

        public Task<SmartTemplateSnapshot> CaptureSmartTemplateAsync(string? path, CancellationToken ct) => _sta.InvokeAsync(() =>
        {
            if (!string.IsNullOrWhiteSpace(path))
            {
                var full = Path.GetFullPath(path);
                return new SmartTemplateSnapshot
                {
                    Identity = "file:" + full.ToUpperInvariant(), Name = Path.GetFileName(full), Path = full,
                    Bytes = ReadSmartTemplateBytes(full, out var revision), Revision = revision
                };
            }
            if (_app.ProtectedViewWindows.Count > 0 && _app.ActiveProtectedViewWindow != null)
                throw new InvalidOperationException("Mẫu Word đang ở Protected View.");
            if (_app.Documents.Count == 0) throw new InvalidOperationException("Mở tài liệu Word mẫu hoặc chọn file .docx.");
            var document = _app.ActiveDocument;
            try
            {
                var savedPath = string.IsNullOrWhiteSpace(document.Path) ? null : document.FullName;
                if (savedPath != null && !savedPath.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Lưu mẫu dưới dạng .docx để bảo toàn các thành phần của tài liệu.");
                var window = document.ActiveWindow;
                string identity;
                try
                {
                    // Use the actual Word window as the identity across repeated COM reads.
                    identity = window.Hwnd.ToString(CultureInfo.InvariantCulture) + ":" + document.FullName;
                }
                finally { ReleaseWordReference(window); }
                var snapshot = new SmartTemplateSnapshot { Identity = identity, Name = document.Name, Path = savedPath };
                if (document.Saved && savedPath != null && File.Exists(savedPath))
                {
                    snapshot.Bytes = ReadSmartTemplateBytes(savedPath, out var revision);
                    snapshot.Revision = revision;
                }
                else
                {
                    var flatXml = document.WordOpenXML;
                    if (string.IsNullOrWhiteSpace(flatXml))
                        throw new InvalidOperationException("Word không cung cấp được bản chụp giữ định dạng. Hãy lưu mẫu .docx trước.");
                    snapshot.Revision = WordMailMergeEngine.SmartTemplateFlatRevision(flatXml);
                    snapshot.Bytes = WordMailMergeEngine.SmartTemplateFromFlatXml(flatXml);
                }
                return snapshot;
            }
            finally { ReleaseWordReference(document); }
        }, ct);

        public Task ExportSmartTemplatePdfAsync(byte[] docx, string outputPath, CancellationToken ct) => _sta.InvokeAsync(() =>
        {
            var security = _app.AutomationSecurity;
            var options = _app.Options;
            var updateLinks = options.UpdateLinksAtOpen;
            try
            {
                _app.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                options.UpdateLinksAtOpen = false;
                ExportDocxBytesToPdf(docx, outputPath);
                return true;
            }
            finally
            {
                try { options.UpdateLinksAtOpen = updateLinks; }
                finally
                {
                    try { _app.AutomationSecurity = security; }
                    finally { ReleaseWordReference(options); }
                }
            }
        }, ct);

        private static byte[] ReadSmartTemplateBytes(string path, out string revision)
        {
            if (!path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)) throw new ArgumentException("Chọn file .docx.");
            using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            if (file.Length > 50L * 1024 * 1024) throw new InvalidDataException("Mẫu .docx vượt 50 MB.");
            using var memory = new MemoryStream((int)file.Length);
            file.CopyTo(memory);
            var bytes = memory.ToArray();
            using var sha = SHA256.Create();
            revision = Convert.ToBase64String(sha.ComputeHash(bytes));
            return bytes;
        }
    }
}

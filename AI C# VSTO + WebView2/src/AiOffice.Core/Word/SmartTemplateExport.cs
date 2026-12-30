using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace AiOffice.Core.Word
{
    public static class SmartTemplateExport
    {
        public static string CheckFolder(string folder)
        {
            if (string.IsNullOrWhiteSpace(folder) || !Path.IsPathRooted(folder) || folder.StartsWith("\\\\", StringComparison.Ordinal))
                throw new ArgumentException("Chọn thư mục đích cục bộ.");
            var target = new DirectoryInfo(Path.GetFullPath(folder));
            for (DirectoryInfo? part = target; part != null; part = part.Parent)
                if (!part.Exists || (part.Attributes & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("Thư mục đích không tồn tại hoặc được chuyển hướng.");
            return target.FullName;
        }

        public static async Task RunAsync(byte[] template, IReadOnlyList<SmartRecord> records,
            IReadOnlyDictionary<int, SmartExportResult> results, string folder, string mode, string? templatePath,
            Func<byte[], string, CancellationToken, Task> pdf, Action<SmartExportResult> progress, CancellationToken ct)
        {
            folder = CheckFolder(folder);
            foreach (var record in records)
            {
                if (ct.IsCancellationRequested) break;
                var result = results[record.Row];
                if (result.Status == "done" || result.Status == "skipped") continue;
                if (record.Issues.Count > 0)
                {
                    result.Status = "skipped";
                    result.Error = string.Join(" ", record.Issues);
                    progress(result);
                    continue;
                }
                try
                {
                    var pending = SmartTemplatePlan.Extensions(mode).Where(extension => extension == ".docx" ? result.Docx == null : result.Pdf == null)
                        .ToArray();
                    var output = pending.ToDictionary(extension => extension, extension => OutputPath(folder, record.FileName, extension, templatePath));
                    if (output.Values.Any(path => File.Exists(path) || Directory.Exists(path)))
                        throw new IOException("Một file đích đã xuất hiện sau xem trước.");
                    // A stop request is observed between records. Finish both formats for the current record.
                    var bytes = await Task.Run(() => WordMailMergeEngine.RenderSmartRecord(template, record.Values)).ConfigureAwait(false);
                    foreach (var extension in pending)
                    {
                        await PublishAsync(output[extension], extension, bytes, pdf).ConfigureAwait(false);
                        if (extension == ".docx") result.Docx = output[extension];
                        else result.Pdf = output[extension];
                    }
                    result.Status = "done";
                    result.Error = null;
                }
                catch (Exception error) when (error is IOException || error is System.Runtime.InteropServices.COMException ||
                    error is UnauthorizedAccessException || error is InvalidOperationException || error is ArgumentException ||
                    error is System.Xml.XmlException || error is DocumentFormat.OpenXml.Packaging.OpenXmlPackageException ||
                    error is NotSupportedException)
                {
                    result.Status = "failed";
                    result.Error = error.Message;
                }
                progress(result);
            }
        }

        private static string OutputPath(string folder, string baseName, string extension, string? templatePath)
        {
            if (!SmartTemplatePlan.IsSafeFileName(baseName)) throw new ArgumentException("Tên file đích không hợp lệ.");
            var file = Path.Combine(folder, baseName + extension);
            if (templatePath != null && string.Equals(file, Path.GetFullPath(templatePath), StringComparison.OrdinalIgnoreCase))
                throw new IOException("Tên đích trùng file mẫu.");
            return file;
        }

        private static async Task PublishAsync(string dest, string extension, byte[] bytes,
            Func<byte[], string, CancellationToken, Task> pdf)
        {
            var dir = CheckFolder(Path.GetDirectoryName(dest)!);
            var stage = Path.Combine(dir, ".aioffice-" + Guid.NewGuid().ToString("N") + extension);
            var owned = false;
            try
            {
                using (var stream = new FileStream(stage, FileMode.CreateNew, FileAccess.Write, FileShare.None, 65536, true))
                {
                    owned = true;
                    if (extension == ".docx") await stream.WriteAsync(bytes, 0, bytes.Length).ConfigureAwait(false);
                }
                if (extension == ".pdf")
                {
                    await pdf(bytes, stage, CancellationToken.None).ConfigureAwait(false);
                    using var check = new FileStream(stage, FileMode.Open, FileAccess.Read, FileShare.Read);
                    var header = new byte[5];
                    if (check.Read(header, 0, header.Length) != header.Length || System.Text.Encoding.ASCII.GetString(header) != "%PDF-")
                        throw new IOException("Word không tạo được PDF hợp lệ.");
                }
                CheckFolder(dir);
                File.Move(stage, dest);
                owned = false;
            }
            finally
            {
                if (owned)
                    try { File.Delete(stage); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            }
        }
    }
}

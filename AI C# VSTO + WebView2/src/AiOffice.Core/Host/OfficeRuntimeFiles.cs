using System;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace AiOffice.Core.Host
{
    public static class OfficeRuntimeFiles
    {
        private static readonly Regex OwnedName = new Regex(@"^aioffice-[a-f0-9]{32}\.(docx|pdf|html|png|jpeg|jpg|gif|webp|bmp|tiff|emf|wmf|svg|xlsx|xlsm|xlsb|xls)$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex LegacyName = new Regex(
            @"^(?:aioffice_(?:(?:formatted|rebuild|lesson|doc|img|excel_img|mm_insert|mm_tpl|mm_pdf|recovery)_)?[0-9a-f]{32}\.(?:docx|pdf|html|png|jpg|jpeg|gif|webp|bmp|xlsm|xlsx|xlsb|xls)|aioffice-preview-[0-9a-f]{32}\.pdf)$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex SensitiveText = new Regex(
            @"(?i)""[^""\r\n]*""|'[^'\r\n]*'|(?:[a-z]:[\\/]|\\\\|file:///|/users/|/home/)[^\r\n]+|[^\r\n:;<>|?*\\/]+?\.(?:docx?|docm|xlsx?|xlsm|xlsb|csv|pdf|png|jpe?g)\b",
            RegexOptions.CultureInvariant);

        public static string TempDirectory => Path.Combine(Path.GetTempPath(), "aioffice-vsto");

        public static string CreateTemporaryPath(string extension)
        {
            var name = "aioffice-" + Guid.NewGuid().ToString("N") + extension;
            if (!OwnedName.IsMatch(name)) throw new ArgumentException("Unsupported Office temporary file type.", nameof(extension));
            var root = Directory.CreateDirectory(TempDirectory);
            if ((root.Attributes & FileAttributes.ReparsePoint) != 0) throw new IOException("Office temporary folder is redirected.");
            return Path.Combine(root.FullName, name);
        }

        public static void CleanExpired(string directory, DateTime utcNow, TimeSpan ttl) =>
            RemoveExpired(directory, utcNow - ttl, "aioffice-*", OwnedName);

        private static void RemoveExpired(string directory, DateTime cutoff, string pattern, Regex owned)
        {
            try
            {
                var root = new DirectoryInfo(directory);
                if (!root.Exists || (root.Attributes & FileAttributes.ReparsePoint) != 0) return;
                foreach (var file in root.EnumerateFiles(pattern, SearchOption.TopDirectoryOnly))
                {
                    if (!owned.IsMatch(file.Name) || (file.Attributes & FileAttributes.ReparsePoint) != 0 ||
                        file.LastWriteTimeUtc > cutoff) continue;
                    try { file.Delete(); }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        public static void CleanExpired()
        {
            var now = DateTime.UtcNow;
            var ttl = TimeSpan.FromDays(7);
            CleanExpired(TempDirectory, now, ttl);
            RemoveExpired(Path.GetTempPath(), now - ttl, "aioffice*", LegacyName);
        }

        public static void AppendDiagnostic(string directory, string message, int maximumBytes = 2 * 1024 * 1024)
        {
            if (maximumBytes < 256) throw new ArgumentOutOfRangeException(nameof(maximumBytes));
            using var mutex = new Mutex(false, @"Local\AiOffice.VstoDiagnostic." +
                Agent.AgentSelection.Fingerprint(Path.GetFullPath(directory).ToUpperInvariant()).Replace('/', '_').Replace('\\', '_'));
            var held = false;
            try
            {
                try { held = mutex.WaitOne(TimeSpan.FromSeconds(2)); }
                catch (AbandonedMutexException) { held = true; }
                if (!held) return;
                Directory.CreateDirectory(directory);
                var path = Path.Combine(directory, "vsto-taskpane.log");
                var clean = SensitiveText.Replace(message, "[ẩn]").Replace("\r", " ").Replace("\n", " ");
                var entry = $"[{DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture)}] {clean}";
                var encoded = Encoding.UTF8.GetBytes(entry + Environment.NewLine);
                if (encoded.Length > maximumBytes)
                    encoded = Encoding.UTF8.GetBytes(entry.Substring(0, Math.Min(entry.Length, maximumBytes / 4)) + Environment.NewLine);
                if (File.Exists(path) && new FileInfo(path).Length + encoded.Length > maximumBytes)
                {
                    if (File.Exists(path + ".2")) File.Delete(path + ".2");
                    if (File.Exists(path + ".1")) File.Move(path + ".1", path + ".2");
                    File.Move(path, path + ".1");
                }
                using var output = new FileStream(path, FileMode.Append, FileAccess.Write, FileShare.Read);
                output.Write(encoded, 0, encoded.Length);
            }
            finally { if (held) mutex.ReleaseMutex(); }
        }
    }
}

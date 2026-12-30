using System;
using System.Collections.Generic;
using System.IO;
using AiOffice.Core.Bridge;

namespace AiOffice.Core.Teacher.Db
{
    /// <summary>
    /// Ensures native e_sqlite3.dll is discoverable by SQLitePCL.Batteries_V2.Init()
    /// even when VSTO shadow-copies managed DLLs into %LOCALAPPDATA%\assembly\dl3\... without native runtimes\.
    /// SQLitePCL.NativeLibrary.Load probes relative to typeof(SQLitePCL.raw).Assembly.Location,
    /// so we stage e_sqlite3.dll into that assembly's directory (preferring runtimes\&lt;rid&gt;\native\)
    /// from the original CodeBase directory before calling Batteries_V2.Init().
    /// </summary>
    public static class SqliteNativeBootstrap
    {
        private static readonly object InitLock = new object();
        private static bool _initialized;

        public static void EnsureInitialized()
        {
            if (_initialized) return;
            lock (InitLock)
            {
                if (_initialized) return;

                try
                {
                    var candidateSourceDirs = CollectCandidateSourceDirectories();
                    var rawLocationDir = GetAssemblyLocationDirectory(typeof(SQLitePCL.raw).Assembly);
                    if (!string.IsNullOrWhiteSpace(rawLocationDir))
                    {
                        EnsureNativeSqliteInDirectory(rawLocationDir, candidateSourceDirs);
                    }
                }
                catch
                {
                    // Let Batteries_V2.Init() report any real fatal error cleanly.
                }

                SQLitePCL.Batteries_V2.Init();
                _initialized = true;
            }
        }

        private static string? GetAssemblyLocationDirectory(System.Reflection.Assembly assembly)
        {
            try
            {
                var location = assembly.Location;
                return string.IsNullOrWhiteSpace(location) ? null : Path.GetDirectoryName(location);
            }
            catch
            {
                return null;
            }
        }

        private static IReadOnlyList<string?> CollectCandidateSourceDirectories()
        {
            var candidates = new List<string?>();

            try
            {
                // CodeBase points to the ORIGINAL location even under VSTO shadow-copy.
                candidates.Add(UiAssetLocator.TryGetDirectoryFromCodeBase(typeof(SQLitePCL.raw).Assembly.CodeBase));
                candidates.Add(UiAssetLocator.TryGetDirectoryFromCodeBase(typeof(SQLitePCL.Batteries_V2).Assembly.CodeBase));
                candidates.Add(UiAssetLocator.TryGetDirectoryFromCodeBase(typeof(SqliteNativeBootstrap).Assembly.CodeBase));
                candidates.Add(AppDomain.CurrentDomain.BaseDirectory);

                foreach (var asm in AppDomain.CurrentDomain.GetAssemblies())
                {
                    var name = asm.FullName ?? string.Empty;
                    if (name.StartsWith("AiOffice.", StringComparison.OrdinalIgnoreCase) ||
                        name.StartsWith("SQLitePCLRaw.", StringComparison.OrdinalIgnoreCase) ||
                        name.StartsWith("Microsoft.Data.Sqlite", StringComparison.OrdinalIgnoreCase))
                    {
                        candidates.Add(UiAssetLocator.TryGetDirectoryFromCodeBase(asm.CodeBase));
                    }
                }
            }
            catch
            {
                // Best-effort assembly scan.
            }

            return candidates;
        }

        public static bool EnsureNativeSqliteInDirectory(
            string? targetDir,
            IEnumerable<string?> candidateSourceDirs,
            string? ridOverride = null)
        {
            if (string.IsNullOrWhiteSpace(targetDir) || !Directory.Exists(targetDir))
            {
                return false;
            }

            var rid = string.IsNullOrWhiteSpace(ridOverride)
                ? (Environment.Is64BitProcess ? "win-x64" : "win-x86")
                : ridOverride!.Trim();

            var runtimeTarget = Path.Combine(targetDir!, "runtimes", rid, "native", "e_sqlite3.dll");
            if (File.Exists(runtimeTarget))
            {
                return true;
            }

            var directTarget = Path.Combine(targetDir!, "e_sqlite3.dll");
            var sourcePath = FindNativeSqliteSource(candidateSourceDirs, rid);
            if (string.IsNullOrWhiteSpace(sourcePath) || !File.Exists(sourcePath))
            {
                return File.Exists(directTarget);
            }

            // Stage into runtimes/<rid>/native/ first so x86 and x64 never collide in shared shadow dirs.
            try
            {
                var runtimeDir = Path.GetDirectoryName(runtimeTarget);
                if (!string.IsNullOrWhiteSpace(runtimeDir))
                {
                    Directory.CreateDirectory(runtimeDir!);
                    File.Copy(sourcePath!, runtimeTarget, overwrite: false);
                    if (File.Exists(runtimeTarget))
                    {
                        return true;
                    }
                }
            }
            catch (IOException)
            {
                if (File.Exists(runtimeTarget)) return true;
            }
            catch (UnauthorizedAccessException)
            {
                if (File.Exists(runtimeTarget)) return true;
            }

            if (File.Exists(directTarget))
            {
                return true;
            }

            try
            {
                File.Copy(sourcePath!, directTarget, overwrite: false);
                return File.Exists(directTarget);
            }
            catch (IOException)
            {
                return File.Exists(directTarget);
            }
            catch (UnauthorizedAccessException)
            {
                return File.Exists(directTarget);
            }
        }

        public static string? FindNativeSqliteSource(IEnumerable<string?> candidateSourceDirs, string? ridOverride = null)
        {
            if (candidateSourceDirs == null) return null;

            var rid = string.IsNullOrWhiteSpace(ridOverride)
                ? (Environment.Is64BitProcess ? "win-x64" : "win-x86")
                : ridOverride!.Trim();

            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var rawDir in candidateSourceDirs)
            {
                if (string.IsNullOrWhiteSpace(rawDir)) continue;

                string baseDir;
                try
                {
                    baseDir = Path.GetFullPath(rawDir!.Trim());
                }
                catch
                {
                    continue;
                }

                if (!visited.Add(baseDir) || !Directory.Exists(baseDir)) continue;

                var runtimeCandidate = Path.Combine(baseDir, "runtimes", rid, "native", "e_sqlite3.dll");
                if (File.Exists(runtimeCandidate)) return runtimeCandidate;

                var directCandidate = Path.Combine(baseDir, "e_sqlite3.dll");
                if (File.Exists(directCandidate)) return directCandidate;
            }

            return null;
        }
    }
}

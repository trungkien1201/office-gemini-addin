#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using AiOffice.Core.Host;

namespace AiOffice.VstoCommon
{
    /// <summary>
    /// Late-bound STA COM helper for reading, inspecting, editing (with mandatory backup snapshot),
    /// and restoring VBA modules in Excel Workbooks and Word Documents without requiring Microsoft.Vbe.Interop PIA.
    /// </summary>
    public static class VbaProjectComHelper
    {
        private const int VbextCtStdModule = 1;
        private const int VbextCtClassModule = 2;
        private const int VbextCtMsForm = 3;
        private const int VbextCtDocument = 100;
        private const int VbextPpLocked = 1;

        private const string TrustGuidance =
            "Vào File → Options → Trust Center → Trust Center Settings → Macro Settings → " +
            "tick chọn 'Trust access to the VBA project object model' → OK, rồi thử lại.";

        private static readonly Regex ProcedureHeaderRegex = new Regex(
            @"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_][A-Za-z0-9_]*)\s*\(",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex LeadingAttributeRegex = new Regex(
            @"^(?:\s*Attribute\s+VB_[A-Za-z0-9_]+\s*=[^\r\n]*\r?\n)+",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ValidVbaIdentifierRegex = new Regex(
            @"^[A-Za-z][A-Za-z0-9_]{0,30}$",
            RegexOptions.Compiled);

        public static VbaProjectScanResult ListModules(Func<object?> getContainer, string hostName, bool includeCode)
        {
            if (getContainer == null) throw new ArgumentNullException(nameof(getContainer));
            var (vbProject, errResult) = TryOpenVbProject(getContainer);
            if (vbProject == null)
            {
                return new VbaProjectScanResult
                {
                    Success = false,
                    Host = hostName,
                    TrustAccessRequired = errResult.TrustAccessRequired,
                    IsLocked = errResult.IsLocked,
                    ErrorType = errResult.ErrorType,
                    Error = errResult.Error,
                    Recommendation = errResult.Recommendation
                };
            }

            try
            {
                var projectName = SafeGetString(() => (string?)vbProject.Name) ?? "VBAProject";
                dynamic components = vbProject.VBComponents;
                int count = (int)components.Count;
                var modules = new List<VbaModuleInfo>(count);

                for (var i = 1; i <= count; i++)
                {
                    dynamic comp = components.Item(i);
                    string compName = (string)comp.Name;
                    string compType = MapComponentType((int)comp.Type);
                    dynamic codeMod = comp.CodeModule;
                    int lineCount = (int)codeMod.CountOfLines;
                    var rawCode = lineCount > 0 ? NormalizeLineEndingsForDisplay((string)codeMod.Lines[1, lineCount]) : string.Empty;

                    modules.Add(new VbaModuleInfo
                    {
                        Name = compName,
                        ComponentType = compType,
                        LineCount = lineCount,
                        Procedures = ExtractProcedureNames(rawCode),
                        Code = includeCode ? rawCode : null
                    });
                }

                return new VbaProjectScanResult
                {
                    Success = true,
                    Host = hostName,
                    ProjectName = projectName,
                    Modules = modules
                };
            }
            catch (Exception ex)
            {
                return BuildScanExceptionResult(hostName, ex);
            }
        }

        public static VbaModuleReadResult ReadModule(
            Func<object?> getContainer,
            string hostName,
            string moduleName,
            int? startLine = null,
            int? endLine = null)
        {
            if (getContainer == null) throw new ArgumentNullException(nameof(getContainer));
            if (string.IsNullOrWhiteSpace(moduleName))
            {
                return new VbaModuleReadResult
                {
                    Success = false,
                    Host = hostName,
                    ErrorType = "INVALID_ARGUMENT",
                    Error = "Tên module VBA không được để trống."
                };
            }

            var (vbProject, errResult) = TryOpenVbProject(getContainer);
            if (vbProject == null)
            {
                return new VbaModuleReadResult
                {
                    Success = false,
                    Host = hostName,
                    ModuleName = moduleName,
                    TrustAccessRequired = errResult.TrustAccessRequired,
                    IsLocked = errResult.IsLocked,
                    ErrorType = errResult.ErrorType,
                    Error = errResult.Error,
                    Recommendation = errResult.Recommendation
                };
            }

            try
            {
                dynamic? comp = FindComponent(vbProject.VBComponents, moduleName);
                if (comp == null)
                {
                    return new VbaModuleReadResult
                    {
                        Success = false,
                        Host = hostName,
                        ModuleName = moduleName,
                        ErrorType = "MODULE_NOT_FOUND",
                        Error = $"Không tìm thấy module VBA '{moduleName}'."
                    };
                }

                string actualName = (string)comp.Name;
                string compType = MapComponentType((int)comp.Type);
                dynamic codeMod = comp.CodeModule;
                int totalLines = (int)codeMod.CountOfLines;
                var fullCode = totalLines > 0 ? NormalizeLineEndingsForDisplay((string)codeMod.Lines[1, totalLines]) : string.Empty;
                var procs = ExtractProcedureNames(fullCode);

                if (totalLines == 0)
                {
                    return new VbaModuleReadResult
                    {
                        Success = true,
                        Host = hostName,
                        ModuleName = actualName,
                        ComponentType = compType,
                        LineCount = 0,
                        StartLine = 1,
                        EndLine = 0,
                        Code = string.Empty,
                        Procedures = procs
                    };
                }

                var s = Math.Max(1, startLine ?? 1);
                var e = Math.Min(totalLines, endLine ?? totalLines);
                string sliced;
                if (s > totalLines || e < s)
                {
                    sliced = string.Empty;
                    e = s - 1;
                }
                else
                {
                    sliced = NormalizeLineEndingsForDisplay((string)codeMod.Lines[s, e - s + 1]);
                }

                return new VbaModuleReadResult
                {
                    Success = true,
                    Host = hostName,
                    ModuleName = actualName,
                    ComponentType = compType,
                    LineCount = totalLines,
                    StartLine = s,
                    EndLine = e,
                    Code = sliced,
                    Procedures = procs
                };
            }
            catch (Exception ex)
            {
                var mapped = BuildScanExceptionResult(hostName, ex);
                return new VbaModuleReadResult
                {
                    Success = false,
                    Host = hostName,
                    ModuleName = moduleName,
                    TrustAccessRequired = mapped.TrustAccessRequired,
                    IsLocked = mapped.IsLocked,
                    ErrorType = mapped.ErrorType,
                    Error = mapped.Error,
                    Recommendation = mapped.Recommendation
                };
            }
        }

        public static HostActionResult WriteModule(
            Func<object?> getContainer,
            string hostName,
            VbaWriteRequest request)
        {
            if (getContainer == null) throw new ArgumentNullException(nameof(getContainer));
            if (request == null) throw new ArgumentNullException(nameof(request));

            var moduleName = (request.ModuleName ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(moduleName))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = hostName,
                    Action = "write_vba_module",
                    ErrorType = "INVALID_ARGUMENT",
                    Error = "Tên module VBA không được để trống."
                };
            }

            var (vbProject, errResult) = TryOpenVbProject(getContainer);
            if (vbProject == null)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = hostName,
                    Action = "write_vba_module",
                    ErrorType = errResult.ErrorType,
                    Error = errResult.Error,
                    Recommendation = errResult.Recommendation
                };
            }

            try
            {
                dynamic components = vbProject.VBComponents;
                dynamic? comp = FindComponent(components, moduleName);
                var mode = (request.Mode ?? "replace").Trim().ToLowerInvariant();
                var existedBefore = comp != null;

                if (comp == null)
                {
                    if (mode == "create" || request.CreateIfMissing)
                    {
                        comp = components.Add(VbextCtStdModule);
                        var sanitized = SanitizeModuleName(moduleName);
                        if (!string.IsNullOrEmpty(sanitized))
                        {
                            try { comp.Name = sanitized; } catch { }
                        }
                    }
                    else
                    {
                        return new HostActionResult
                        {
                            Success = false,
                            Host = hostName,
                            Action = "write_vba_module",
                            SelfCorrectionNeeded = true,
                            ErrorType = "MODULE_NOT_FOUND",
                            Error = $"Không tìm thấy module '{moduleName}'. Dùng mode='create' hoặc createIfMissing=true để tạo Standard Module mới."
                        };
                    }
                }

                string actualName = (string)comp.Name;
                string compType = MapComponentType((int)comp.Type);
                dynamic codeMod = comp.CodeModule;
                int prevCount = (int)codeMod.CountOfLines;
                string previousCode = prevCount > 0
                    ? NormalizeLineEndingsForDisplay((string)codeMod.Lines[1, prevCount])
                    : string.Empty;

                var preparedCode = PrepareCodeForVbe(request.Code);

                if (mode == "replace" || mode == "create")
                {
                    if (prevCount > 0)
                    {
                        codeMod.DeleteLines(1, prevCount);
                    }
                    if (!string.IsNullOrEmpty(preparedCode))
                    {
                        codeMod.AddFromString(preparedCode);
                    }
                }
                else if (mode == "replacelines")
                {
                    var s = Math.Max(1, request.StartLine ?? 1);
                    if (prevCount > 0 && s <= prevCount)
                    {
                        var delCount = Math.Min(Math.Max(1, request.LineCount ?? 1), prevCount - s + 1);
                        codeMod.DeleteLines(s, delCount);
                    }
                    if (!string.IsNullOrEmpty(preparedCode))
                    {
                        var insertAt = Math.Min(s, (int)codeMod.CountOfLines + 1);
                        codeMod.InsertLines(insertAt, preparedCode);
                    }
                }
                else if (mode == "insertlines")
                {
                    var insertAt = request.StartLine.HasValue
                        ? Math.Max(1, Math.Min(request.StartLine.Value, prevCount + 1))
                        : (prevCount + 1);
                    if (!string.IsNullOrEmpty(preparedCode))
                    {
                        codeMod.InsertLines(insertAt, preparedCode);
                    }
                }
                else
                {
                    return new HostActionResult
                    {
                        Success = false,
                        Host = hostName,
                        Action = "write_vba_module",
                        SelfCorrectionNeeded = true,
                        Error = $"Chế độ sửa VBA '{request.Mode}' không hợp lệ (hỗ trợ: replace, create, replaceLines, insertLines)."
                    };
                }

                int newLineCount = (int)codeMod.CountOfLines;
                var backup = new VbaBackupSnapshot
                {
                    ModuleName = actualName,
                    ComponentType = compType,
                    PreviousCode = previousCode,
                    ExistedBefore = existedBefore,
                    NewLineCount = newLineCount,
                    TimestampUtc = DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture)
                };

                return new HostActionResult
                {
                    Success = true,
                    Host = hostName,
                    Action = "write_vba_module",
                    Message = existedBefore
                        ? $"Đã cập nhật mã VBA module '{actualName}' ({newLineCount} dòng). Bản sao code cũ đã được lưu."
                        : $"Đã tạo module VBA mới '{actualName}' ({newLineCount} dòng).",
                    Details = backup
                };
            }
            catch (Exception ex)
            {
                return BuildActionExceptionResult(hostName, "write_vba_module", ex);
            }
        }

        public static HostActionResult RestoreSnapshot(
            Func<object?> getContainer,
            string hostName,
            VbaBackupSnapshot snapshot)
        {
            if (getContainer == null) throw new ArgumentNullException(nameof(getContainer));
            if (snapshot == null || string.IsNullOrWhiteSpace(snapshot.ModuleName))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = hostName,
                    Action = "vba_restore_snapshot",
                    Error = "Thiếu dữ liệu bản sao dự phòng VBA để khôi phục."
                };
            }

            var (vbProject, errResult) = TryOpenVbProject(getContainer);
            if (vbProject == null)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = hostName,
                    Action = "vba_restore_snapshot",
                    ErrorType = errResult.ErrorType,
                    Error = errResult.Error,
                    Recommendation = errResult.Recommendation
                };
            }

            try
            {
                dynamic components = vbProject.VBComponents;
                object? compObj = FindComponent(components, snapshot.ModuleName);

                if (!snapshot.ExistedBefore)
                {
                    if (compObj != null)
                    {
                        dynamic nonNullComp = compObj;
                        if ((int)nonNullComp.Type != VbextCtDocument)
                        {
                            components.Remove(nonNullComp);
                        }
                    }
                    return new HostActionResult
                    {
                        Success = true,
                        Host = hostName,
                        Action = "vba_restore_snapshot",
                        Message = $"Đã gỡ bỏ module tạo mới '{snapshot.ModuleName}' theo trạng thái ban đầu."
                    };
                }

                dynamic comp = compObj ?? components.Add(VbextCtStdModule);
                if (compObj == null)
                {
                    var sanitized = SanitizeModuleName(snapshot.ModuleName);
                    if (!string.IsNullOrEmpty(sanitized))
                    {
                        try { comp.Name = sanitized; } catch { }
                    }
                }

                dynamic codeMod = comp.CodeModule;
                int count = (int)codeMod.CountOfLines;
                if (count > 0)
                {
                    codeMod.DeleteLines(1, count);
                }
                var restored = PrepareCodeForVbe(snapshot.PreviousCode);
                if (!string.IsNullOrEmpty(restored))
                {
                    codeMod.AddFromString(restored);
                }

                return new HostActionResult
                {
                    Success = true,
                    Host = hostName,
                    Action = "vba_restore_snapshot",
                    Message = $"Đã khôi phục mã VBA gốc của module '{snapshot.ModuleName}' ({(int)codeMod.CountOfLines} dòng)."
                };
            }
            catch (Exception ex)
            {
                return BuildActionExceptionResult(hostName, "vba_restore_snapshot", ex);
            }
        }

        private static (dynamic? VbProject, VbaProjectScanResult ErrorInfo) TryOpenVbProject(Func<object?> getContainer)
        {
            object? rawContainer;
            try
            {
                rawContainer = getContainer();
            }
            catch (Exception ex)
            {
                return (null, BuildScanExceptionResult(string.Empty, ex));
            }

            if (rawContainer == null)
            {
                return (null, new VbaProjectScanResult
                {
                    Success = false,
                    ErrorType = "NO_ACTIVE_DOCUMENT",
                    Error = "Chưa có tệp Excel hoặc Word nào đang mở."
                });
            }

            try
            {
                dynamic container = rawContainer;
                dynamic vbProject = container.VBProject;
                int protection = (int)vbProject.Protection;
                if (protection == VbextPpLocked)
                {
                    return (null, new VbaProjectScanResult
                    {
                        Success = false,
                        IsLocked = true,
                        ErrorType = "VBA_PROJECT_LOCKED",
                        Error = "Dự án VBA đang được khóa bảo vệ bằng mật khẩu (VBA Project is locked). Tool không tự bẻ khóa mật khẩu.",
                        Recommendation = "Mở khóa VBA Project trong cửa sổ Alt+F11 trước khi đọc hoặc chỉnh sửa."
                    });
                }

                // Force enumeration of VBComponents.Count to trigger any lazy Trust Center block immediately.
                _ = (int)vbProject.VBComponents.Count;
                return (vbProject, new VbaProjectScanResult { Success = true });
            }
            catch (Exception ex)
            {
                return (null, BuildScanExceptionResult(string.Empty, ex));
            }
        }

        private static dynamic? FindComponent(dynamic components, string moduleName)
        {
            var target = (moduleName ?? string.Empty).Trim();
            int count = (int)components.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic comp = components.Item(i);
                string name = (string)comp.Name;
                if (string.Equals(name, target, StringComparison.OrdinalIgnoreCase))
                {
                    return comp;
                }
            }
            return null;
        }

        private static string MapComponentType(int typeCode) => typeCode switch
        {
            VbextCtStdModule => "StandardModule",
            VbextCtClassModule => "ClassModule",
            VbextCtMsForm => "MSForm",
            VbextCtDocument => "Document",
            _ => "Unknown"
        };

        private static List<string> ExtractProcedureNames(string code)
        {
            var list = new List<string>();
            if (string.IsNullOrWhiteSpace(code)) return list;
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var line in code.Split('\n'))
            {
                var m = ProcedureHeaderRegex.Match(line);
                if (m.Success)
                {
                    var name = m.Groups[1].Value;
                    if (seen.Add(name))
                    {
                        list.Add(name);
                    }
                }
            }
            return list;
        }

        private static string NormalizeLineEndingsForDisplay(string? text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            return text!.Replace("\r\n", "\n").Replace("\r", "\n").TrimEnd('\n');
        }

        private static string PrepareCodeForVbe(string? code)
        {
            if (string.IsNullOrWhiteSpace(code)) return string.Empty;
            var stripped = LeadingAttributeRegex.Replace(code!, string.Empty);
            stripped = stripped.Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", "\r\n");
            return stripped.TrimEnd('\r', '\n');
        }

        private static string SanitizeModuleName(string raw)
        {
            var cleaned = Regex.Replace(raw ?? string.Empty, @"[^A-Za-z0-9_]", "_").Trim('_');
            if (cleaned.Length > 31) cleaned = cleaned.Substring(0, 31);
            return ValidVbaIdentifierRegex.IsMatch(cleaned) ? cleaned : string.Empty;
        }

        private static string? SafeGetString(Func<string?> getter)
        {
            try { return getter(); } catch { return null; }
        }

        private static bool IsTrustCenterVbaAccessDenied(Exception ex)
        {
            if (ex is UnauthorizedAccessException) return true;
            if (ex is COMException comEx && comEx.ErrorCode == unchecked((int)0x800A03EC))
            {
                var msg = (comEx.Message ?? string.Empty).ToLowerInvariant();
                if (msg.Contains("programmatic access") ||
                    msg.Contains("visual basic project") ||
                    msg.Contains("not trusted") ||
                    msg.Contains("truy cập"))
                {
                    return true;
                }
                return true; // 0x800A03EC on VBProject is almost always Trust Access denied
            }

            var text = (ex.Message ?? string.Empty).ToLowerInvariant();
            return text.Contains("programmatic access") ||
                   text.Contains("visual basic project is not trusted") ||
                   text.Contains("trust access");
        }

        private static VbaProjectScanResult BuildScanExceptionResult(string hostName, Exception ex)
        {
            if (IsTrustCenterVbaAccessDenied(ex))
            {
                return new VbaProjectScanResult
                {
                    Success = false,
                    Host = hostName,
                    TrustAccessRequired = true,
                    ErrorType = "TRUST_ACCESS_REQUIRED",
                    Error = "Office đang chặn quyền đọc/ghi dự án VBA (Trust access to the VBA project object model chưa được bật).",
                    Recommendation = TrustGuidance
                };
            }

            return new VbaProjectScanResult
            {
                Success = false,
                Host = hostName,
                ErrorType = "VBA_COM_ERROR",
                Error = ex.Message
            };
        }

        private static HostActionResult BuildActionExceptionResult(string hostName, string action, Exception ex)
        {
            var scanErr = BuildScanExceptionResult(hostName, ex);
            return new HostActionResult
            {
                Success = false,
                Host = hostName,
                Action = action,
                ErrorType = scanErr.ErrorType,
                Error = scanErr.Error,
                Recommendation = scanErr.Recommendation
            };
        }
    }
}

using System;
using System.Collections.Generic;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace AiOffice.Core.Schema
{
    public sealed class FormulaValidationResult
    {
        public bool IsValid { get; set; }
        public string? Formula { get; set; }
        public string? Error { get; set; }
    }

    public sealed class MermaidValidationResult
    {
        public bool Valid { get; set; }
        public string? Code { get; set; }
        public string? Svg { get; set; }
        public string? Error { get; set; }
    }

    public sealed class ActionValidationResult
    {
        public bool Valid { get; set; }
        public JsonElement Action { get; set; }
        public string? ActionType { get; set; }
        public string? Error { get; set; }
    }

    public sealed class ParsedAiPayload
    {
        public string Message { get; set; } = string.Empty;
        public bool HasActions { get; set; }
        public List<JsonElement> Actions { get; set; } = new List<JsonElement>();
        public List<string> ValidationErrors { get; set; } = new List<string>();
    }

    /// <summary>
    /// Validates AI actions, Excel 2019 formulas, and Mermaid diagrams.
    /// Direct port of src/actionSchema.js.
    /// </summary>
    public static class ActionSchemaValidator
    {
        public const int MaxActions = 20;
        public const int MaxTextLength = 50000;
        public const int MaxExcelRows = 200;
        public const int MaxExcelCols = 30;
        public const int MaxMermaidSourceChars = 25000;
        public const int MaxMermaidSvgChars = 500000;

        public static readonly HashSet<string> AllowedActionTypes = new HashSet<string>(StringComparer.Ordinal)
        {
            "rebuild_formatted_document",
            "edit_document_content",
            "replaceDocument",
            "replaceSelection",
            "insertAfterSelection",
            "replaceExactMatch",
            "formatSelection",
            "standardizeFormatting",
            "updateExcelRange",
            "writeFormulaPlan",
            "insertExcelColumn",
            "setDataValidation",
            "insertProcessDiagram",
            "insertMermaidDiagram",
            "insertImage"
        };

        private static readonly Dictionary<string, string> ActionTypeAliases = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["rebuild_formatted_document"] = "rebuild_formatted_document",
            ["rebuildFormattedDocument"] = "rebuild_formatted_document",
            ["edit_document_content"] = "edit_document_content",
            ["editDocumentContent"] = "edit_document_content",
            ["rewrite_document"] = "replaceDocument",
            ["replace_document"] = "replaceDocument",
            ["replaceDocument"] = "replaceDocument",
            ["replace_selection"] = "replaceSelection",
            ["replaceSelection"] = "replaceSelection",
            ["insert_after_selection"] = "insertAfterSelection",
            ["insertAfterSelection"] = "insertAfterSelection",
            ["replace_exact_match"] = "replaceExactMatch",
            ["replaceExactMatch"] = "replaceExactMatch",
            ["format_selection"] = "formatSelection",
            ["formatSelection"] = "formatSelection",
            ["standardize_formatting"] = "standardizeFormatting",
            ["standardizeFormatting"] = "standardizeFormatting",
            ["update_excel_range"] = "updateExcelRange",
            ["updateExcelRange"] = "updateExcelRange",
            ["write_formula_plan"] = "writeFormulaPlan",
            ["writeFormulaPlan"] = "writeFormulaPlan",
            ["insert_excel_column"] = "insertExcelColumn",
            ["insertExcelColumn"] = "insertExcelColumn",
            ["set_data_validation"] = "setDataValidation",
            ["setDataValidation"] = "setDataValidation",
            ["insert_process_diagram"] = "insertProcessDiagram",
            ["insertProcessDiagram"] = "insertProcessDiagram",
            ["insert_mermaid_diagram"] = "insertMermaidDiagram",
            ["insertMermaidDiagram"] = "insertMermaidDiagram",
            ["insert_image"] = "insertImage",
            ["insertImage"] = "insertImage"
        };

        private static readonly string[] DangerousFormulaFunctions =
        {
            "WEBSERVICE", "FILTERXML", "HYPERLINK", "CALL", "REGISTER",
            "EXEC", "CMD", "SHELL", "POWERSHELL", "MSHTA", "REG"
        };

        private static readonly string[] UnsupportedExcel2019Functions =
        {
            "XLOOKUP", "XMATCH", "FILTER", "SORT", "SORTBY", "UNIQUE",
            "SEQUENCE", "RANDARRAY", "LAMBDA", "LET", "MAP", "REDUCE",
            "SCAN", "MAKEARRAY", "BYROW", "BYCOL", "CHOOSEROWS", "CHOOSECOLS",
            "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "TAKE", "DROP", "EXPAND"
        };

        private static readonly string[] MermaidAllowedStarts =
        {
            "flowchart", "graph", "sequencediagram", "classdiagram",
            "statediagram", "erdiagram", "gantt", "journey", "pie", "mindmap", "timeline"
        };

        public static string NormalizeActionType(string? rawType)
        {
            if (string.IsNullOrWhiteSpace(rawType)) return string.Empty;
            var key = rawType!.Trim();
            return ActionTypeAliases.TryGetValue(key, out var mapped) ? mapped : key;
        }

        public static FormulaValidationResult ValidateSafeFormula(string? formula)
        {
            if (string.IsNullOrWhiteSpace(formula))
            {
                return new FormulaValidationResult { IsValid = false, Error = "Công thức không được để trống." };
            }

            var trimmed = formula!.Trim();
            if (!trimmed.StartsWith("=", StringComparison.Ordinal))
            {
                return new FormulaValidationResult { IsValid = false, Error = "Công thức bắt buộc phải bắt đầu bằng dấu '='." };
            }

            if (trimmed.Contains("|"))
            {
                return new FormulaValidationResult
                {
                    IsValid = false,
                    Error = "Công thức chứa ký tự pipeline/shell nguy hiểm bị hệ thống chặn."
                };
            }

            foreach (var fn in DangerousFormulaFunctions)
            {
                if (Regex.IsMatch(trimmed, $@"\b{fn}\s*\(", RegexOptions.IgnoreCase))
                {
                    return new FormulaValidationResult
                    {
                        IsValid = false,
                        Error = $"Công thức chứa hàm hoặc ký tự nguy hiểm ({fn}) bị hệ thống chặn vì lý do bảo mật."
                    };
                }
            }

            if (Regex.IsMatch(trimmed, @"\[[^\]]+\.xls[xm]?\]", RegexOptions.IgnoreCase) ||
                Regex.IsMatch(trimmed, @"https?://|ftp://|\\\\[a-zA-Z0-9_.-]+\\", RegexOptions.IgnoreCase))
            {
                return new FormulaValidationResult
                {
                    IsValid = false,
                    Error = "Công thức không được phép tham chiếu tới file ngoài hoặc đường dẫn mạng."
                };
            }

            foreach (var fn in UnsupportedExcel2019Functions)
            {
                if (Regex.IsMatch(trimmed, $@"\b{fn}\s*\(", RegexOptions.IgnoreCase))
                {
                    return new FormulaValidationResult
                    {
                        IsValid = false,
                        Error = $"Hàm {fn} chỉ có trên Office 365/2021+. Hệ thống yêu cầu công thức tương thích Office 2019 (hãy dùng INDEX/MATCH, VLOOKUP, SUMIFS, COUNTIFS...)."
                    };
                }
            }

            return new FormulaValidationResult { IsValid = true, Formula = trimmed };
        }

        public static MermaidValidationResult ValidateMermaidInput(string? code)
        {
            if (string.IsNullOrWhiteSpace(code))
            {
                return new MermaidValidationResult { Valid = false, Error = "Mã Mermaid trống." };
            }

            var trimmed = code!.Trim();
            if (trimmed.Length > MaxMermaidSourceChars)
            {
                return new MermaidValidationResult
                {
                    Valid = false,
                    Error = $"Mã Mermaid quá dài (tối đa {MaxMermaidSourceChars} ký tự)."
                };
            }

            if (Regex.IsMatch(trimmed, @"<script|javascript:|onerror\s*=|onload\s*=|onclick\s*=", RegexOptions.IgnoreCase))
            {
                return new MermaidValidationResult
                {
                    Valid = false,
                    Error = "Mã Mermaid chứa cú pháp hoặc kịch bản không an toàn."
                };
            }

            var firstNonEmptyLine = string.Empty;
            foreach (var rawLine in trimmed.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var line = rawLine.Trim();
                if (line.Length == 0 || line.StartsWith("%%", StringComparison.Ordinal)) continue;
                firstNonEmptyLine = line;
                break;
            }

            var startsOk = false;
            foreach (var prefix in MermaidAllowedStarts)
            {
                if (firstNonEmptyLine.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    startsOk = true;
                    break;
                }
            }

            if (!startsOk)
            {
                return new MermaidValidationResult
                {
                    Valid = false,
                    Error = "Không nhận diện được loại biểu đồ Mermaid hợp lệ (flowchart, graph, sequenceDiagram, gantt...)."
                };
            }

            return new MermaidValidationResult { Valid = true, Code = trimmed };
        }

        public static MermaidValidationResult ValidateRenderedMermaidSvg(string? svg)
        {
            if (string.IsNullOrWhiteSpace(svg))
            {
                return new MermaidValidationResult { Valid = false, Error = "Chuỗi SVG rỗng." };
            }

            var trimmed = svg!.Trim();
            if (trimmed.Length > MaxMermaidSvgChars)
            {
                return new MermaidValidationResult
                {
                    Valid = false,
                    Error = $"SVG quá lớn (tối đa {MaxMermaidSvgChars} ký tự)."
                };
            }

            if (!trimmed.StartsWith("<svg", StringComparison.OrdinalIgnoreCase))
            {
                return new MermaidValidationResult { Valid = false, Error = "Dữ liệu không phải thẻ <svg> hợp lệ." };
            }

            if (Regex.IsMatch(trimmed, @"<script[\s>]|javascript:|on[a-z]+\s*=|<foreignObject", RegexOptions.IgnoreCase))
            {
                return new MermaidValidationResult
                {
                    Valid = false,
                    Error = "SVG chứa phần tử hoặc thuộc tính bị chặn để đảm bảo an toàn."
                };
            }

            return new MermaidValidationResult { Valid = true, Svg = trimmed };
        }

        public static string? ExtractJsonFromText(string? rawText)
        {
            if (string.IsNullOrWhiteSpace(rawText)) return null;
            var text = rawText!.Trim();

            var fenceMatch = Regex.Match(text, @"```(?:json)?\s*([\s\S]*?)```", RegexOptions.IgnoreCase);
            if (fenceMatch.Success)
            {
                var inside = fenceMatch.Groups[1].Value.Trim();
                if (inside.StartsWith("{", StringComparison.Ordinal) || inside.StartsWith("[", StringComparison.Ordinal))
                {
                    return inside;
                }
            }

            var firstBrace = text.IndexOf('{');
            var lastBrace = text.LastIndexOf('}');
            if (firstBrace != -1 && lastBrace > firstBrace)
            {
                var sub = text.Substring(firstBrace, lastBrace - firstBrace + 1);
                if (sub.IndexOf("\"actions\"", StringComparison.Ordinal) >= 0 ||
                    sub.IndexOf("\"message\"", StringComparison.Ordinal) >= 0 ||
                    sub.IndexOf("\"reply\"", StringComparison.Ordinal) >= 0 ||
                    sub.IndexOf("\"type\"", StringComparison.Ordinal) >= 0)
                {
                    return sub;
                }
            }

            return null;
        }

        public static string SanitizeJsonString(string rawJson)
        {
            if (string.IsNullOrEmpty(rawJson)) return rawJson;
            var sb = new StringBuilder(rawJson.Length + 32);
            var inString = false;
            var escape = false;

            foreach (var ch in rawJson)
            {
                if (escape)
                {
                    sb.Append(ch);
                    escape = false;
                    continue;
                }
                if (ch == '\\')
                {
                    sb.Append(ch);
                    escape = true;
                    continue;
                }
                if (ch == '"')
                {
                    inString = !inString;
                    sb.Append(ch);
                    continue;
                }
                if (inString)
                {
                    if (ch == '\n') { sb.Append("\\n"); continue; }
                    if (ch == '\r') { sb.Append("\\r"); continue; }
                    if (ch == '\t') { sb.Append("\\t"); continue; }
                }
                sb.Append(ch);
            }
            return sb.ToString();
        }

        public static ActionValidationResult ValidateAction(JsonElement actionElement)
        {
            if (actionElement.ValueKind != JsonValueKind.Object)
            {
                return new ActionValidationResult { Valid = false, Error = "Action không phải object JSON hợp lệ." };
            }

            if (!actionElement.TryGetProperty("type", out var typeProp) || typeProp.ValueKind != JsonValueKind.String)
            {
                return new ActionValidationResult { Valid = false, Error = "Action thiếu thuộc tính 'type'." };
            }

            var normalizedType = NormalizeActionType(typeProp.GetString());
            if (!AllowedActionTypes.Contains(normalizedType))
            {
                return new ActionValidationResult
                {
                    Valid = false,
                    ActionType = normalizedType,
                    Error = $"Loại hành động không hợp lệ: '{normalizedType}'."
                };
            }

            switch (normalizedType)
            {
                case "rebuild_formatted_document":
                    var hasBlocks = actionElement.TryGetProperty("blocks", out var blocksProp) &&
                                    blocksProp.ValueKind == JsonValueKind.Array &&
                                    blocksProp.GetArrayLength() > 0;
                    var hasBase64 = HasNonEmptyString(actionElement, "base64");
                    var hasText = HasNonEmptyString(actionElement, "text") || HasNonEmptyString(actionElement, "content");
                    if (!hasBlocks && !hasBase64 && !hasText)
                    {
                        return new ActionValidationResult { Valid = false, ActionType = normalizedType, Error = "rebuild_formatted_document yêu cầu 'blocks', 'text' hoặc 'base64'." };
                    }
                    break;

                case "edit_document_content":
                    var mode = GetStringOrNull(actionElement, "mode") ?? "replaceSelection";
                    if (mode != "formatSelection" &&
                        !HasNonEmptyString(actionElement, "newText") &&
                        !HasNonEmptyString(actionElement, "text") &&
                        !HasNonEmptyString(actionElement, "replaceText"))
                    {
                        return new ActionValidationResult { Valid = false, ActionType = normalizedType, Error = "edit_document_content thiếu nội dung thay thế." };
                    }
                    break;

                case "replaceDocument":
                case "replaceSelection":
                    if (!HasNonEmptyString(actionElement, "newText") && !HasNonEmptyString(actionElement, "text"))
                    {
                        return new ActionValidationResult { Valid = false, ActionType = normalizedType, Error = $"{normalizedType} thiếu 'newText' hoặc 'text'." };
                    }
                    break;

                case "insertAfterSelection":
                    if (!HasNonEmptyString(actionElement, "text") && !HasNonEmptyString(actionElement, "newText"))
                    {
                        return new ActionValidationResult { Valid = false, ActionType = normalizedType, Error = "insertAfterSelection thiếu 'text'." };
                    }
                    break;

                case "replaceExactMatch":
                    if (!HasNonEmptyString(actionElement, "findText"))
                    {
                        return new ActionValidationResult { Valid = false, ActionType = normalizedType, Error = "replaceExactMatch thiếu 'findText'." };
                    }
                    break;

                case "updateExcelRange":
                    if (!actionElement.TryGetProperty("values", out var vals) || vals.ValueKind != JsonValueKind.Array)
                    {
                        return new ActionValidationResult { Valid = false, ActionType = normalizedType, Error = "updateExcelRange thiếu mảng 'values'." };
                    }
                    if (vals.GetArrayLength() > MaxExcelRows)
                    {
                        return new ActionValidationResult { Valid = false, ActionType = normalizedType, Error = $"updateExcelRange vượt quá {MaxExcelRows} dòng." };
                    }
                    foreach (var row in vals.EnumerateArray())
                    {
                        if (row.ValueKind == JsonValueKind.Array && row.GetArrayLength() > MaxExcelCols)
                        {
                            return new ActionValidationResult { Valid = false, ActionType = normalizedType, Error = $"updateExcelRange vượt quá {MaxExcelCols} cột." };
                        }
                    }
                    break;

                case "writeFormulaPlan":
                case "insertExcelColumn":
                    var formula = GetStringOrNull(actionElement, "formulasR1C1") ?? GetStringOrNull(actionElement, "formula");
                    if (!string.IsNullOrWhiteSpace(formula))
                    {
                        var check = ValidateSafeFormula(formula);
                        if (!check.IsValid)
                        {
                            return new ActionValidationResult { Valid = false, ActionType = normalizedType, Error = check.Error };
                        }
                    }
                    else if (normalizedType == "writeFormulaPlan")
                    {
                        return new ActionValidationResult { Valid = false, ActionType = normalizedType, Error = "writeFormulaPlan thiếu công thức 'formulasR1C1' hoặc 'formula'." };
                    }
                    break;

                case "insertMermaidDiagram":
                    var mermaid = GetStringOrNull(actionElement, "mermaidCode") ?? GetStringOrNull(actionElement, "code");
                    var mCheck = ValidateMermaidInput(mermaid);
                    if (!mCheck.Valid)
                    {
                        return new ActionValidationResult { Valid = false, ActionType = normalizedType, Error = mCheck.Error };
                    }
                    break;

                case "insertImage":
                    if (!HasNonEmptyString(actionElement, "imageBase64"))
                    {
                        return new ActionValidationResult { Valid = false, ActionType = normalizedType, Error = "insertImage thiếu 'imageBase64'." };
                    }
                    break;
            }

            return new ActionValidationResult { Valid = true, Action = actionElement, ActionType = normalizedType };
        }

        public static ParsedAiPayload ParseAiResponse(string? rawText)
        {
            if (string.IsNullOrWhiteSpace(rawText))
            {
                return new ParsedAiPayload { Message = string.Empty, HasActions = false };
            }

            var candidate = ExtractJsonFromText(rawText);
            if (!string.IsNullOrEmpty(candidate))
            {
                try
                {
                    using var doc = JsonDocument.Parse(SanitizeJsonString(candidate!));
                    var root = doc.RootElement;
                    if (root.ValueKind == JsonValueKind.Object)
                    {
                        var msg = GetStringOrNull(root, "message") ?? GetStringOrNull(root, "reply") ?? string.Empty;
                        var validActions = new List<JsonElement>();
                        var errors = new List<string>();

                        if (root.TryGetProperty("actions", out var actionsEl) && actionsEl.ValueKind == JsonValueKind.Array)
                        {
                            var count = 0;
                            foreach (var act in actionsEl.EnumerateArray())
                            {
                                if (count >= MaxActions) break;
                                count++;
                                var check = ValidateAction(act);
                                if (check.Valid)
                                {
                                    validActions.Add(act.Clone());
                                }
                                else if (!string.IsNullOrEmpty(check.Error))
                                {
                                    errors.Add(check.Error!);
                                }
                            }
                        }
                        else if (root.TryGetProperty("type", out _))
                        {
                            var check = ValidateAction(root);
                            if (check.Valid)
                            {
                                validActions.Add(root.Clone());
                            }
                            else if (!string.IsNullOrEmpty(check.Error))
                            {
                                errors.Add(check.Error!);
                            }
                        }

                        if (validActions.Count > 0 || !string.IsNullOrEmpty(msg) || errors.Count > 0)
                        {
                            return new ParsedAiPayload
                            {
                                Message = msg,
                                HasActions = validActions.Count > 0,
                                Actions = validActions,
                                ValidationErrors = errors
                            };
                        }
                    }
                }
                catch
                {
                    // Fall through to plain chat text
                }
            }

            return new ParsedAiPayload
            {
                Message = rawText!.Trim(),
                HasActions = false
            };
        }

        private static bool HasNonEmptyString(JsonElement obj, string propName)
        {
            var str = GetStringOrNull(obj, propName);
            return !string.IsNullOrWhiteSpace(str);
        }

        private static string? GetStringOrNull(JsonElement obj, string propName)
        {
            if (obj.TryGetProperty(propName, out var el) && el.ValueKind == JsonValueKind.String)
            {
                return el.GetString();
            }
            return null;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using AiOffice.Core.Gateway;

namespace AiOffice.Core.Agent
{
    internal static class OfficeToolProjection
    {
        private static readonly string[] Inspect = { "scan_workspace", "inspect_range", "capture_visual_preview" };
        private static readonly string[] Source = { "list_open_office_documents", "read_open_office_document",
            "list_open_excel_workbooks", "read_open_excel_workbook" };
        internal static readonly string[] ConditionalFields =
        {
            "host", "sheetName", "targetAddress", "conditionalFormatType", "conditionalFormula1",
            "conditionalFormula2", "conditionalFillColor"
        };
        private static readonly string[] ConditionalKinds =
        {
            "blank", "greaterThan", "lessThan", "equal", "between", "textContains", "textEquals", "duplicateValues"
        };

        private static bool Matches(string text, string pattern) =>
            Regex.IsMatch(text, pattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static bool ConditionalOnly(string host, string goal) => host == "excel" &&
            Matches(goal, @"\b(?:tô(?:\s+màu)?|định dạng có điều kiện|conditional formatting|highlight)\b") &&
            Matches(goal, @"\b(?:chỉ\s+tô|cảnh báo|ô thiếu|ô trống|mã lệch|trùng|điều kiện|conditional formatting|highlight)\b") &&
            !Matches(goal, @"\b(?:pivot|biểu đồ|vẽ đồ thị|xóa dòng|xoá dòng|xóa cột|auto\s*fit|freeze panes|tạo (?:bảng|sheet)|đổi font|đổi độ rộng|lọc theo|sửa (?:giá trị|dữ liệu|số liệu|ô)|nhập|điền dữ liệu|chèn dữ liệu)\b");

        internal static bool SelectedParagraph(string host, string goal) =>
            host == "word" && Matches(goal, @"\b(?:sửa|chỉnh sửa|viết lại)\s+(?:một\s+)?đoạn\s+(?:đang\s+)?(?:bôi đen|chọn)\b");

        internal static bool ExplicitWordRebuild(string goal) =>
            Matches(goal, @"\b(?:dựng lại|làm lại|thay thế|soạn lại|tạo lại|ghi đè|rebuild|replace)\s+(?:toàn bộ\s+|cả\s+|whole\s+)?(?:file|tài liệu|văn bản|document)\b");

        internal static List<AiToolDefinition> Select(string host, string goal, bool write, bool scopedFill,
            bool canReadCommonSource, List<AiToolDefinition> legacy)
        {
            var wanted = new HashSet<string>(Inspect, StringComparer.Ordinal);
            bool conditional = write && ConditionalOnly(host, goal);
            var external = Matches(goal, @"\b(?:đối chiếu|workbook khác|hai workbook|sổ khác|file khác|liệt kê.*đang mở)\b");
            var chart = Matches(goal, @"\b(?:biểu đồ|chart|dashboard|đồ thị)\b");
            var pivot = Matches(goal, @"\b(?:pivot|tổng hợp|thống kê)\b");
            var paragraph = host == "word" && Matches(goal, @"\b(?:sửa|chỉnh sửa|viết lại)\s+(?:một\s+)?đoạn\b");
            var audit = host == "excel" && !write && Matches(goal, @"\b(?:lỗi công thức|ô thiếu|mã trùng|chất lượng|dữ liệu bẩn)\b");
            if (!conditional && !external && !chart && !pivot && !paragraph && !scopedFill && !audit) return legacy;
            if (conditional) wanted.Add("apply_styling");
            if (external)
            {
                foreach (var name in Source.Take(host == "excel" || !canReadCommonSource ? 4 : 2)) wanted.Add(name);
                wanted.Add("reconcile_excel_tables");
            }
            if (chart && write) wanted.Add(host == "excel" ? "insert_excel_chart" : "insert_word_chart");
            if (pivot && write && host == "excel") wanted.Add("insert_excel_pivot");
            if (paragraph) wanted.Add("edit_word_paragraphs");
            if (scopedFill && write) wanted.Add("write_range_data");
            // Keep explicit, gated permissions and preserve compound requests outside the known operations.
            if (legacy.Any(tool => tool.Function.Name == "web_lookup" || tool.Function.Name.EndsWith("_vba_module", StringComparison.Ordinal)) ||
                Matches(goal, @"\b(?:trộn thư|dựng lại|toàn bộ tài liệu|xóa sheet|xóa cột|xóa hàng|sơ đồ|mật khẩu|smartart)\b") ||
                Matches(goal, @"\b(?:rồi|sau đó|và)\s+(?:điền|nhập|chèn|viết|sửa|đặt|lưu|xuất|xóa|tính)\b") && !paragraph)
                return legacy;

            return legacy.Where(tool => wanted.Contains(tool.Function.Name)).ToList();
        }

        internal static AiToolDefinition ProjectConditional(AiToolDefinition tool)
        {
            var json = JsonNode.Parse(tool.Function.Parameters.GetRawText())!.AsObject();
            var props = json["properties"]!.AsObject();
            foreach (var name in props.Select(property => property.Key).ToList())
                if (!ConditionalFields.Contains(name)) props.Remove(name);
            props["host"]!["enum"] = JsonSerializer.SerializeToNode(new[] { "excel" });
            props["conditionalFormatType"]!["enum"] = JsonSerializer.SerializeToNode(ConditionalKinds);
            var required = json["required"]!.AsArray();
            required.Add("targetAddress");
            required.Add("conditionalFormatType");
            return new AiToolDefinition { Type = tool.Type, Function = new AiToolFunctionSchema
                {
                    Name = tool.Function.Name, Description = "Thêm quy tắc định dạng có điều kiện Excel trong vùng chỉ định.",
                    Parameters = JsonSerializer.SerializeToElement(json)
                } };
        }

        internal static AiToolDefinition ProjectBlankFormatting(AiToolDefinition tool)
        {
            var write = tool.Function.Name == "apply_styling";
            var schema = JsonNode.Parse((write ? ProjectConditional(tool) : tool).Function.Parameters.GetRawText())!.AsObject();
            var properties = schema["properties"]!.AsObject();
            var permitted = write ? new[] { "host", "targetAddress", "sheetName", "conditionalFormatType", "conditionalFillColor" } :
                new[] { "host", "targetAddress", "sheetName" };
            foreach (var field in properties.Select(property => property.Key).ToArray())
                if (!permitted.Contains(field)) properties.Remove(field);
            if (write) properties["conditionalFormatType"]!["enum"] = new JsonArray((JsonNode?)"blank");
            schema["required"] = write
                ? new JsonArray((JsonNode?)"host", (JsonNode?)"targetAddress", (JsonNode?)"conditionalFormatType")
                : new JsonArray((JsonNode?)"host", (JsonNode?)"targetAddress");
            return new AiToolDefinition
            {
                Type = tool.Type,
                Function = new AiToolFunctionSchema { Name = tool.Function.Name,
                    Description = write ? "Tô ô trống bằng một quy tắc Excel." : "Kiểm tra vùng Excel đã yêu cầu.",
                    Parameters = JsonSerializer.SerializeToElement(schema) }
            };
        }

        internal static bool ValidBlankArguments(string tool, JsonElement args, string address, string? sheet)
        {
            string? StringField(string name) => args.TryGetProperty(name, out var value) &&
                value.ValueKind == JsonValueKind.String ? value.GetString() : null;
            if (args.TryGetProperty("host", out _) && !string.Equals(StringField("host"), "excel", StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(StringField("targetAddress")?.Replace("$", ""), address, StringComparison.OrdinalIgnoreCase) ||
                (args.TryGetProperty("sheetName", out var suppliedSheet) &&
                 (suppliedSheet.ValueKind != JsonValueKind.String || !string.IsNullOrWhiteSpace(suppliedSheet.GetString()) &&
                  !string.Equals(suppliedSheet.GetString()?.Trim(), sheet, StringComparison.OrdinalIgnoreCase))))
                return false;
            return tool == "apply_styling" ? ValidConditionalArguments(args) &&
                string.Equals(StringField("conditionalFormatType"), "blank", StringComparison.OrdinalIgnoreCase) &&
                !args.TryGetProperty("conditionalFormula1", out _) && !args.TryGetProperty("conditionalFormula2", out _)
                : args.EnumerateObject().All(property => property.Name is "host" or "sheetName" or "targetAddress");
        }

        internal static bool ValidConditionalArguments(JsonElement args)
        {
            return args.EnumerateObject().All(property => ConditionalFields.Contains(property.Name)) &&
                args.TryGetProperty("conditionalFormatType", out var type) && type.ValueKind == JsonValueKind.String &&
                ConditionalKinds.Contains(type.GetString(), StringComparer.OrdinalIgnoreCase) &&
                args.TryGetProperty("targetAddress", out var address) && address.ValueKind == JsonValueKind.String &&
                Matches(address.GetString() ?? "", @"^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?$");
        }
    }
}

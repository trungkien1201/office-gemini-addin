using System;
using System.Text.RegularExpressions;

namespace AiOffice.Core.Agent
{
    internal enum OfficeRequestMode { Read, Draft, Write }

    internal static class AgentSourceIntent
    {
        private const RegexOptions IgnoreCase = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;
        internal const string EditVerbs = @"\b(?:sửa|chỉnh|định dạng|soạn|viết|thay thế|chèn|dán|tạo|cập nhật|điền|chuẩn hóa|nhập|ghi|thêm|bỏ|tô|căn|kẻ|tổng hợp|gộp|hợp nhất|vẽ|trộn thư|làm sạch|xóa|di chuyển|kết nối|bố trí|sắp\s*(?:xếp|lại)|đổi|đặt|áp dụng|xuất|lưu|export|save|format|consolidat\w*|merge|create|insert|update|edit|draw|move|delete|build|replace)\b";
        private const string Courtesy = @"(?:(?:hãy|vui lòng|giúp tôi|please|tôi muốn|tôi cần|bạn hãy|cho tôi|xin)\s+)*";
        private const string Destination = @"(?:word|excel|mẫu|tệp|file|tài liệu|bảng|sheet|ô|workbook|document)";
        private const string FillDestination = @"\b(?:điền|chèn|ghi|dán|nhập|đưa)\s+(?:nội dung\s+)?vào\s+" + Destination + @"\b";
        private const string TransferRequest = @"^" + Courtesy +
            @"(?:lấy|trích(?:\s*xuất)?|chép)\s+(?:dữ liệu|thông tin|nội dung|chữ|văn bản)\s+(?:trong|từ|theo)\s+(?:ảnh|file|tệp|pdf|tài liệu)\b[^?\r\n]*\s+" + FillDestination;
        private const string AdjacentTransfer = @"^(?:chuyển\s+(?:thành\s+)?(?:text|văn bản|chữ)|đọc\s+(?:ảnh|file|tệp|pdf))" +
            @"(?:\s+(?:này|đính kèm|từ\s+ảnh))?\s+" + FillDestination;
        private const string DocumentDestination = @"\b(?:vào|trong|trên|into|in|on)\s+" + Destination + @"\b";
        private const string DraftVerb = @"^(?:soạn(?:\s*thảo)?|viết(?:\s*lại)?|tạo\s+(?:bản nháp|nội dung|giáo án|báo cáo|email|văn bản)|draft|write|create\s+(?:a\s+)?(?:draft|lesson plan|report|email))\b";
        private const string DraftDestination = @"\b(?:(?:vào|into)\s+|(?:ngay|trực tiếp)\s+(?:trong|trên|vào)\s+)" + Destination + @"\b";
        private const string Descriptive = @"\b(?:hướng dẫn|quy trình|cách|có cần|có nên|có thể|mô tả|dự kiến|instructions?|how to)\b";
        private const string FollowUp = @"(?<boundary>[,;.!?\r\n]\s*)?\b(?<link>rồi|sau đó|then|và|and)\b\s*,?\s*";
        private const string ReadVerb = @"^(?:đọc|xem|kiểm tra|rà soát|trích|lấy|tóm tắt|phân tích|chép|read|extract|check)\b";
        private const string OnlyRead = @"^" + Courtesy + @"(?:chỉ|chỉ cần|chỉ muốn|only|just)\s+" + Courtesy +
            @"(?:đọc|xem|kiểm tra|rà soát|trích(?:\s*xuất)?|phân tích|tóm tắt|chép|read|check|extract|summari[sz]e)\b";

        internal static OfficeRequestMode Classify(string? goal)
        {
            var request = (goal ?? string.Empty).Trim();
            if (Regex.IsMatch(request, OnlyRead, IgnoreCase))
                return OfficeRequestMode.Read;
            if (Regex.IsMatch(request, @"^" + Courtesy + @"(?:không(?: được| cần| muốn)?|đừng|chớ|do not|don't|never)\s+" + EditVerbs, IgnoreCase))
                return OfficeRequestMode.Read;

            // Quoted examples, code and quoted Office instructions are input data, never edit clauses.
            request = WithoutQuotedText(request);
            if (Regex.IsMatch(request, @"\b(?:không(?:\s+cần|\s+được)?|đừng)\s+(?:sửa(?:\s+đổi)?|chỉnh(?:\s+sửa)?|ghi(?:\s+vào)?|thay đổi)\s+(?:gì|nội dung\s+(?:file|tài liệu)|" + Destination + @")\b", IgnoreCase))
                return OfficeRequestMode.Read;
            if (Regex.IsMatch(request, @"^" + Courtesy +
                @"(?:hướng dẫn|giải thích|chỉ cách|cho tôi biết cách|làm sao để|làm thế nào để|cách|tại sao|vì sao|how to|how do|show me how)\b", IgnoreCase))
                return OfficeRequestMode.Read;

            var first = Regex.Replace(request, @"^" + Courtesy, "", IgnoreCase).Trim();
            first = Regex.Replace(first, @"^chỉ\s+(?=tô(?:\s+màu)?\s+(?:ô|dòng|cột|mã)\b)", "", IgnoreCase);
            if (Regex.IsMatch(first, AdjacentTransfer, IgnoreCase)) return OfficeRequestMode.Write;
            var links = Regex.Matches(first, FollowUp, IgnoreCase);
            var initial = links.Count == 0 ? first : first.Substring(0, links[0].Index).Trim();
            var describesAnAction = Regex.IsMatch(initial, Descriptive, IgnoreCase);
            var mode = ClassifyCommand(initial);
            if (mode == OfficeRequestMode.Write) return mode;
            if (Regex.IsMatch(initial, ReadVerb, IgnoreCase) && !describesAnAction &&
                Regex.IsMatch(request, TransferRequest, IgnoreCase))
                return OfficeRequestMode.Write;

            for (var i = 0; i < links.Count; i++)
            {
                var link = links[i];
                // Within a quoted or described procedure, a conjunction does not authorize a write.
                if (describesAnAction && (!link.Groups["boundary"].Success ||
                    Regex.IsMatch(link.Groups["link"].Value, @"^(?:và|and)$", IgnoreCase))) continue;
                var start = link.Index + link.Length;
                var end = i + 1 < links.Count ? links[i + 1].Index : first.Length;
                var clause = Regex.Replace(first.Substring(start, end - start), @"^" + Courtesy, "", IgnoreCase).Trim();
                var next = ClassifyCommand(clause);
                if (next == OfficeRequestMode.Write) return next;
                if (next == OfficeRequestMode.Draft) mode = next;
            }
            return mode;
        }

        private static OfficeRequestMode ClassifyCommand(string command)
        {
            if (Regex.IsMatch(command, ReadVerb, IgnoreCase) || IsGeneralQuestion(command))
                return OfficeRequestMode.Read;
            if (Regex.IsMatch(command, @"\b(?:trong chat|ra chat|ra đoạn chat|để tôi xem|for review)\b", IgnoreCase) &&
                !Regex.IsMatch(command, DocumentDestination, IgnoreCase))
                return OfficeRequestMode.Draft;
            if (Regex.IsMatch(command, DraftVerb, IgnoreCase))
            {
                if (!Regex.IsMatch(command, Descriptive, IgnoreCase) &&
                    (Regex.IsMatch(command, DraftDestination, IgnoreCase) || Regex.IsMatch(command, @"\b(?:macro|vba)\b", IgnoreCase)))
                    return OfficeRequestMode.Write;
                return OfficeRequestMode.Draft;
            }
            if (Regex.IsMatch(command, @"^tổng hợp\b", IgnoreCase) && !Regex.IsMatch(command, DraftDestination, IgnoreCase))
                return OfficeRequestMode.Read;
            if (Regex.IsMatch(command, @"^(?:tự động\s+)?" + EditVerbs, IgnoreCase) ||
                Regex.IsMatch(command, @"^đưa\s+(?:nội dung\s+)?vào\s+" + Destination + @"\b", IgnoreCase) ||
                Regex.IsMatch(command, @"^(?:tính|tính toán)\s+(?:giá trị\s+)?(?:cột|ô|vùng|cell|column|range)\b", IgnoreCase))
                return OfficeRequestMode.Write;

            return OfficeRequestMode.Read;
        }

        private static string WithoutQuotedText(string request) => Regex.Replace(request,
            @"\x60{3}[\s\S]*?\x60{3}|\x60[^\r\n\x60]*\x60|""[^""\r\n]*""|“[^”\r\n]*”|«[^»\r\n]*»|‘[^’\r\n]*’|'[^'\r\n]*'", " ");

        internal static bool RequestsWorkspaceScan(string? goal, string host)
        {
            var request = WithoutQuotedText(goal ?? "").Trim();
            if (IsGeneralQuestion(request) || RefersToAttachment(request)) return false;
            if (host == "word" && Regex.IsMatch(request, @"\b(?:bố cục|định dạng|layout|viền|header|footer|revision|comment|shape|smartart)\b", IgnoreCase) &&
                Regex.IsMatch(request, @"\b(?:kiểm tra|xem|đọc|rà soát|inspect|scan)\b", IgnoreCase)) return true;
            var scope = host == "excel"
                ? @"(?:workbook|sổ tính|mọi sheet|tất cả (?:các )?sheet|các sheet)"
                : @"(?:tài liệu|văn bản|file)(?:\s+word)?";
            if (host == "word" && !Regex.IsMatch(request, @"\b(?:toàn bộ|cả|cấu trúc)\b", IgnoreCase)) return false;
            return Regex.IsMatch(request, @"^" + Courtesy +
                @"(?:đọc|quét|phân tích|kiểm tra|rà soát|tóm tắt|inspect|scan)\s+(?:(?:cấu trúc|nội dung|bố cục|toàn bộ|cả|trong)\s+){0,4}" + scope + @"\b", IgnoreCase);
        }

        internal static bool UseWorkbookScan(string goal) => RequestsWorkspaceScan(goal, "excel");

        internal static bool RequestsReconciliation(string? goal) =>
            Regex.IsMatch(WithoutQuotedText(goal ?? "").Trim(), @"^" + Courtesy +
                @"(?:đối chiếu|so sánh|so khớp|reconcile|compare)\b", IgnoreCase);

        internal static bool RequestsOpenOfficeSource(string? goal, string host, string sourceApp)
        {
            var request = WithoutQuotedText(goal ?? "").Trim();
            if (IsGeneralQuestion(request) || Regex.IsMatch(request,
                @"\b(?:không(?:\s+(?:được|cần))?|đừng|chớ)\s+(?:đọc|mở|quét|xem)\b", IgnoreCase)) return false;
            if (!Regex.IsMatch(request, @"\b(?:đọc|xem|lấy|dùng|từ|trích|chép|quét|tóm tắt|phân tích|kiểm tra|liệt kê|đối chiếu|so sánh|gộp|trộn thư|read|list|compare|reconcile)\b", IgnoreCase))
                return false;
            var app = sourceApp == "excel" ? @"(?:excel|workbook|sổ (?:tính|excel)|bảng tính)" : @"(?:word|tài liệu word)";
            var extension = sourceApp == "excel" ? @"xlsx|xlsm|xlsb|xls|csv" : @"docx|docm|doc";
            var file = @"(?:file|tệp|tài liệu|" + app + @")";
            return Regex.IsMatch(request,
                @"\.(?:" + extension + @")\b|" +
                @"\b(?:hai|ba|\d+|các|những|nhiều|mọi|tất cả(?: các)?)\s+(?:" + app + @"|" + file + @"\s+(?:đang mở|khác))\b|" +
                @"\b" + file + @"(?:\s+" + app + @")?\s+(?:khác|mở nền)\b|" +
                @"\b(?:liệt kê|list)\b[^?\r\n]*\b" + file + @"\b[^?\r\n]*\bđang mở\b", IgnoreCase) ||
                sourceApp != host && Regex.IsMatch(request, @"\b" + app + @"\s+(?:đang mở|hiện tại)\b", IgnoreCase);
        }

        internal static bool RequestsActiveOfficeContent(string? goal)
        {
            var request = WithoutQuotedText(goal ?? "").Trim();
            return !IsGeneralQuestion(request) && Regex.IsMatch(request, @"^" + Courtesy +
                @"(?:đọc|xem|kiểm tra|rà soát|trích(?: xuất)?|lấy|tóm tắt|phân tích|chép|liệt kê|quét|tính(?: toán)?|đếm|đối chiếu|so sánh|read|extract|check|list|summarize)\b" +
                @"[^?\r\n]*\b(?:file|tệp|tài liệu|văn bản|nội dung|bố cục|đoạn|trang|word|excel|workbook|sheet|bảng|sổ tính|vùng|ô|cột|dòng|hàng|công thức|macro|vba|viền|hình|comment|shape|smartart|chart|biểu đồ)\b", IgnoreCase);
        }

        internal static bool IsWordContentTransfer(string? goal) =>
            Regex.IsMatch(WithoutQuotedText(goal ?? ""), @"\b(?:chèn|dán|đưa|điền|nhập)\b[^?\r\n]*\bvào\s+(?:word|file|tệp|mẫu|tài liệu)\b", IgnoreCase) &&
            !Regex.IsMatch(goal ?? "", @"\b(?:điền|nhập)\s+[^?\r\n]*(?:ô|bảng)\b", IgnoreCase);

        internal static bool RefersToAttachment(string goal)
        {
            if (Regex.IsMatch(goal, @"\b(?:file|tệp|pdf|ảnh|tài liệu)\s+(?:đính kèm|đã gửi)\b", IgnoreCase))
                return true;
            if (Regex.IsMatch(goal, @"\b(?:file|tệp|tài liệu|word|excel|workbook|sổ tính)\s+(?:đang mở|hiện tại)\b", IgnoreCase))
                return false;
            return Regex.IsMatch(goal, @"\b(?:pdf|ảnh)\s+này\b|\b(?:từ|theo|dùng)\s+(?:pdf|ảnh)\b", IgnoreCase);
        }

        internal static bool IsBorderEdit(string goal) => Classify(goal) == OfficeRequestMode.Write && Regex.IsMatch(goal,
            @"\b(?:thêm|kẻ|vẽ|đổi|xóa|bỏ|chỉnh|đặt|tạo|áp dụng)\s+(?:(?:đường|đường kẻ|khung)\s+)?viền\b|\b(?:thêm|kẻ|vẽ|đổi|xóa|bỏ|chỉnh|đặt)\s+khung\s+trang\b", IgnoreCase);

        internal static bool IsGeneralQuestion(string goal) => Regex.IsMatch(goal,
            @"^\s*(?:giải thích|tại sao|vì sao|thế nào là|cho ví dụ|hướng dẫn|làm sao để|làm thế nào để)\b|\blà gì\s*[?!.]*$", IgnoreCase) &&
            !Regex.IsMatch(goal, @"\b(?:này|đang mở|vùng chọn|đang chọn|hiện tại|đính kèm)\b", IgnoreCase);
    }
}

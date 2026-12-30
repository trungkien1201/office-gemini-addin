using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;
using AiOffice.Core.Agent;
using AiOffice.Core.Host;

namespace AiOffice.Core.Word
{
    public sealed class WordTableSortPlan
    {
        public string Xml { get; set; } = string.Empty;
        public string Summary { get; set; } = string.Empty;
        public bool Changed { get; set; }
    }

    public sealed partial class WordTableGrid
    {
        private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace Relations = "http://schemas.openxmlformats.org/package/2006/relationships";

        // Word may reassign relationship IDs and revision-session IDs on export.
        public string SortFingerprint
        {
            get
            {
                var copy = new XElement(_table);
                var relationships = _package.Root?.Elements(Pkg + "part")
                    .FirstOrDefault(part => (string?)part.Attribute(Pkg + "name") == "/word/_rels/document.xml.rels")
                    ?.Element(Pkg + "xmlData")?.Element(Relations + "Relationships");
                foreach (var attribute in copy.DescendantsAndSelf().Attributes().ToArray())
                {
                    if (attribute.Name.Namespace == W && attribute.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal) ||
                        attribute.Name.NamespaceName == "http://schemas.microsoft.com/office/word/2010/wordml" &&
                        (attribute.Name.LocalName == "paraId" || attribute.Name.LocalName == "textId"))
                    {
                        attribute.Remove();
                    }
                    else if (attribute.Name.Namespace == R)
                    {
                        var link = relationships?.Elements(Relations + "Relationship")
                            .SingleOrDefault(item => (string?)item.Attribute("Id") == attribute.Value);
                        if (attribute.Parent?.Name != W + "hyperlink" || link == null ||
                            !((string?)link.Attribute("Type") ?? "").EndsWith("/hyperlink", StringComparison.Ordinal))
                            throw Unsupported("bảng chứa đối tượng liên kết chưa hỗ trợ khi sắp xếp.");
                        attribute.Value = (string?)link.Attribute("TargetMode") + "|" + (string?)link.Attribute("Target");
                    }
                }
                RemoveRedundantDefaultMargins(copy);
                return AgentSelection.Fingerprint(copy.ToString(SaveOptions.DisableFormatting));
            }
        }

        private void RemoveRedundantDefaultMargins(XElement table)
        {
            var tableProperties = table.Element(W + "tblPr");
            if (tableProperties?.Element(W + "tblStyle") != null) return;
            var styles = _package.Root?.Elements(Pkg + "part")
                .FirstOrDefault(part => (string?)part.Attribute(Pkg + "name") == "/word/styles.xml")
                ?.Element(Pkg + "xmlData")?.Element(W + "styles");
            var defaultStyle = styles?.Elements(W + "style").SingleOrDefault(style =>
                (string?)style.Attribute(W + "type") == "table" &&
                (string?)style.Attribute(W + "default") == "1");
            if (defaultStyle == null || (string?)defaultStyle.Attribute(W + "styleId") != "TableNormal" ||
                defaultStyle.Element(W + "basedOn") != null || defaultStyle.Elements(W + "tblStylePr").Any())
                return;
            var tableMargins = tableProperties?.Element(W + "tblCellMar");
            var defaultMargins = defaultStyle.Element(W + "tblPr")?.Element(W + "tblCellMar");
            foreach (var row in table.Elements(W + "tr"))
            {
                var rowProperties = row.Element(W + "tblPrEx");
                var margins = rowProperties?.Element(W + "tblCellMar");
                if (margins == null) continue;
                foreach (var margin in margins.Elements().ToArray())
                {
                    var effective = tableMargins?.Element(margin.Name) ?? defaultMargins?.Element(margin.Name);
                    if (effective != null && XNode.DeepEquals(margin, effective)) margin.Remove();
                }
                if (!margins.HasElements && !margins.HasAttributes) margins.Remove();
                if (rowProperties != null && !rowProperties.HasElements && !rowProperties.HasAttributes) rowProperties.Remove();
            }
        }

        public WordTableSortPlan Sort(WordTableEditRequest request)
        {
            var unit = request.SortUnit ?? "";
            if (unit != "contents" && unit != "rows" && unit != "groups")
                throw Unsupported("cần chọn rõ chuyển dữ liệu (contents), hàng (rows) hoặc nhóm hàng gộp dọc (groups).");
            if (!_canRewrite || _table.Descendants(W + "tbl").Any())
                throw Unsupported("bảng lồng, lưới khuyết, vùng nội dung được bọc hoặc theo dõi thay đổi.");
            var before = SortFingerprint;
            ValidateVerticalMerges(Data.Cells);

            var rows = _table.Elements(W + "tr").ToArray();
            var first = request.Row ?? 0;
            var last = request.EndRow ?? 0;
            if (first < 1 || last > rows.Length || first >= last)
                throw Unsupported("cần dải hàng rõ ràng, hợp lệ và có ít nhất hai hàng.");
            if (rows.Skip(first - 1).Take(last - first + 1).Any(row => row.Element(W + "trPr")?.Element(W + "tblHeader") != null))
                throw Unsupported("phạm vi chứa hàng tiêu đề lặp; hãy chọn riêng các hàng dữ liệu.");

            var blocks = new List<(int First, int Last)>();
            var continuationRows = new HashSet<int>(Data.Cells.Where(cell => cell.VerticalMerge == "continue").Select(cell => cell.Row));
            if (unit != "contents" && (continuationRows.Contains(first) || continuationRows.Contains(last + 1)))
                throw Unsupported("ranh giới sắp xếp cắt ngang nhóm ô gộp dọc.");
            for (var row = first; row <= last; row++)
            {
                var stop = row;
                if (unit == "groups")
                    while (stop < last && continuationRows.Contains(stop + 1)) stop++;
                if (unit == "rows" && Data.Cells.Any(cell => cell.Row == row && cell.VerticalMerge != null))
                    throw Unsupported("dải có ô gộp dọc; hãy dùng nhóm hàng hoặc chỉ chuyển dữ liệu ở cột không gộp.");
                blocks.Add((row, stop));
                row = stop;
            }
            if (blocks.Count < 2) throw Unsupported("chỉ có một nhóm hàng, không có nhóm khác để đổi chỗ.");

            var starts = blocks.Select(block => block.First).ToArray();
            int[] order;
            string criterion;
            if (request.SortOrder is List<int> explicitOrder && explicitOrder.Count > 0)
            {
                order = explicitOrder.ToArray();
                if (!order.OrderBy(row => row).SequenceEqual(starts))
                    throw Unsupported("thứ tự hàng hoặc nhóm phải chứa đúng mỗi điểm bắt đầu một lần.");
                criterion = "thứ tự hàng/nhóm được chỉ định";
            }
            else
            {
                var keyColumn = request.Column ?? 0;
                if (keyColumn < 1 || keyColumn > Data.ColCount ||
                    (request.SortDirection != "asc" && request.SortDirection != "desc"))
                    throw Unsupported("cần chọn cột khóa và chiều tăng hoặc giảm.");
                var keys = starts.ToDictionary(row => row, row =>
                {
                    var cell = Data.Cells.FirstOrDefault(item => item.Row == row && item.StartColumn == keyColumn);
                    if (cell == null || cell.VerticalMerge == "continue")
                        throw Unsupported("cột khóa trỏ vào phần tiếp diễn của ô gộp. Hãy chọn cột khác hoặc chỉ định thứ tự.");
                    return cell.Text;
                });
                var comparer = SortKeyComparer(request.SortKeyType, keys.Values);
                var nonEmpty = starts.Where(row => !string.IsNullOrWhiteSpace(keys[row]));
                order = (request.SortDirection == "asc"
                        ? nonEmpty.OrderBy(row => keys[row], comparer)
                        : nonEmpty.OrderByDescending(row => keys[row], comparer))
                    .Concat(starts.Where(row => string.IsNullOrWhiteSpace(keys[row]))).ToArray();
                criterion = $"cột {keyColumn}, chiều {(request.SortDirection == "asc" ? "tăng" : "giảm")}, ô trống ở cuối";
            }

            string scope;
            if (unit == "contents")
            {
                var columns = request.SortColumns;
                if (columns == null || columns.Count == 0 || columns.Distinct().Count() != columns.Count ||
                    columns.Any(column => column < 1 || column > Data.ColCount))
                    throw Unsupported("cần chỉ đúng các cột nội dung đi cùng nhau.");
                if ((request.SortOrder == null || request.SortOrder.Count == 0) && !columns.Contains(request.Column ?? 0))
                    throw Unsupported("khóa sắp xếp phải nằm trong nhóm cột được chuyển.");
                scope = "dữ liệu cột " + string.Join(", ", columns);
                SortContents(starts, order, columns);
            }
            else
            {
                scope = unit == "rows" ? "nguyên hàng" : "nguyên nhóm hàng";
                var byStart = blocks.ToDictionary(block => block.First);
                var reordered = order.SelectMany(row => rows.Skip(row - 1).Take(byStart[row].Last - row + 1))
                    .Select(element => new XElement(element)).ToArray();
                rows[first - 1].AddBeforeSelf(reordered);
                foreach (var original in rows.Skip(first - 1).Take(last - first + 1)) original.Remove();
            }

            var updated = new WordTableGrid(_package, _table, Data.TableIndex);
            ValidateVerticalMerges(updated.Data.Cells);
            if (!updated._canRewrite || updated.Data.RowCount != Data.RowCount || updated.Data.ColCount != Data.ColCount)
                throw Unsupported("lưới kiểm tra sau khi sắp xếp không khớp.");
            var moves = string.Join(", ", order.Take(12).Select((row, index) => $"{row}→vị trí {index + 1}"));
            if (order.Length > 12) moves += ", …";
            var summary = $"Bảng #{Data.TableIndex}, hàng {first}–{last} · {scope} · {criterion}.\n" +
                $"Thứ tự dự kiến (hàng gốc → vị trí): {moves}.";
            return new WordTableSortPlan { Xml = SerializeTableOnly(), Summary = summary, Changed = updated.SortFingerprint != before };
        }

        private void SortContents(int[] slots, int[] order, List<int> columns)
        {
            var cells = _cells.ToDictionary(cell => (cell.Info.Row, cell.Info.StartColumn));
            var originals = new Dictionary<(int Row, int Column), XElement>();
            foreach (var row in slots)
            {
                foreach (var column in columns)
                {
                    if (!cells.TryGetValue((row, column), out var cell) || cell.Info.VerticalMerge != null || cell.Info.ColumnSpan != 1 ||
                        cell.Element.Elements().Any(element => element.Name != W + "tcPr" && element.Name != W + "p"))
                        throw Unsupported($"ô ({row}, {column}) thuộc vùng gộp hoặc chứa cấu trúc đặc biệt. Chọn nhóm cột khác.");
                    originals.Add((row, column), new XElement(cell.Element));
                }
            }

            for (var i = 0; i < slots.Length; i++)
            {
                if (slots[i] == order[i]) continue;
                foreach (var column in columns)
                {
                    var source = originals[(order[i], column)].Elements(W + "p").ToArray();
                    var target = cells[(slots[i], column)].Element.Elements(W + "p").ToArray();
                    if (source.Length != target.Length)
                        throw Unsupported("số đoạn trong ô nguồn và ô đích khác nhau; không thể giữ nguyên mẫu đoạn.");
                    for (var p = 0; p < target.Length; p++)
                    {
                        target[p].Elements().Where(element => element.Name != W + "pPr").Remove();
                        target[p].Add(source[p].Elements().Where(element => element.Name != W + "pPr")
                            .Select(element => new XElement(element)));
                    }
                }
            }
        }

        private static IComparer<string> SortKeyComparer(string? kind, IEnumerable<string> keys)
        {
            var nonEmpty = keys.Where(key => !string.IsNullOrWhiteSpace(key));
            if (kind == "text")
                return StringComparer.Create(CultureInfo.GetCultureInfo("vi-VN"), true);

            if (kind == "number")
            {
                var numbers = new Dictionary<string, decimal>(StringComparer.Ordinal);
                foreach (var key in nonEmpty)
                {
                    if (!decimal.TryParse(key, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                            CultureInfo.InvariantCulture, out var number))
                        throw Unsupported("khóa số có định dạng chưa xác định; hãy dùng thứ tự hàng đã xác nhận.");
                    numbers[key] = number;
                }
                return Comparer<string>.Create((a, b) => numbers[a].CompareTo(numbers[b]));
            }

            if (kind == "isoDate")
            {
                foreach (var key in nonEmpty)
                    if (!DateTime.TryParseExact(key, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out _))
                        throw Unsupported("khóa ngày phải theo yyyy-MM-dd hoặc dùng thứ tự hàng đã xác nhận.");
                return StringComparer.Ordinal;
            }
            throw Unsupported("cần chỉ rõ khóa là text, number, isoDate hoặc cung cấp thứ tự hàng.");
        }
    }
}

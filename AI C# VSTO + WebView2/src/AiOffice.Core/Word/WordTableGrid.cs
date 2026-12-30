using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using AiOffice.Core.Host;

namespace AiOffice.Core.Word
{
    public sealed partial class WordTableGrid
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace Pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
        private readonly XDocument _package;
        private readonly XElement _table;
        private readonly XElement[] _columns;
        private readonly List<(XElement Element, WordTableCellData Info)> _cells = new List<(XElement, WordTableCellData)>();
        private readonly bool _canRewrite;

        private WordTableGrid(XDocument package, XElement table, int tableIndex, int maxTextRows = int.MaxValue)
        {
            _package = package;
            _table = table;
            _columns = table.Element(W + "tblGrid")?.Elements(W + "gridCol").ToArray() ?? Array.Empty<XElement>();
            var rows = table.Elements(W + "tr").ToArray();
            if (_columns.Length == 0 || rows.Length == 0)
                throw Unsupported("không có lưới cột hoặc hàng hợp lệ.");

            Data = new WordTableData { TableIndex = tableIndex, RowCount = rows.Length, ColCount = _columns.Length };
            var canRewrite = table.Elements().All(e => e.Name == W + "tblPr" || e.Name == W + "tblGrid" || e.Name == W + "tr");
            for (var r = 0; r < Math.Min(rows.Length, maxTextRows); r++)
            {
                var values = new string[_columns.Length];
                var row = rows[r];
                var rowProperties = row.Element(W + "trPr");
                var column = ReadNumber(rowProperties?.Element(W + "gridBefore"), "val", 0) + 1;
                var gridAfter = ReadNumber(rowProperties?.Element(W + "gridAfter"), "val", 0);
                canRewrite &= column == 1 && gridAfter == 0 &&
                    row.Elements().All(e => e.Name == W + "tblPrEx" || e.Name == W + "trPr" || e.Name == W + "tc");

                foreach (var cell in row.Elements(W + "tc"))
                {
                    var properties = cell.Element(W + "tcPr");
                    var span = ReadNumber(properties?.Element(W + "gridSpan"), "val", 1);
                    if (span < 1 || column > _columns.Length || span > _columns.Length - column + 1)
                        throw Unsupported("phạm vi ô vượt quá lưới cột.");

                    var vMerge = properties?.Element(W + "vMerge");
                    var merge = vMerge == null ? null : (string?)vMerge.Attribute(W + "val") ?? "continue";
                    canRewrite &= (merge == null || merge == "restart" || merge == "continue") &&
                                  properties?.Element(W + "hMerge") == null;
                    var content = string.Concat(cell.Descendants(W + "t")
                        .Where(t => t.Ancestors(W + "tc").First() == cell)
                        .Select(t => t.Value)).Trim();
                    var info = new WordTableCellData
                    {
                        Row = r + 1, StartColumn = column, ColumnSpan = span, VerticalMerge = merge, Text = content
                    };
                    _cells.Add((cell, info));
                    Data.Cells.Add(info);
                    values[column - 1] = content;
                    column += span;
                }

                canRewrite &= column + (long)gridAfter == _columns.Length + 1L;
                Data.Rows.Add(values.Select(value => value ?? string.Empty).ToList());
            }

            _canRewrite = rows.Length <= maxTextRows && canRewrite && !table.Descendants().Any(e => IsSensitiveElement(e.Name));
        }

        public WordTableData Data { get; }
        public string StructuralFingerprint
        {
            get
            {
                var copy = new XElement(_table);
                // Word generates different revision session IDs on each Range.WordOpenXML export.
                copy.DescendantsAndSelf().Attributes()
                    .Where(attribute => attribute.Name.Namespace == W &&
                        attribute.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal))
                    .Remove();
                return AiOffice.Core.Agent.AgentSelection.Fingerprint(copy.ToString(SaveOptions.DisableFormatting));
            }
        }

        public static WordTableGrid Parse(string flatOpc, int tableIndex, int maxTextRows = int.MaxValue)
        {
            var package = XDocument.Parse(flatOpc, LoadOptions.PreserveWhitespace);
            var body = package.Root?.Elements(Pkg + "part")
                .SingleOrDefault(part => (string?)part.Attribute(Pkg + "name") == "/word/document.xml")
                ?.Element(Pkg + "xmlData")?.Element(W + "document")?.Element(W + "body");
            var tables = body?.Elements(W + "tbl").ToArray();
            if (tables == null || tables.Length != 1)
                throw Unsupported("không tách được riêng bảng đích từ Word.");
            return new WordTableGrid(package, tables[0], tableIndex, maxTextRows);
        }

        public static int ResolveColumn(WordTableData table, string columnText)
        {
            var labels = columnText.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(label => label.Trim()).Where(label => label.Length > 0).ToArray();
            var matches = table.Cells
                .Where(cell => cell.ColumnSpan == 1 && cell.VerticalMerge != "continue")
                .GroupBy(cell => cell.StartColumn)
                .Where(group => labels.Length > 0 && labels.All(label => group.Any(cell =>
                    string.Equals(cell.Text, label, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(cell.Text, columnText.Trim(), StringComparison.OrdinalIgnoreCase))))
                .Select(group => group.Key).OrderBy(column => column).ToArray();

            if (matches.Length > 1)
                throw new InvalidOperationException($"Nội dung “{columnText}” khớp các cột {string.Join(", ", matches)}. Hãy hỏi người dùng chọn một số cột.");
            if (matches.Length == 0)
                throw new InvalidOperationException($"Chưa xác định được cột “{columnText}”. Hãy đọc lưới bảng và hỏi người dùng chọn số cột.");
            return matches[0];
        }

        public string DeleteColumn(int column)
        {
            if (_columns.Length < 2 || column < 1 || column > _columns.Length)
                throw new InvalidOperationException($"Cần giữ ít nhất một cột. Cột yêu cầu phải nằm trong khoảng 1–{_columns.Length}.");
            if (!_canRewrite)
                throw Unsupported("bảng có lưới khuyết, kiểu gộp cũ, vùng nội dung được bọc hoặc đánh dấu theo dõi thay đổi.");

            ValidateVerticalMerges(Data.Cells);
            var removedWidth = ReadNumber(_columns[column - 1], "w", 0);
            foreach (var (element, info) in _cells)
            {
                if (column < info.StartColumn || column >= info.StartColumn + info.ColumnSpan)
                    continue;
                if (info.ColumnSpan == 1)
                {
                    element.Remove();
                    continue;
                }

                var pr = element.Element(W + "tcPr")!;
                var span = pr.Element(W + "gridSpan")!;
                if (info.ColumnSpan == 2) span.Remove();
                else span.SetAttributeValue(W + "val", info.ColumnSpan - 1);
                ReduceAbsoluteWidth(pr.Element(W + "tcW"), removedWidth);
            }

            _columns[column - 1].Remove();
            ReduceAbsoluteWidth(_table.Element(W + "tblPr")?.Element(W + "tblW"), removedWidth);
            foreach (var row in _table.Elements(W + "tr"))
                ReduceAbsoluteWidth(row.Element(W + "tblPrEx")?.Element(W + "tblW"), removedWidth);

            var after = new WordTableGrid(_package, _table, Data.TableIndex);
            if (!after._canRewrite || after.Data.ColCount != Data.ColCount - 1 || after.Data.RowCount != Data.RowCount)
                throw Unsupported("lưới sau khi xóa cột không hợp lệ.");
            ValidateVerticalMerges(after.Data.Cells);
            return SerializeTableOnly();
        }

        private string SerializeTableOnly()
        {
            foreach (var sibling in _table.ElementsBeforeSelf().Concat(_table.ElementsAfterSelf()).ToArray())
                sibling.Remove();
            return _package.ToString(SaveOptions.DisableFormatting);
        }

        private static void ValidateVerticalMerges(IEnumerable<WordTableCellData> cells)
        {
            var active = new HashSet<(int Start, int Span)>();
            foreach (var row in cells.GroupBy(cell => cell.Row))
            {
                var next = new HashSet<(int, int)>();
                foreach (var cell in row)
                {
                    var key = (cell.StartColumn, cell.ColumnSpan);
                    if (cell.VerticalMerge == "continue" && !active.Contains(key))
                        throw Unsupported("có ô gộp dọc không khớp với hàng trước.");
                    if (cell.VerticalMerge != null)
                        next.Add(key);
                }
                active = next;
            }
        }

        private static bool IsSensitiveElement(XName name) =>
            name.Namespace == W && (name.LocalName.EndsWith("Change", StringComparison.Ordinal) ||
                name.LocalName.EndsWith("RangeStart", StringComparison.Ordinal) ||
                name.LocalName.EndsWith("RangeEnd", StringComparison.Ordinal) ||
                name.LocalName == "ins" || name.LocalName == "del" || name.LocalName == "sdt" ||
                name.LocalName == "sectPr" ||
                name.LocalName == "bookmarkStart" || name.LocalName == "bookmarkEnd" ||
                name.LocalName == "permStart" || name.LocalName == "permEnd");

        private static void ReduceAbsoluteWidth(XElement? width, int removedWidth)
        {
            if (width == null || (string?)width.Attribute(W + "type") != "dxa") return;
            var previous = ReadNumber(width, "w", 0);
            if (removedWidth > 0 && previous > removedWidth)
                width.SetAttributeValue(W + "w", previous - removedWidth);
        }

        private static int ReadNumber(XElement? element, string attribute, int fallback)
        {
            var value = (string?)element?.Attribute(W + attribute);
            if (value == null) return fallback;
            if (!int.TryParse(value, out var number) || number < 0 || number >= int.MaxValue)
                throw Unsupported("lưới có giá trị độ rộng hoặc phạm vi ô không hợp lệ.");
            return number;
        }

        private static InvalidOperationException Unsupported(string reason) =>
            new InvalidOperationException($"Chưa hỗ trợ sửa bảng này an toàn vì {reason}");
    }
}

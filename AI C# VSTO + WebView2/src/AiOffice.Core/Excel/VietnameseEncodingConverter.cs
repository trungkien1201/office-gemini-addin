using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace AiOffice.Core.Excel
{
    /// <summary>
    /// Pure helpers for Vietnamese legacy encoding conversion (TCVN3/ABC, VNI-Windows to Unicode),
    /// Vietnamese date parsing, delimited text parsing, and XLSX sheet row extraction.
    /// </summary>
    public static class VietnameseEncodingConverter
    {
        private static readonly string[] VietnameseDateFormats =
        {
            "dd/MM/yyyy",
            "d/M/yyyy",
            "dd-MM-yyyy",
            "d-M-yyyy",
            "yyyy-MM-dd",
            "yyyy/MM/dd",
            "dd/MM/yyyy HH:mm:ss",
            "d/M/yyyy HH:mm:ss",
            "dd/MM/yyyy H:mm",
            "d/M/yyyy H:mm",
            "dd-MM-yyyy HH:mm:ss",
            "yyyy-MM-dd HH:mm:ss"
        };

        private static readonly Dictionary<char, char> Tcvn3Map = new Dictionary<char, char>
        {
            ['\u00A1'] = '\u0102', // Ă
            ['\u00A2'] = '\u00C2', // Â
            ['\u00A3'] = '\u00CA', // Ê
            ['\u00A4'] = '\u00D4', // Ô
            ['\u00A5'] = '\u01A0', // Ơ
            ['\u00A6'] = '\u01AF', // Ư
            ['\u00A7'] = '\u0110', // Đ
            ['\u00A8'] = '\u0103', // ă
            ['\u00A9'] = '\u00E2', // â
            ['\u00AA'] = '\u00EA', // ê
            ['\u00AB'] = '\u00F4', // ô
            ['\u00AC'] = '\u01A1', // ơ
            ['\u00AD'] = '\u01B0', // ư
            ['\u00AE'] = '\u0111', // đ
            ['\u00B5'] = '\u00E0', // à
            ['\u00B6'] = '\u1EA3', // ả
            ['\u00B7'] = '\u00E3', // ã
            ['\u00B8'] = '\u00E1', // á
            ['\u00B9'] = '\u1EA1', // ạ
            ['\u00BB'] = '\u1EB1', // ằ
            ['\u00BC'] = '\u1EB3', // ẳ
            ['\u00BD'] = '\u1EB5', // ẵ
            ['\u00BE'] = '\u1EAF', // ắ
            ['\u00C6'] = '\u1EB7', // ặ
            ['\u00C7'] = '\u1EA7', // ầ
            ['\u00C8'] = '\u1EA9', // ẩ
            ['\u00C9'] = '\u1EAB', // ẫ
            ['\u00CA'] = '\u1EA5', // ấ
            ['\u00CB'] = '\u1EAD', // ậ
            ['\u00CC'] = '\u00E8', // è
            ['\u00CE'] = '\u1EBB', // ẻ
            ['\u00CF'] = '\u1EBD', // ẽ
            ['\u00D0'] = '\u00E9', // é
            ['\u00D1'] = '\u1EB9', // ẹ
            ['\u00D2'] = '\u1EC1', // ề
            ['\u00D3'] = '\u1EC3', // ể
            ['\u00D4'] = '\u1EC5', // ễ
            ['\u00D5'] = '\u1EBF', // ế
            ['\u00D6'] = '\u1EC7', // ệ
            ['\u00D7'] = '\u00EC', // ì
            ['\u00D8'] = '\u1EC9', // ỉ
            ['\u00DC'] = '\u0129', // ĩ
            ['\u00DD'] = '\u00ED', // í
            ['\u00DE'] = '\u1ECB', // ị
            ['\u00DF'] = '\u00F2', // ò
            ['\u00E1'] = '\u1ECF', // ỏ
            ['\u00E2'] = '\u00F5', // õ
            ['\u00E3'] = '\u00F3', // ó
            ['\u00E4'] = '\u1ECD', // ọ
            ['\u00E5'] = '\u1ED3', // ồ
            ['\u00E6'] = '\u1ED5', // ổ
            ['\u00E7'] = '\u1ED7', // ỗ
            ['\u00E8'] = '\u1ED1', // ố
            ['\u00E9'] = '\u1ED9', // ộ
            ['\u00EA'] = '\u1EDD', // ờ
            ['\u00EB'] = '\u1EDF', // ở
            ['\u00EC'] = '\u1EE1', // ỡ
            ['\u00ED'] = '\u1EDB', // ớ
            ['\u00EE'] = '\u1EE3', // ợ
            ['\u00EF'] = '\u00F9', // ù
            ['\u00F1'] = '\u1EE7', // ủ
            ['\u00F2'] = '\u0169', // ũ
            ['\u00F3'] = '\u00FA', // ú
            ['\u00F4'] = '\u1EE5', // ụ
            ['\u00F5'] = '\u1EEB', // ừ
            ['\u00F6'] = '\u1EED', // ử
            ['\u00F7'] = '\u1EEF', // ữ
            ['\u00F8'] = '\u1EE9', // ứ
            ['\u00F9'] = '\u1EF1', // ự
            ['\u00FA'] = '\u1EF3', // ỳ
            ['\u00FB'] = '\u1EF7', // ỷ
            ['\u00FC'] = '\u1EF9', // ỹ
            ['\u00FD'] = '\u00FD', // ý
            ['\u00FE'] = '\u1EF5'  // ỵ
        };

        private static readonly HashSet<char> Tcvn3ExclusiveChars = new HashSet<char>
        {
            '\u00A1', '\u00A2', '\u00A3', '\u00A4', '\u00A5', '\u00A6', '\u00A7',
            '\u00A8', '\u00A9', '\u00AA', '\u00AB', '\u00AC', '\u00AD', '\u00AE',
            '\u00B5', '\u00B6', '\u00B7', '\u00B8', '\u00B9',
            '\u00BB', '\u00BC', '\u00BD', '\u00BE',
            '\u00DF', '\u00FE'
        };

        private static readonly Dictionary<char, char> VniSingleMap = new Dictionary<char, char>
        {
            ['\u00F1'] = '\u0111', // đ
            ['\u00D1'] = '\u0110', // Đ
            ['\u00F4'] = '\u01A1', // ơ
            ['\u00D4'] = '\u01A0', // Ơ
            ['\u00F6'] = '\u01B0', // ư
            ['\u00D6'] = '\u01AF', // Ư
            ['\u00EC'] = '\u00EC', // ì
            ['\u00CC'] = '\u00CC', // Ì
            ['\u00ED'] = '\u00ED', // í
            ['\u00CD'] = '\u00CD', // Í
            ['\u00E6'] = '\u1EC9', // ỉ
            ['\u00C6'] = '\u1EC8', // Ỉ
            ['\u00F3'] = '\u0129', // ĩ
            ['\u00D3'] = '\u0128', // Ĩ
            ['\u00F2'] = '\u1ECB', // ị
            ['\u00D2'] = '\u1ECA', // Ị
            ['\u00EE'] = '\u1EF5', // ỵ (legacy VNI)
            ['\u00CE'] = '\u1EF4'  // Ỵ (legacy VNI)
        };

        // Maps normalized lowercase VNI base + normalized lowercase VNI suffix -> lowercase Unicode char.
        private static readonly Dictionary<(char Base, char Suffix), char> VniPairMap = new Dictionary<(char Base, char Suffix), char>
        {
            // a + tones
            [('a', '\u00F9')] = '\u00E1', // á
            [('a', '\u00F8')] = '\u00E0', // à
            [('a', '\u00FB')] = '\u1EA3', // ả
            [('a', '\u00F5')] = '\u00E3', // ã
            [('a', '\u00EF')] = '\u1EA1', // ạ
            // a + circumflex
            [('a', '\u00E2')] = '\u00E2', // â
            [('a', '\u00E1')] = '\u1EA5', // ấ
            [('a', '\u00E0')] = '\u1EA7', // ầ
            [('a', '\u00E5')] = '\u1EA9', // ẩ
            [('a', '\u00E3')] = '\u1EAB', // ẫ
            [('a', '\u00E4')] = '\u1EAD', // ậ
            // a + breve
            [('a', '\u00EA')] = '\u0103', // ă
            [('a', '\u00E9')] = '\u1EAF', // ắ
            [('a', '\u00E8')] = '\u1EB1', // ằ
            [('a', '\u00FA')] = '\u1EB3', // ẳ
            [('a', '\u00FC')] = '\u1EB5', // ẵ
            [('a', '\u00EB')] = '\u1EB7', // ặ

            // e + tones
            [('e', '\u00F9')] = '\u00E9', // é
            [('e', '\u00F8')] = '\u00E8', // è
            [('e', '\u00FB')] = '\u1EBB', // ẻ
            [('e', '\u00F5')] = '\u1EBD', // ẽ
            [('e', '\u00EF')] = '\u1EB9', // ẹ
            // e + circumflex
            [('e', '\u00E2')] = '\u00EA', // ê
            [('e', '\u00E1')] = '\u1EBF', // ế
            [('e', '\u00E0')] = '\u1EC1', // ề
            [('e', '\u00E5')] = '\u1EC3', // ể
            [('e', '\u00E3')] = '\u1EC5', // ễ
            [('e', '\u00E4')] = '\u1EC7', // ệ

            // o + tones
            [('o', '\u00F9')] = '\u00F3', // ó
            [('o', '\u00F8')] = '\u00F2', // ò
            [('o', '\u00FB')] = '\u1ECF', // ỏ
            [('o', '\u00F5')] = '\u00F5', // õ
            [('o', '\u00EF')] = '\u1ECD', // ọ
            // o + circumflex
            [('o', '\u00E2')] = '\u00F4', // ô
            [('o', '\u00E1')] = '\u1ED1', // ố
            [('o', '\u00E0')] = '\u1ED3', // ồ
            [('o', '\u00E5')] = '\u1ED5', // ổ
            [('o', '\u00E3')] = '\u1ED7', // ỗ
            [('o', '\u00E4')] = '\u1ED9', // ộ

            // u + tones
            [('u', '\u00F9')] = '\u00FA', // ú
            [('u', '\u00F8')] = '\u00F9', // ù
            [('u', '\u00FB')] = '\u1EE7', // ủ
            [('u', '\u00F5')] = '\u0169', // ũ
            [('u', '\u00EF')] = '\u1EE5', // ụ

            // y + tones
            [('y', '\u00F9')] = '\u00FD', // ý
            [('y', '\u00F8')] = '\u1EF3', // ỳ
            [('y', '\u00FB')] = '\u1EF7', // ỷ
            [('y', '\u00F5')] = '\u1EF9', // ỹ
            [('y', '\u00EF')] = '\u1EF5', // ỵ

            // ơ (0xF4 ô) + tones
            [('\u00F4', '\u00F9')] = '\u1EDB', // ớ
            [('\u00F4', '\u00F8')] = '\u1EDD', // ờ
            [('\u00F4', '\u00FB')] = '\u1EDF', // ở
            [('\u00F4', '\u00F5')] = '\u1EE1', // ỡ
            [('\u00F4', '\u00EF')] = '\u1EE3', // ợ

            // ư (0xF6 ö) + tones
            [('\u00F6', '\u00F9')] = '\u1EE9', // ứ
            [('\u00F6', '\u00F8')] = '\u1EEB', // ừ
            [('\u00F6', '\u00FB')] = '\u1EED', // ử
            [('\u00F6', '\u00F5')] = '\u1EEF', // ữ
            [('\u00F6', '\u00EF')] = '\u1EF1'  // ự
        };

        /// <summary>
        /// Converts a TCVN3 (ABC) string to Unicode.
        /// </summary>
        public static string ConvertTcvn3ToUnicode(string? input)
        {
            if (string.IsNullOrEmpty(input))
            {
                return input ?? string.Empty;
            }

            var sb = new StringBuilder(input!.Length);
            foreach (var ch in input)
            {
                sb.Append(Tcvn3Map.TryGetValue(ch, out var mapped) ? mapped : ch);
            }
            return sb.ToString();
        }

        /// <summary>
        /// Converts a VNI-Windows string to Unicode.
        /// </summary>
        public static string ConvertVniToUnicode(string? input)
        {
            if (string.IsNullOrEmpty(input))
            {
                return input ?? string.Empty;
            }

            var src = input!;
            var sb = new StringBuilder(src.Length);
            for (var i = 0; i < src.Length; i++)
            {
                var current = src[i];
                if (i + 1 < src.Length)
                {
                    var next = src[i + 1];
                    var baseLower = ToLatin1Lower(current);
                    var nextLower = ToLatin1Lower(next);
                    if (VniPairMap.TryGetValue((baseLower, nextLower), out var combinedLower))
                    {
                        var isUpperBase = IsLatin1Upper(current);
                        sb.Append(isUpperBase ? char.ToUpperInvariant(combinedLower) : combinedLower);
                        i++;
                        continue;
                    }
                }

                sb.Append(VniSingleMap.TryGetValue(current, out var singleMapped) ? singleMapped : current);
            }
            return sb.ToString();
        }

        /// <summary>
        /// Detects whether the input string uses "unicode", "tcvn3", or "vni".
        /// </summary>
        public static string DetectEncoding(string? input)
        {
            if (string.IsNullOrEmpty(input))
            {
                return "unicode";
            }

            var src = input!;
            var tcvn3Exclusive = 0;
            var tcvn3UpperMidWord = 0;
            var vniExclusive = 0;
            var vniAmbiguous = 0;

            for (var i = 0; i < src.Length; i++)
            {
                var c = src[i];
                if (IsExclusiveUnicodeVietnamese(c))
                {
                    return "unicode";
                }

                if (Tcvn3ExclusiveChars.Contains(c))
                {
                    tcvn3Exclusive++;
                }

                if (i > 0 && char.IsLetter(src[i - 1]) && char.IsLower(src[i - 1]) &&
                    c >= '\u00C6' && c <= '\u00DE' && Tcvn3Map.ContainsKey(c))
                {
                    tcvn3UpperMidWord++;
                }

                if (IsVniExclusiveChar(c))
                {
                    vniExclusive++;
                }

                if (i + 1 < src.Length)
                {
                    var baseLower = ToLatin1Lower(c);
                    var nextLower = ToLatin1Lower(src[i + 1]);
                    if (VniPairMap.ContainsKey((baseLower, nextLower)))
                    {
                        if (IsAmbiguousUnicodeVietnamesePair(baseLower, nextLower))
                        {
                            vniAmbiguous++;
                        }
                        else
                        {
                            vniExclusive++;
                        }
                        i++;
                    }
                }
            }

            if (vniExclusive > 0 && vniExclusive >= tcvn3Exclusive && tcvn3UpperMidWord == 0)
            {
                return "vni";
            }

            if (tcvn3Exclusive > 0 || tcvn3UpperMidWord > 0)
            {
                return "tcvn3";
            }

            if (vniExclusive > 0)
            {
                return "vni";
            }

            // Do not misclassify valid Unicode syllables like "Hoàng", "Toàn", "Toán", "Hoá" as VNI.
            if (vniAmbiguous > 0)
            {
                return "unicode";
            }

            return "unicode";
        }

        /// <summary>
        /// Converts the input string to Unicode using either auto-detection or an explicit source encoding ("tcvn3", "vni", "auto").
        /// </summary>
        public static string ConvertToUnicode(string? input, string encoding = "auto")
        {
            if (string.IsNullOrEmpty(input))
            {
                return input ?? string.Empty;
            }

            var mode = string.IsNullOrWhiteSpace(encoding) ? "auto" : encoding.Trim().ToLowerInvariant();
            if (mode == "auto")
            {
                mode = DetectEncoding(input);
            }

            return mode switch
            {
                "tcvn3" or "abc" => ConvertTcvn3ToUnicode(input),
                "vni" or "vni-windows" => ConvertVniToUnicode(input),
                _ => input!
            };
        }

        /// <summary>
        /// Parses common Vietnamese and ISO date strings (dd/MM/yyyy, d/M/yyyy, dd-MM-yyyy, yyyy-MM-dd).
        /// </summary>
        public static bool IsAmbiguousNumericDate(string input)
        {
            var parts = input.Trim().Split('/', '-', '.');
            return parts.Length == 3 && parts[0].Length <= 2 && parts[1].Length <= 2 &&
                int.TryParse(parts[0], out var day) && int.TryParse(parts[1], out var month) &&
                day >= 1 && day <= 12 && month >= 1 && month <= 12 && day != month &&
                TryParseVietnameseDate(input, out _);
        }

        public static bool TryParseVietnameseDate(string? input, out DateTime parsedDate)
        {
            parsedDate = default;
            if (string.IsNullOrWhiteSpace(input))
            {
                return false;
            }

            var trimmed = input!.Trim();
            return DateTime.TryParseExact(
                trimmed,
                VietnameseDateFormats,
                CultureInfo.InvariantCulture,
                DateTimeStyles.None,
                out parsedDate);
        }

        /// <summary>
        /// Parses delimited text (CSV/TSV/custom delimiter) with RFC-4180 quote handling.
        /// </summary>
        public static List<List<string>> ParseDelimitedRows(string? content, string? delimiter = null)
        {
            var rows = new List<List<string>>();
            if (string.IsNullOrEmpty(content))
            {
                return rows;
            }

            var sep = ResolveDelimiter(content!, delimiter);
            var currentRow = new List<string>();
            var cell = new StringBuilder();
            var inQuotes = false;

            for (var i = 0; i < content!.Length; i++)
            {
                var c = content[i];
                if (inQuotes)
                {
                    if (c == '"')
                    {
                        if (i + 1 < content.Length && content[i + 1] == '"')
                        {
                            cell.Append('"');
                            i++;
                        }
                        else
                        {
                            inQuotes = false;
                        }
                    }
                    else
                    {
                        cell.Append(c);
                    }
                    continue;
                }

                if (c == '"' && cell.Length == 0)
                {
                    inQuotes = true;
                    continue;
                }

                if (c == sep)
                {
                    currentRow.Add(cell.ToString());
                    cell.Clear();
                    continue;
                }

                if (c == '\r' || c == '\n')
                {
                    if (c == '\r' && i + 1 < content.Length && content[i + 1] == '\n')
                    {
                        i++;
                    }
                    currentRow.Add(cell.ToString());
                    cell.Clear();
                    rows.Add(currentRow);
                    currentRow = new List<string>();
                    continue;
                }

                cell.Append(c);
            }

            if (cell.Length > 0 || currentRow.Count > 0)
            {
                currentRow.Add(cell.ToString());
                rows.Add(currentRow);
            }

            while (rows.Count > 0 && rows[rows.Count - 1].Count == 1 && string.IsNullOrEmpty(rows[rows.Count - 1][0]))
            {
                rows.RemoveAt(rows.Count - 1);
            }

            return rows;
        }

        /// <summary>
        /// Reads cell rows as strings from an XLSX byte payload using OpenXML SpreadsheetDocument.
        /// </summary>
        public static List<List<string>> ReadSpreadsheetRowsFromXlsx(byte[] xlsxBytes, string? sheetName = null)
        {
            var result = new List<List<string>>();
            if (xlsxBytes == null || xlsxBytes.Length == 0)
            {
                return result;
            }

            using var ms = new MemoryStream(xlsxBytes, writable: false);
            using var doc = SpreadsheetDocument.Open(ms, false);
            var workbookPart = doc.WorkbookPart;
            if (workbookPart?.Workbook?.Sheets == null)
            {
                return result;
            }

            Sheet? targetSheet = null;
            foreach (var s in workbookPart.Workbook.Sheets.Elements<Sheet>())
            {
                if (string.IsNullOrWhiteSpace(sheetName))
                {
                    targetSheet = s;
                    break;
                }
                if (string.Equals(s.Name?.Value, sheetName!.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    targetSheet = s;
                    break;
                }
            }

            if (targetSheet?.Id?.Value == null)
            {
                return result;
            }

            if (workbookPart.GetPartById(targetSheet.Id.Value!) is not WorksheetPart worksheetPart)
            {
                return result;
            }

            var sharedStrings = ReadSharedStrings(workbookPart);
            var sheetData = worksheetPart.Worksheet?.GetFirstChild<SheetData>();
            if (sheetData == null)
            {
                return result;
            }

            var maxCols = 0;
            foreach (var row in sheetData.Elements<Row>())
            {
                var rowValues = new List<string>();
                var nextColIndex = 0;
                foreach (var cell in row.Elements<Cell>())
                {
                    var colIdx = ParseCellColumnIndex(cell.CellReference?.Value, nextColIndex);
                    while (rowValues.Count < colIdx)
                    {
                        rowValues.Add(string.Empty);
                    }
                    rowValues.Add(ReadCellValue(cell, sharedStrings));
                    nextColIndex = colIdx + 1;
                }

                if (rowValues.Count > maxCols)
                {
                    maxCols = rowValues.Count;
                }
                result.Add(rowValues);
            }

            foreach (var row in result)
            {
                while (row.Count < maxCols)
                {
                    row.Add(string.Empty);
                }
            }

            return result;
        }

        private static List<string> ReadSharedStrings(WorkbookPart workbookPart)
        {
            var list = new List<string>();
            var sst = workbookPart.SharedStringTablePart?.SharedStringTable;
            if (sst == null)
            {
                return list;
            }

            foreach (var item in sst.Elements<SharedStringItem>())
            {
                list.Add(item.InnerText ?? string.Empty);
            }
            return list;
        }

        private static string ReadCellValue(Cell cell, List<string> sharedStrings)
        {
            if (cell.DataType != null)
            {
                var dt = cell.DataType.Value;
                if (dt == CellValues.SharedString)
                {
                    if (int.TryParse(cell.CellValue?.Text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var idx) &&
                        idx >= 0 && idx < sharedStrings.Count)
                    {
                        return sharedStrings[idx];
                    }
                    return string.Empty;
                }
                if (dt == CellValues.InlineString)
                {
                    return cell.InlineString?.Text?.Text ?? cell.InlineString?.InnerText ?? string.Empty;
                }
                if (dt == CellValues.Boolean)
                {
                    return cell.CellValue?.Text == "1" ? "TRUE" : "FALSE";
                }
            }

            return cell.CellValue?.Text ?? string.Empty;
        }

        private static int ParseCellColumnIndex(string? cellReference, int fallbackIndex)
        {
            if (string.IsNullOrWhiteSpace(cellReference))
            {
                return fallbackIndex;
            }

            var col = 0;
            var hasLetter = false;
            foreach (var ch in cellReference!)
            {
                if (ch >= 'A' && ch <= 'Z')
                {
                    hasLetter = true;
                    col = col * 26 + (ch - 'A' + 1);
                }
                else if (ch >= 'a' && ch <= 'z')
                {
                    hasLetter = true;
                    col = col * 26 + (ch - 'a' + 1);
                }
                else
                {
                    break;
                }
            }

            return hasLetter ? col - 1 : fallbackIndex;
        }

        private static char ResolveDelimiter(string content, string? requested)
        {
            if (!string.IsNullOrEmpty(requested))
            {
                if (string.Equals(requested, "\\t", StringComparison.OrdinalIgnoreCase))
                {
                    return '\t';
                }
                return requested![0];
            }

            var firstLineEnd = content.IndexOfAny(new[] { '\r', '\n' });
            var sample = firstLineEnd > 0 ? content.Substring(0, firstLineEnd) : content;
            var candidates = new[] { ',', ';', '\t', '|' };
            var bestChar = ',';
            var bestCount = 0;
            foreach (var cand in candidates)
            {
                var count = 0;
                foreach (var ch in sample)
                {
                    if (ch == cand) count++;
                }
                if (count > bestCount)
                {
                    bestCount = count;
                    bestChar = cand;
                }
            }
            return bestChar;
        }

        private static bool IsVniExclusiveChar(char c)
        {
            return c == '\u00F1' || c == '\u00D1' || // đ / Đ in VNI
                   c == '\u00F6' || c == '\u00D6' || // ư / Ư in VNI
                   c == '\u00E6' || c == '\u00C6' || // ỉ / Ỉ in VNI
                   c == '\u00EE' || c == '\u00CE' || // ỵ / Ỵ in legacy VNI
                   c == '\u00F8' || c == '\u00D8' || // huyền in VNI
                   c == '\u00FB' || c == '\u00DB' || // hỏi in VNI
                   c == '\u00EF' || c == '\u00CF' || // nặng in VNI
                   c == '\u00E5' || c == '\u00C5' || // ẩ / Ẩ marker in VNI
                   c == '\u00E4' || c == '\u00C4' || // ậ / Ậ marker in VNI
                   c == '\u00FC' || c == '\u00DC' || // ẵ / Ẵ marker in VNI
                   c == '\u00EB' || c == '\u00CB';   // ặ / Ặ marker in VNI
        }

        private static bool IsAmbiguousUnicodeVietnamesePair(char baseLower, char nextLower)
        {
            // Valid Unicode Vietnamese sequences like oà/oá/oã ("Hoàng", "Toàn", "Toán", "Hoá") overlap VNI pairs
            // unless accompanied by exclusive VNI diacritics elsewhere in the string.
            return baseLower == 'o' && (nextLower == '\u00E0' || nextLower == '\u00E1' || nextLower == '\u00E3');
        }

        private static bool IsExclusiveUnicodeVietnamese(char c)
        {
            return (c >= '\u1EA0' && c <= '\u1EF9') ||
                   c == '\u0102' || c == '\u0103' ||
                   c == '\u0110' || c == '\u0111' ||
                   c == '\u0128' || c == '\u0129' ||
                   c == '\u0168' || c == '\u0169' ||
                   c == '\u01A0' || c == '\u01A1' ||
                   c == '\u01AF' || c == '\u01B0';
        }

        private static char ToLatin1Lower(char c)
        {
            if (c >= 'A' && c <= 'Z') return (char)(c + 32);
            if (c >= '\u00C0' && c <= '\u00DE' && c != '\u00D7') return (char)(c + 32);
            return c;
        }

        private static bool IsLatin1Upper(char c) =>
            (c >= 'A' && c <= 'Z') || (c >= '\u00C0' && c <= '\u00DE' && c != '\u00D7');
    }
}

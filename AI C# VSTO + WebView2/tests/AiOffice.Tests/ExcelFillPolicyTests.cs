using AiOffice.Core.Agent;
using AiOffice.Core.Excel;
using Xunit;

namespace AiOffice.Tests;

public sealed class ExcelFillPolicyTests
{
    [Fact]
    public void WriteFingerprintIncludesWorkbookAndSheetIdentity()
    {
        var expected = WorkbookScanAnalyzer.ComputeWriteFingerprint("book-a", "Sheet1", "Data", "A1:B2", "content");
        Assert.NotEqual(expected, WorkbookScanAnalyzer.ComputeWriteFingerprint("book-b", "Sheet1", "Data", "A1:B2", "content"));
        Assert.NotEqual(expected, WorkbookScanAnalyzer.ComputeWriteFingerprint("book-a", "Sheet2", "Data", "A1:B2", "content"));
        Assert.NotEqual(expected, WorkbookScanAnalyzer.ComputeWriteFingerprint("book-a", "Sheet1", "Data", "A1:B3", "content"));
        Assert.NotEqual(expected, WorkbookScanAnalyzer.ComputeWriteFingerprint("book-a", "Sheet1", "Data", "A1:B2", "changed"));
    }

    [Theory]
    [InlineData("Điền vùng này", false)]
    [InlineData("Điền cả dòng ẩn", true)]
    [InlineData("Điền kể cả các cột đang ẩn", true)]
    [InlineData("Điền không bao gồm ô ẩn", false)]
    public void HiddenCellsRequireAnExplicitRequest(string goal, bool expected) =>
        Assert.Equal(expected, ExcelWriteScope.RequestsHiddenCells(goal));
    [Theory]
    [InlineData("0901234567", "General")]
    [InlineData("123456789012", "General")]
    [InlineData("123456789012345", "0")]
    [InlineData("1234567890123456", "General")]
    [InlineData("42", "@")]
    [InlineData("01/02/2026", "@")]
    public void KeepsIdentifiersAndTextColumnsAsStrings(string raw, string format)
    {
        Assert.Equal((raw, "@"), ExcelFillValue.Convert(raw, format, date1904: false));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ConvertsDatesUsingTheWorkbookDateSystem(bool date1904)
    {
        var value = ExcelFillValue.Convert("01/02/2026", "dd/mm/yyyy", date1904);
        Assert.Equal(new DateTime(2026, 2, 1).ToOADate() - (date1904 ? 1462 : 0), value.Value);
        Assert.Equal("dd/mm/yyyy", value.NumberFormat);
        Assert.Equal("01/02/2026", ExcelFillValue.Convert("01/02/2026", "General", date1904).Value);
        Assert.Equal("31/02/2026", ExcelFillValue.Convert("31/02/2026", "dd/mm/yyyy", date1904).Value);
    }

    [Fact]
    public void LongTableFindsLastConstantAcrossGapsAndSamplesOnlyTheTail()
    {
        var rows = Enumerable.Range(4, 247).Select(row => new List<object?> { row == 201 ? "TEST" : null }).ToList();
        var last = ExcelFillScope.LastInputRow(4, rows);
        Assert.Equal(201, last);
        Assert.Equal(202, ExcelFillScope.NextRow(last, 4));
        Assert.Equal(196, ExcelFillScope.FirstSampleRow(last, 4));
        Assert.Equal(4, ExcelFillScope.NextRow(ExcelFillScope.LastInputRow(4, Array.Empty<List<object?>>()), 4));
    }

    [Fact]
    public void TrailingBlankFormulasAndWhitespaceDoNotExtendConfiguredColumns()
    {
        var rows = Enumerable.Range(2, 152).Select(row => new List<object?>
            { row <= 47 ? "TEST-" + row : row % 2 == 0 ? "" : " \t ", row <= 47 ? null : "" }).ToList();
        Assert.Equal(48, ExcelFillScope.NextRow(ExcelFillScope.LastInputRow(2, rows), 2));
        var headers = new[] { new ExcelFillCell { Row = 1, Column = 1, Value = "" },
            new ExcelFillCell { Row = 1, Column = 2, Value = "Mã hàng" }, new ExcelFillCell { Row = 1, Column = 3, Value = "Tên mẫu" },
            new ExcelFillCell { Row = 1, Column = 4, Value = " " } };
        Assert.Equal((2, 3), ExcelFillScope.HeaderBounds(headers, Array.Empty<string>()));
    }

    [Theory]
    [InlineData("19 JAN 2030")]
    [InlineData("19 1月/JAN 2030")]
    [InlineData("2030-01-19")]
    [InlineData("19/01/2030")]
    public void FormatsInternationalDatesForDateAndTextColumns(string raw)
    {
        var serial = new DateTime(2030, 1, 19).ToOADate();
        Assert.Equal(serial, ExcelFillValue.Convert(raw, "dd/mm/yyyy", false).Value);
        Assert.Equal(("19/01/2030", "@"), ExcelFillValue.Convert(raw, "@", false, ExcelFillField.Date));
        Assert.Equal(("19/01/2030", "General"), ExcelFillValue.Convert(raw, "General", false, sample: "09/02/2031"));
    }

    [Fact]
    public void UsesDestinationConventionsForSexNameAndIdentifiers()
    {
        Assert.Equal("Nam", ExcelFillValue.Convert("男/M", "@", false, ExcelFillField.Sex, "Nữ").Value);
        Assert.Equal("F", ExcelFillValue.Convert("女/F", "General", false, ExcelFillField.Sex, "M").Value);
        Assert.Equal("ALPHA BETA", ExcelFillValue.Convert("Alpha, Beta", "@", false, ExcelFillField.Name, "TEST PERSON").Value);
        Assert.Equal("Alpha, Beta", ExcelFillValue.Convert("ALPHA, BETA", "General", false, ExcelFillField.Name, "Demo, Person").Value);
        Assert.Equal(("000015", "@"), ExcelFillValue.Convert("000015", "0", false, ExcelFillField.Identifier));
        Assert.Equal("000015", ExcelFillValue.MatchKey(15d, ExcelFillField.Identifier, "000000", false));
        Assert.False(ExcelFillValue.TryReadDate("19 2月/JAN 2030", out _));
    }

    [Fact]
    public void ComparesOnlyWrittenFieldsAndDetectsUniqueCatalogKeys()
    {
        static (int, IReadOnlyDictionary<int, string>) Row(int index, string code, object day, string name) =>
            (index, new Dictionary<int, string> {
                [1] = ExcelFillValue.MatchKey(code, ExcelFillField.Identifier, "General", false),
                [2] = ExcelFillValue.MatchKey(day, ExcelFillField.Date, "dd/mm/yyyy", false),
                [3] = ExcelFillValue.MatchKey(name, ExcelFillField.Name, "General", false) });
        var proposed = new[] { Row(8, "  TEST-01 ", "12 2月/FEB 2031", "  demo   name "),
            Row(9, "test02", "2031-03-02", "Second") };
        var extra = Row(2, "test01", new DateTime(2031, 2, 12).ToOADate(), "Demo Name");
        var existing = new[] { (extra.Item1, (IReadOnlyDictionary<int, string>)new Dictionary<int, string>(extra.Item2) { [4] = "IGNORED" }),
            Row(3, " test-02", "01/03/2031", "Old") };
        Assert.Equal(new (int, int, int?)[] { (8, 2, null), (9, 3, 1) }, ExcelFillDuplicates.Find(proposed, existing, new[] { 1 }));
        Assert.Equal((8, 2, null), Assert.Single(ExcelFillDuplicates.Find(proposed,
            existing.Append(Row(4, "TEST02", "05/03/2031", "Other")), new[] { 1 })));
    }

    [Theory]
    [InlineData('P', ExcelMrzKind.Passport, ExcelFillField.PassportExpiry, ExcelFillField.VisaExpiry)]
    [InlineData('V', ExcelMrzKind.Visa, ExcelFillField.VisaExpiry, ExcelFillField.PassportExpiry)]
    public void ChecksMrzDigitsAndSeparatesDocumentExpiry(char prefix, ExcelMrzKind kind, ExcelFillField allowed, ExcelFillField denied)
    {
        var lines = SyntheticMrz(prefix);
        var document = ExcelMrz.Parse(lines);
        Assert.NotNull(document);
        Assert.Equal(kind, document.Kind);
        Assert.True(document.Supports(allowed, "19 1月/JAN 2030"));
        Assert.False(document.Supports(denied, "19/01/2030"));
        Assert.False(document.Supports(allowed, "20/01/2030"));
        Assert.True(document.Supports(ExcelFillField.PassportNumber, "ZZ0000001"));
        lines[1] = lines[1][..9] + (lines[1][9] == '0' ? '9' : '0') + lines[1][10..];
        Assert.Null(ExcelMrz.Parse(lines));
    }

    internal static string[] SyntheticMrz(char prefix)
    {
        static char Digit(string part)
        {
            int[] weights = [7, 3, 1];
            return (char)('0' + part.Select((c, i) => (c == '<' ? 0 : char.IsLetter(c) ? c - 'A' + 10 : c - '0') *
                weights[i % weights.Length]).Sum() % 10);
        }
        const string id = "ZZ0000001", dob = "010101", expiry = "300119";
        var prefixPart = $"{id}{Digit(id)}XXZ{dob}{Digit(dob)}M{expiry}{Digit(expiry)}";
        var optional = new string('<', 14);
        var checkedPart = prefixPart + optional + Digit(optional);
        var second = prefix == 'P' ? checkedPart + Digit(checkedPart[..10] + checkedPart[13..20] + checkedPart[21..]) :
            prefixPart + new string('<', 16);
        return [$"{prefix}<XXZEXAMPLE<<TEST".PadRight(44, '<'), second];
    }

    [Fact]
    public void CopiesRelativeFormulaOnlyToEmptyDestinations()
    {
        const string amount = "=RC[-2]*RC[-1]";
        Assert.True(ExcelFillScope.InheritFormula(amount, null, destinationHasFormula: false));
        Assert.False(ExcelFillScope.InheritFormula(amount, null, destinationHasFormula: true));
        Assert.False(ExcelFillScope.InheritFormula(amount, 0d, destinationHasFormula: false));
        Assert.False(ExcelFillScope.InheritFormula(null, null, destinationHasFormula: false));
        Assert.False(ExcelFillScope.CanWrite(0d, false, false, allowUpdate: false));
        Assert.True(ExcelFillScope.CanWrite(0d, false, false, allowUpdate: true));
        Assert.False(ExcelFillScope.CanWrite(null, true, false, allowUpdate: true));
        Assert.False(ExcelFillScope.CanWrite(null, false, true, allowUpdate: true));
    }
}

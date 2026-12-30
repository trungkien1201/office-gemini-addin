using AiOffice.Core.Config;
using AiOffice.Core.Excel;
using Xunit;

namespace AiOffice.Tests;

public sealed class ExcelQualityAnalyzerTests
{
    [Fact]
    public void FindsErrorsPastOldBoundariesAndKeepsTextKeysDistinctFromNumbers()
    {
        var report = new ExcelQualityReport();
        var analyzer = new ExcelQualityAnalyzer(report, new[] { 201 }, new[] { 1 }, 1, true);
        analyzer.Observe(1, 201, "#REF!", true, "#REF!");
        analyzer.Observe(5001, 201, "#REF!", true, "#REF!");
        analyzer.Observe(5002, 201, "", true, null);
        analyzer.Observe(5003, 201, null, false, null);
        analyzer.Observe(5004, 201, 0d, false, null);
        analyzer.Observe(2, 1, "001", false, null);
        analyzer.Observe(3, 1, 1d, false, null);
        analyzer.Observe(4, 1, "001", false, null);
        analyzer.Observe(5, 1, " ", false, null);
        Assert.Equal("GS5001", Assert.Single(report.Issues, issue => issue.Kind == "formula").Address);
        Assert.Equal(1, report.Counts["emptyFormula"]);
        Assert.Equal(1, report.Counts["blank"]);
        Assert.Equal(new[] { 2, 4 }, report.Issues.Where(issue => issue.Kind == "duplicate").Select(issue => issue.Row));
        Assert.Equal(new[] { 1, 201 }, ExcelQualityAnalyzer.ParseColumns("A,GS,A"));
        Assert.Throws<ArgumentException>(() => ExcelQualityAnalyzer.ParseColumns("A,XYZ"));
    }

    [Fact]
    public void PresetRoundTripAndCorruptConfigDoesNotReplaceOriginal()
    {
        var folder = Directory.CreateTempSubdirectory();
        var file = Path.Combine(folder.FullName, "office_presets.json");
        try
        {
            var store = new OfficePresetStore(folder.FullName);
            Assert.Equal(5, store.Load().Count);
            var item = new OfficePreset { Host = "excel", Action = "quality", Name = "Fixture",
                Quality = new ExcelQualityRequest { KeyColumns = "GS" } };
            Assert.Contains(store.Save(item), preset => preset.Id == item.Id);
            Assert.Contains(new OfficePresetStore(folder.FullName).Load(), preset => preset.Quality?.KeyColumns == "GS");
            item.Host = "word";
            Assert.Throws<ArgumentException>(() => store.Save(item));
            item.Host = "excel";
            item.Action = "COM.Execute";
            Assert.Throws<ArgumentException>(() => store.Save(item));
            File.WriteAllText(file, "bad fixture");
            Assert.Throws<InvalidDataException>(() => store.Delete(item.Id));
            Assert.Equal("bad fixture", File.ReadAllText(file));
        }
        finally
        {
            if (File.Exists(file)) File.Delete(file);
            folder.Delete();
        }
    }
}

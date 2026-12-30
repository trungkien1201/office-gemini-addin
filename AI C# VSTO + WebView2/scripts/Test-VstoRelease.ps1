[CmdletBinding()]
param(
    [string]$WordPayload,
    [string]$ExcelPayload
)

$ErrorActionPreference = 'Stop'
if (!$WordPayload -and !$ExcelPayload) { throw 'Specify at least one Office payload folder.' }
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (!(Test-Path -LiteralPath $compiler)) { throw '.NET Framework compiler was not found.' }
$scratch = New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ('aioffice-release-smoke-' + [Guid]::NewGuid().ToString('N')))
$program = @'
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

internal static class ReleaseSmoke
{
    private const string ChatKey = "gemini_chat_history";
    private const string Fixture = "SYNTHETIC_PRIVATE_CHAT";
    private static readonly CancellationToken Ct = CancellationToken.None;
    private static Assembly core;

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

    [STAThread]
    public static int Main(string[] args)
    {
        try
        {
            core = Assembly.Load("AiOffice.Core");
            TestProtectedConfig();
            if (args[0] == "Word") TestWord(); else TestExcel();
            Console.WriteLine("PASS " + args[0] + " Release payload smoke.");
            return 0;
        }
        catch (Exception error)
        {
            Console.Error.WriteLine(error.GetBaseException());
            return 1;
        }
    }

    private static void Check(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    private static object Call(object target, string method, params object[] arguments)
    {
        return target.GetType().GetMethod(method).Invoke(target, arguments);
    }

    private static object Await(object operation)
    {
        var task = (Task)operation;
        var deadline = DateTime.UtcNow.AddSeconds(100);
        while (!task.IsCompleted)
        {
            if (DateTime.UtcNow >= deadline) throw new TimeoutException("Office smoke timed out.");
            Application.DoEvents();
            Thread.Sleep(15);
        }
        task.GetAwaiter().GetResult();
        var result = operation.GetType().GetProperty("Result");
        return result == null ? null : result.GetValue(operation, null);
    }

    private static object Adapter(string host, object app)
    {
        var sta = Assembly.Load("AiOffice.VstoCommon").GetType("AiOffice.VstoCommon.StaThreadInvoker")
            .GetMethod("CreatePersistent").Invoke(null, null);
        var addin = "AiOffice." + host + "Addin";
        return Activator.CreateInstance(Assembly.Load(addin).GetType(addin + "." + host + "ComExecutor"), app, sta);
    }

    private static void TestProtectedConfig()
    {
        var folder = Path.Combine(Environment.CurrentDirectory, "synthetic-config");
        Directory.CreateDirectory(folder);
        var path = Path.Combine(folder, "shared_ai_config.json");
        File.WriteAllText(path, "{\"apiKey\":\"SYNTHETIC_KEY\"}");
        var config = Activator.CreateInstance(core.GetType("AiOffice.Core.Config.SharedConfigService"), folder);
        dynamic loaded = Call(config, "Load");
        Check(loaded.ApiKey == "SYNTHETIC_KEY" && !File.ReadAllText(path).Contains("SYNTHETIC_KEY"),
            "DPAPI migration failed in the deployed .NET Framework payload.");
    }

    private static void TestWord()
    {
        var blockType = core.GetType("AiOffice.Core.Word.SemanticDocxBlock");
        dynamic block = Activator.CreateInstance(blockType);
        block.Type = "paragraph";
        block.Text = "Initial synthetic paragraph.";
        dynamic blocks = Activator.CreateInstance(typeof(List<>).MakeGenericType(blockType));
        blocks.Add(block);
        var render = core.GetType("AiOffice.Core.Word.WordDocxRenderer").GetMethod("RenderDocxBytes");
        var path = Path.Combine(Environment.CurrentDirectory, "synthetic.docx");
        File.WriteAllBytes(path, (byte[])render.Invoke(null, new object[] { blocks, null, false, true }));
        block.Text = "SYNTHETIC_OPENXML_INSERT";
        var data = (byte[])render.Invoke(null, new object[] { blocks, null, false, true });
        Check((bool)core.GetType("AiOffice.Core.Word.WordWriteContent").GetMethod("IsCleanDocx")
            .Invoke(null, new object[] { data }), "Packaged IsCleanDocx did not validate a synthetic DOCX.");
        var existingWordIds = new HashSet<int>(Process.GetProcessesByName("WINWORD").Select(process => process.Id));
        dynamic word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        dynamic document = null;
        bool ownsWord = false;
        try
        {
            Check(word.Documents.Count == 0, "The Word automation object belongs to a session already in use.");
            document = word.Documents.Add();
            uint processId;
            GetWindowThreadProcessId(new IntPtr((int)document.ActiveWindow.Hwnd), out processId);
            ownsWord = processId != 0 && !existingWordIds.Contains((int)processId);
            Check(ownsWord, "Could not verify ownership of the isolated Word process.");
            document.Close(0);
            document = null;
            word.DisplayAlerts = 0;
            document = word.Documents.Open(path);
            var adapter = Adapter("Word", word);
            TestSmartWordFixture(word, adapter, (object)document, path, render, (object)blocks, (object)block);
            TestSelectedWordParagraph(word, adapter);
            var key = Await(Call(adapter, "GetAgentDocumentKeyAsync", Ct));
            dynamic result = Await(Call(adapter, "InsertFormattedWordAsync", data, "end", key, null, Ct));
            Check(result.Success && ((string)document.Content.Text).Contains("SYNTHETIC_OPENXML_INSERT"),
                "Packaged Word did not insert DOCX: " + result.Error);
            Check(document.Undo(1) && !((string)document.Content.Text).Contains("SYNTHETIC_OPENXML_INSERT"),
                "Word native Undo did not remove the grouped insertion.");
            document.Variables.Add(ChatKey, Fixture);
            Await(Call(adapter, "RemoveDocumentSettingAsync", ChatKey, Ct));
            Await(Call(adapter, "SetDocumentSettingAsync", ChatKey, Fixture, Ct));
            document.Save();
            document.Close(0);
            document = null;
            CheckNoChat(path);
            document = word.Documents.Open(path, false, true);
            key = Await(Call(adapter, "GetAgentDocumentKeyAsync", Ct));
            dynamic readOnly = Await(Call(adapter, "InsertFormattedWordAsync", data, "end", key, null, Ct));
            Check(!readOnly.Success && ((string)readOnly.Error).Contains("chỉ đọc"), "Word ReadOnly was not rejected.");
            document.Close(0);
            document = word.Documents.Open(path);
            var end = (int)document.Content.End - 1;
            dynamic table = document.Tables.Add(document.Range(end, end), 1, 1);
            dynamic cell = table.Cell(1, 1).Range;
            cell.Text = "Table fixture";
            int start = (int)cell.Start + 1;
            document.Range(start, start).Select();
            key = Await(Call(adapter, "GetAgentDocumentKeyAsync", Ct));
            dynamic inCell = Await(Call(adapter, "InsertFormattedWordAsync", data, "cursor", key, null, Ct));
            Check(inCell.Success && inCell.WriteCheck.Verified && ((string)table.Cell(1, 1).Range.Text).Contains("SYNTHETIC_OPENXML_INSERT"),
                "Cell insert/verify failed: " + inCell.Error + " " + (inCell.WriteCheck == null ? "" : inCell.WriteCheck.Summary));
            document.TrackRevisions = true;
            dynamic tracked = Await(Call(adapter, "InsertFormattedWordAsync", data, "end", key, null, Ct));
            Check(tracked.Success && tracked.WriteCheck.Verified && document.Revisions.Count > 0 && tracked.WordUndoId == null,
                "Tracked insert/readback or conservative Undo failed: " + tracked.Error + " " +
                (tracked.WriteCheck == null ? "" : tracked.WriteCheck.Summary));
            document.Close(0);
            document = null;
            dynamic view = word.ProtectedViewWindows.Open(path);
            try
            {
                dynamic protectedResult = Await(Call(adapter, "InsertFormattedWordAsync", data, "end", null, null, Ct));
                Check(!protectedResult.Success && ((string)protectedResult.Error).Contains("Protected View"),
                    "Word Protected View allowed a write.");
            }
            finally { view.Close(); }
            document = word.Documents.Open(path);
            blocks.Clear();
            for (int index = 0; index < 32; index++)
            {
                dynamic paragraph = Activator.CreateInstance(blockType);
                paragraph.Type = "paragraph";
                paragraph.Text = string.Concat(Enumerable.Repeat("Synthetic content for page previews. ", 52));
                blocks.Add(paragraph);
            }
            data = (byte[])render.Invoke(null, new object[] { blocks, null, false, true });
            key = Await(Call(adapter, "GetAgentDocumentKeyAsync", Ct));
            dynamic multipage = Await(Call(adapter, "InsertFormattedWordAsync", data, "end", key, null, Ct));
            Check(multipage.Success && multipage.TransientPreviews != null && multipage.TransientPreviews.Count == 2,
                "A long Word insertion did not return both page previews: " + multipage.Error);
        }
        finally
        {
            if (document != null) document.Close(0);
            if (ownsWord) word.Quit(0);
        }
    }

    private static void TestSelectedWordParagraph(dynamic word, object adapter)
    {
        dynamic first = word.Documents.Add();
        dynamic other = null;
        try
        {
            var fixtureText = "First synthetic paragraph\rMiddle synthetic paragraph\rLast synthetic paragraph";
            first.Content.Text = fixtureText;
            first.Paragraphs[1].Range.Font.Name = "Arial";
            first.Paragraphs[1].Range.Font.Size = 16;
            first.Paragraphs[1].Range.Font.Bold = -1;
            first.Paragraphs[1].Range.ParagraphFormat.SpaceAfter = 12;
            first.Paragraphs[3].Range.Font.Name = "Calibri";
            first.Paragraphs[3].Range.Font.Italic = -1;
            first.Paragraphs[3].Range.ParagraphFormat.Alignment = 2;
            string neighbors = ParagraphAppearance(first.Paragraphs[1].Range) + "|" + ParagraphAppearance(first.Paragraphs[3].Range);
            dynamic selected = first.Paragraphs[2].Range;
            selected.Select();
            dynamic capture = Await(Call(adapter, "CaptureAgentSelectionAsync", Ct));
            var requestType = core.GetType("AiOffice.Core.Agent.WordScopedWrite");
            var paragraphsType = core.GetType("AiOffice.Core.Host.WordParagraphEditRequest");
            dynamic request = Activator.CreateInstance(requestType);
            dynamic paragraphs = Activator.CreateInstance(paragraphsType);
            request.Operation = (dynamic)Enum.Parse(core.GetType("AiOffice.Core.Agent.WordWriteOperation"), "EditParagraphs");
            paragraphs.Action = "replace";
            paragraphs.ParagraphIndex = 2;
            paragraphs.Text = "Revised synthetic paragraph";
            paragraphs.SelectedStart = capture.Start;
            paragraphs.SelectedEnd = capture.End;
            request.Paragraphs = paragraphs;
            var key = (string)capture.DocumentKey;
            dynamic replaced = Await(Call(adapter, "ExecuteScopedWordWriteAsync", request, key, null, Ct));
            Check(replaced.Success && (string)first.Paragraphs[2].Range.Text == "Revised synthetic paragraph\r" &&
                ParagraphAppearance(first.Paragraphs[1].Range) + "|" + ParagraphAppearance(first.Paragraphs[3].Range) == neighbors,
                "Selected paragraph edit changed the wrong text or altered neighboring format.");
            Check(replaced.WordUndoId != null, "Selected paragraph did not register a guarded Undo.");
            dynamic undone = Await(Call(adapter, "RestoreWordWriteAsync", replaced.WordUndoId, Ct));
            Check(undone.Success && ((string)first.Content.Text).TrimEnd('\r') == fixtureText &&
                ParagraphAppearance(first.Paragraphs[1].Range) + "|" + ParagraphAppearance(first.Paragraphs[3].Range) == neighbors,
                "Selected paragraph Undo did not restore the fixture.");
            first.Paragraphs[3].Range.Select();
            Check(!TrySelectedWordWrite(adapter, request, key) && ((string)first.Content.Text).TrimEnd('\r') == fixtureText,
                "Write was not blocked after the user changed the selection.");
            other = word.Documents.Add();
            other.Content.Text = fixtureText;
            other.Paragraphs[2].Range.Select();
            Check(!TrySelectedWordWrite(adapter, request, key) && ((string)other.Content.Text).TrimEnd('\r') == fixtureText &&
                ((string)first.Content.Text).TrimEnd('\r') == fixtureText, "Write was not blocked after switching documents.");
            Console.WriteLine("PASS Word COM selected paragraph, adjacent text and formatting, Undo, changed selection/document.");
        }
        finally
        {
            if (other != null) other.Close(0);
            first.Close(0);
        }
    }

    private static bool TrySelectedWordWrite(object adapter, object request, string key)
    {
        try
        {
            dynamic result = Await(Call(adapter, "ExecuteScopedWordWriteAsync", request, key, null, Ct));
            return result.Success;
        }
        catch (InvalidOperationException error)
        {
            if (error.Message.Contains("Vùng chọn đã đổi")) return false;
            throw;
        }
    }

    private static string ParagraphAppearance(dynamic range)
    {
        return String.Join("|", (string)range.Text, range.Font.Name, range.Font.Size, range.Font.Bold, range.Font.Italic,
            range.ParagraphFormat.Alignment, range.ParagraphFormat.SpaceAfter);
    }

    private static void TestSmartWordFixture(dynamic word, object adapter, dynamic document, string original,
        MethodInfo render, object fixtureBlocks, dynamic block)
    {
        var engine = core.GetType("AiOffice.Core.Word.WordMailMergeEngine");
        var capture = "CaptureSmartTemplateAsync";
        var originalBytes = ReadSharedWordFixture(original);
        dynamic saved = Await(Call(adapter, capture, original, Ct));
        Check(((byte[])saved.Bytes).SequenceEqual(originalBytes), "Capture altered the saved template.");
        var active = Await(Call(adapter, capture, null, Ct));
        var revision = (string)active.GetType().GetProperty("Revision").GetValue(active, null);
        dynamic activeAgain = Await(Call(adapter, capture, null, Ct));
        Check((string)activeAgain.Revision == revision, "Active Word snapshot is unstable.");
        block.Text = "Fixture {{HoTen}}";
        byte[] template = (byte[])render.Invoke(null, new object[] { fixtureBlocks, null, false, true });
        int count = word.Documents.Count;
        var elapsed = Stopwatch.StartNew();
        for (int row = 1; row <= 10; row++)
        {
            var fields = new Dictionary<string, string> { { "brace:HoTen", "Sample " + row } };
            byte[] rendered = (byte[])engine.GetMethod("RenderSmartRecord").Invoke(null, new object[] { template, fields });
            var pdf = Path.Combine(Environment.CurrentDirectory, "smart-template-" + row + ".pdf");
            Await(Call(adapter, "ExportSmartTemplatePdfAsync", rendered, pdf, Ct));
            Check(System.Text.Encoding.ASCII.GetString(File.ReadAllBytes(pdf), 0, 5) == "%PDF-", "Word did not export PDF.");
        }
        Check(word.Documents.Count == count && ReadSharedWordFixture(original).SequenceEqual(originalBytes),
            "Smart export closed a user document or changed the original.");
        var originalText = (string)document.Content.Text;
        document.Content.InsertAfter("Synthetic unsaved revision");
        dynamic unsaved = Await(Call(adapter, capture, null, Ct));
        Check((string)unsaved.Revision != revision && ((byte[])unsaved.Bytes).Length > 0 && document.Undo(1),
            "Unsaved Word capture or revision tracking failed.");
        Check((string)document.Content.Text == originalText, "Synthetic undo did not restore fixture.");
        Console.WriteLine("PASS Word Smart Template COM: 10 PDFs, original hash, active/unsaved snapshot and document lifetime. ms=" +
            elapsed.ElapsedMilliseconds);
    }

    private static byte[] ReadSharedWordFixture(string path)
    {
        using (var reader = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var bytes = new MemoryStream())
        {
            reader.CopyTo(bytes);
            return bytes.ToArray();
        }
    }

    private static void TestExcel()
    {
        var existingExcel = new HashSet<int>(Process.GetProcessesByName("EXCEL").Select(process => process.Id));
        dynamic excel = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
        dynamic book = null;
        bool ownsExcel = false;
        try
        {
            uint pid;
            GetWindowThreadProcessId(new IntPtr((int)excel.Hwnd), out pid);
            ownsExcel = pid != 0 && !existingExcel.Contains((int)pid) && excel.Workbooks.Count == 0;
            Check(ownsExcel, "Excel did not create a separate fixture process.");
            excel.DisplayAlerts = false;
            book = excel.Workbooks.Add();
            var adapter = Adapter("Excel", excel);
            dynamic sheet = book.ActiveSheet;
            sheet.Range["A1"].Value2 = "Item";
            sheet.Range["A2"].Value2 = "visible";
            sheet.Range["A3"].Value2 = "filtered";
            sheet.Range["A1:B3"].AutoFilter(1, "visible");
            var matrix = new List<List<string>> { new List<string> { "first", "second" } };
            dynamic hidden = Await(Call(adapter, "UpdateRangeAsync", matrix, null, true, "A3:B3", null, Ct));
            Check(hidden.Success && (string)sheet.Range["A3"].Value2 == "filtered" && sheet.Range["B3"].Value2 == null,
                "Filtered-out row was modified.");
            sheet.ShowAllData();
            dynamic wide = Await(Call(adapter, "UpdateRangeAsync", matrix, null, true, "A2", null, Ct));
            Check(!wide.Success && (string)sheet.Range["A2"].Value2 == "visible", "Matrix grew past its target.");
            sheet.Range["A2"].Locked = false;
            sheet.Range["B2"].Formula = "=1";
            sheet.Range["C2"].Value2 = "locked";
            sheet.Protect();
            dynamic locked = Await(Call(adapter, "UpdateRangeAsync",
                new List<List<string>> { new List<string> { "first", "", "third" } }, null, true, "A2:C2", null, Ct));
            Check(!locked.Success && !locked.PartialWrite && (string)sheet.Range["A2"].Value2 == "visible",
                "A write touching locked cells was partially applied.");
            sheet.Unprotect();
            sheet.Range["B2"].EntireColumn.Hidden = true;
            sheet.Range["C2:D2"].FormulaArray = "=1";
            dynamic failedBlock = Await(Call(adapter, "UpdateRangeAsync",
                new List<List<string>> { new List<string> { "first", "", "third" } }, null, false, "A2:C2", null, Ct));
            Check(!failedBlock.Success && !failedBlock.PartialWrite && failedBlock.Details == null &&
                (string)sheet.Range["A2"].Value2 == "visible" && excel.EnableEvents && excel.ScreenUpdating,
                "Excel did not roll back the first block when writing part of an array failed.");
            var target = Await(Call(adapter, "CaptureAgentSelectionAsync", Ct));
            var begin = core.GetType("AiOffice.Core.Excel.ExcelWriteScope").GetMethod("Begin");
            using ((IDisposable)begin.Invoke(null, new object[] { target, false }))
            {
                dynamic right = Await(Call(adapter, "UpdateRangeAsync", matrix, null, true, "E2:F2", null, Ct));
                Check(right.Success && (string)sheet.Range["E2"].Value2 == "first",
                    "A stable target in a new workbook was rejected: " + right.Error);
            }
            dynamic other = excel.Workbooks.Add();
            try
            {
                using ((IDisposable)begin.Invoke(null, new object[] { target, false }))
                {
                    dynamic wrong = Await(Call(adapter, "UpdateRangeAsync", matrix, null, true, "A1:B1", null, Ct));
                    Check(!wrong.Success && other.ActiveSheet.Range["A1"].Value2 == null, "The write reached a different workbook.");
                }
            }
            finally { other.Close(false); }
            book.Activate();
            dynamic dropdown = sheet.Range["H2"];
            dropdown.Validation.Add(3, 1, 1, "RED,BLUE");
            dynamic invalid = Await(Call(adapter, "UpdateRangeAsync", new List<List<string>> { new List<string> { "GREEN" } },
                null, true, "H2", null, Ct));
            Check(!invalid.Success && dropdown.Value2 == null && ((string)invalid.Error).Contains("dropdown"), "Dropdown accepted invalid value.");

            dynamic totalsSheet = book.Worksheets.Add();
            totalsSheet.Range["A1"].Value2 = "Item";
            totalsSheet.Range["A2"].Value2 = "known";
            totalsSheet.Range["B1"].Value2 = "Count";
            totalsSheet.Range["B2"].Value2 = "2";
            dynamic table = totalsSheet.ListObjects.Add(1, totalsSheet.Range["A1:B2"], Type.Missing, 1);
            table.ShowTotals = true;
            table.TotalsRowRange.Cells[1, 2].Formula = "=SUM(B2)";
            totalsSheet.Range["A2"].Select();
            dynamic fill = Await(Call(adapter, "CaptureExcelFillAsync", Ct, "điền vào bảng này"));
            Check(fill.NextRow == 3 && fill.Error == null, "Total Row prevented a table proposal.");
            var editType = core.GetType("AiOffice.Core.Agent.ExcelFillEdit");
            dynamic edits = Activator.CreateInstance(typeof(List<>).MakeGenericType(editType));
            dynamic edit = Activator.CreateInstance(editType);
            edit.Address = "A3"; edit.NewValue = "new-row";
            edits.Add(edit);
            dynamic appended = Await(Call(adapter, "ApplyExcelFillAsync", fill, edits, Ct, false, null));
            Check(appended.Success && (string)totalsSheet.Range["A3"].Value2 == "new-row" && table.TotalsRowRange.Row == 4,
                "Table insertion before Total Row failed: " + appended.Error);
            var snapshot = appended.Details.GetType().GetProperty("snapshot").GetValue(appended.Details, null);
            dynamic restored = Await(Call(adapter, "RestoreSnapshotAsync", snapshot, Ct));
            Console.WriteLine("Total Row after Undo: row=" + table.TotalsRowRange.Row + " formula=" +
                table.TotalsRowRange.Cells[1, 2].Formula + " result=" + restored.Success);
            Check(restored.Success && table.TotalsRowRange.Row == 3 && (string)table.TotalsRowRange.Cells[1, 2].Formula == "=SUM(B2)",
                "Table Undo did not restore Total Row: " + restored.Error);
            TestQualityFixture(excel, book, adapter);
            TestSmartExcelFixture(book, adapter);
            const string settingsNamespace = "urn:aioffice:vsto:settings";
            book.CustomXMLParts.Add("<AiOfficeSetting xmlns=\"" + settingsNamespace + "\" key=\"" + ChatKey +
                "\"><Value>" + Fixture + "</Value></AiOfficeSetting>");
            Await(Call(adapter, "RemoveDocumentSettingAsync", ChatKey, Ct));
            Await(Call(adapter, "SetDocumentSettingAsync", ChatKey, Fixture, Ct));
            var path = Path.Combine(Environment.CurrentDirectory, "synthetic.xlsx");
            book.SaveAs(path, 51);
            book.Close(false);
            book = null;
            CheckNoChat(path);
        }
        finally
        {
            if (book != null) book.Close(false);
            if (ownsExcel) excel.Quit();
        }
    }

    private static dynamic ScanQuality(dynamic adapter, object options, CancellationToken ct, bool stopAfterBlock = false)
    {
        var core = Assembly.Load("AiOffice.Core");
        var type = core.GetType("AiOffice.Core.Excel.ExcelQualityReport");
        var relay = new QualityProgress(ct, stopAfterBlock);
        var method = typeof(QualityProgress).GetMethod("Report").MakeGenericMethod(type);
        var callback = Delegate.CreateDelegate(typeof(Action<>).MakeGenericType(type), relay, method);
        return Await(Call((object)adapter, "ScanQualityAsync", options, callback, relay.Token));
    }

    private sealed class QualityProgress
    {
        private readonly CancellationTokenSource source;
        private readonly bool stop;
        public QualityProgress(CancellationToken token, bool stopAfterBlock)
        { source = CancellationTokenSource.CreateLinkedTokenSource(token); stop = stopAfterBlock; }
        public CancellationToken Token { get { return source.Token; } }
        public void Report<T>(T report) { if (stop) source.Cancel(); }
    }

    private static void FailQualityChart<TCharts, TRange>(TCharts chartCollection, TRange summaryRange)
    {
        dynamic charts = chartCollection;
        dynamic range = summaryRange;
        charts.Add(190, 15, 360, 220);
        range.Worksheet.Protect();
        charts.Add(190, 260, 360, 220);
    }

    private static void TestQualityFixture(dynamic excel, dynamic workbook, dynamic adapter)
    {
        var core = Assembly.Load("AiOffice.Core");
        var type = core.GetType("AiOffice.Core.Excel.ExcelQualityRequest");
        dynamic fixture = workbook.Worksheets.Add();
        fixture.Name = "FixtureSource";
        fixture.Range["A1"].Value2 = "Key";
        fixture.Range["A2:A4"].NumberFormat = "@";
        fixture.Range["A2"].Value2 = "001";
        fixture.Range["A3"].Value2 = "1";
        fixture.Range["A4"].Value2 = "001";
        fixture.Range["GS5001"].Formula = "=1/0";
        fixture.Range["B2"].Formula = "=\"\"";
        fixture.Range["B3"].Formula = "=0";
        fixture.Range["B5"].Font.Name = "Calibri";
        fixture.Range["B5"].ColumnWidth = 18;
        var path = Path.Combine(Environment.CurrentDirectory, "quality-fixture.xlsx");
        workbook.SaveAs(path, 51);
        var optionsType = core.GetType("AiOffice.Core.Host.ExcelFormatOptions");
        dynamic conditional = Activator.CreateInstance(optionsType);
        conditional.TargetAddress = "B5";
        conditional.ConditionalOnly = true;
        conditional.ConditionalFormatType = "blank";
        dynamic colored = Await(Call((object)adapter, "StandardFormatExcelAsync", conditional, Ct));
        Check(colored.Success && (string)fixture.Range["B5"].Font.Name == "Calibri" &&
            Convert.ToDouble(fixture.Range["B5"].ColumnWidth) == 18 && fixture.Range["B5"].FormatConditions.Count == 1,
            "Conditional formatting changed the base font/width or did not create the rule.");
        var colorUndo = colored.Details.GetType().GetProperty("snapshot").GetValue(colored.Details, null);
        dynamic uncolored = Await(Call((object)adapter, "RestoreSnapshotAsync", colorUndo, Ct));
        Check(uncolored.Success && fixture.Range["B5"].FormatConditions.Count == 0, "Conditional Undo failed.");
        fixture.Range["B6"].Value2 = 1.75;
        fixture.Range["B7"].Value2 = 1.25;
        conditional.TargetAddress = "B6:B7";
        conditional.ConditionalFormatType = "between";
        conditional.ConditionalFormula1 = "1.5";
        conditional.ConditionalFormula2 = "2";
        dynamic numeric = Await(Call((object)adapter, "StandardFormatExcelAsync", conditional, Ct));
        Check(numeric.Success && fixture.Range["B6"].DisplayFormat.Interior.Color != fixture.Range["B7"].DisplayFormat.Interior.Color,
            "Conditional formatting did not interpret the numeric thresholds.");
        var numericUndo = numeric.Details.GetType().GetProperty("snapshot").GetValue(numeric.Details, null);
        dynamic restoredNumeric = Await(Call((object)adapter, "RestoreSnapshotAsync", numericUndo, Ct));
        Check(restoredNumeric.Success, "Numeric conditional Undo failed.");
        dynamic options = Activator.CreateInstance(type);
        options.Scope = "sheet";
        options.HeaderRow = 1;
        options.KeyColumns = "A";
        options.RequiredColumns = "B";
        dynamic cancelled = ScanQuality(adapter, options, Ct, true);
        Check(!cancelled.Complete && cancelled.ScannedCells > 0 && cancelled.ScannedCells < cancelled.TotalCells,
            "Cancelled scan did not report a partial range.");
        dynamic report = ScanQuality(adapter, options, Ct);
        Check(report.Complete && report.Counts["formula"] == 1 && report.Counts["emptyFormula"] == 1 &&
            report.Counts["duplicate"] == 2 && report.ScannedCells >= 5001L * 201, "Full quality scan missed a fixture.");
        dynamic other = excel.Workbooks.Add();
        try
        {
            other.ActiveSheet.Name = "FixtureSource";
            dynamic wrongTarget = Await(Call((object)adapter, "ApplyQualityAsync", report, new[] { "formula" }, "MustNotExist", Ct));
            Check(!wrongTarget.Success && other.ActiveSheet.Range["GS5001"].FormatConditions.Count == 0,
                "Quality apply wrote to a different active workbook.");
        }
        finally { other.Close(false); workbook.Activate(); fixture.Activate(); }
        fixture.Protect();
        dynamic locked = Await(Call((object)adapter, "ApplyQualityAsync", report, new[] { "formula" }, null, Ct));
        Check(!locked.Success, "Quality applied to protected sheet.");
        fixture.Unprotect();
        dynamic conflict = Await(Call((object)adapter, "ApplyQualityAsync", report, new[] { "formula" }, "FixtureSource", Ct));
        Check(!conflict.Success, "Quality accepted an existing sheet name.");
        fixture.Range["GS5001"].Formula = "=1";
        dynamic stale = Await(Call((object)adapter, "ApplyQualityAsync", report, new[] { "formula" }, null, Ct));
        Check(!stale.Success, "Quality accepted stale data.");
        fixture.Range["GS5001"].Formula = "=1/0";
        var applyCore = ((object)adapter).GetType().GetMethod("ApplyQualityCoreAsync", BindingFlags.Instance | BindingFlags.NonPublic);
        var chartDelegateType = applyCore.GetParameters()[3].ParameterType;
        var chartFailure = typeof(ReleaseSmoke).GetMethod("FailQualityChart", BindingFlags.Static | BindingFlags.NonPublic)
            .MakeGenericMethod(chartDelegateType.GetGenericArguments());
        var sheetCount = workbook.Worksheets.Count;
        var eventsBefore = excel.EnableEvents;
        var screenBefore = excel.ScreenUpdating;
        dynamic failed = Await(applyCore.Invoke(adapter, new object[] { report, new[] { "formula" }, "BrokenChart",
            Delegate.CreateDelegate(chartDelegateType, chartFailure), Ct }));
        Check(!failed.Success && !failed.PartialWrite && workbook.Worksheets.Count == sheetCount &&
            fixture.Range["GS5001"].FormatConditions.Count == 0 && excel.EnableEvents == eventsBefore && excel.ScreenUpdating == screenBefore,
            "Chart COM failure did not roll back the partial chart, sheet, conditional rule or application state.");
        fixture.Activate();
        dynamic applied = Await(Call((object)adapter, "ApplyQualityAsync", report, new[] { "formula", "duplicate" }, "FixtureSummary", Ct));
        Check(applied.Success, "Quality apply failed: " + applied.Error);
        Check(fixture.Range["GS5001"].FormatConditions.Count == 1 && workbook.Worksheets["FixtureSummary"].ChartObjects().Count == 1,
            "Quality did not create the rule and chart.");
        dynamic rerun = Await(Call((object)adapter, "ApplyQualityAsync", report, new[] { "formula" }, null, Ct));
        Check(rerun.Success && fixture.Range["GS5001"].FormatConditions.Count == 1, "Quality duplicated a rule.");
        var token = applied.Details.GetType().GetProperty("snapshot").GetValue(applied.Details, null);
        workbook.Worksheets["FixtureSummary"].Range["A1"].Value2 = "Changed summary";
        dynamic refused = Await(Call((object)adapter, "RestoreSnapshotAsync", token, Ct));
        Check(!refused.Success && fixture.Range["GS5001"].FormatConditions.Count == 1, "Undo deleted a modified report.");
        workbook.Worksheets["FixtureSummary"].Range["A1"].Value2 = "Loại lỗi";
        dynamic undo = Await(Call((object)adapter, "RestoreSnapshotAsync", token, Ct));
        Check(undo.Success && fixture.Range["GS5001"].FormatConditions.Count == 0,
            "Quality Undo failed: " + undo.Error);
        Console.WriteLine("PASS Excel COM quality: 5001 x 201, typed keys, partial cancel, wrong workbook/protected/stale gates, localized conditional formatting, chart rollback and combined Undo.");
    }

    private static void CheckNoChat(string path)
    {
        using (var package = ZipFile.OpenRead(path))
            foreach (var part in package.Entries.Where(entry => entry.FullName.EndsWith(".xml")))
                using (var reader = new StreamReader(part.Open()))
                {
                    var xml = reader.ReadToEnd();
                    Check(!xml.Contains(ChatKey) && !xml.Contains(Fixture), "Saved Office file contains session chat.");
                }
    }

    private static void TestSmartExcelFixture(dynamic workbook, object adapter)
    {
        dynamic sheet = workbook.Worksheets.Add();
        sheet.Name = "SmartSource";
        sheet.Range["A1"].Value2 = "Họ tên";
        sheet.Range["B1"].Value2 = "SĐT";
        sheet.Range["C1"].Value2 = "Ngày";
        sheet.Range["B2:B4"].NumberFormat = "@";
        sheet.Range["A2"].Value2 = "Synthetic A";
        sheet.Range["A3"].Value2 = "Synthetic B";
        sheet.Range["A4"].Value2 = "Synthetic C";
        sheet.Range["B2"].Value2 = "0901234567";
        sheet.Range["C2"].Value2 = 44000;
        sheet.Range["C2"].NumberFormat = "dd/mm/yyyy";
        dynamic table = sheet.ListObjects.Add(1, sheet.Range["A1:C4"], Type.Missing, 1);
        table.ShowTotals = true;
        table.Range.AutoFilter(1, "<>Synthetic C");
        sheet.Range["A3"].EntireRow.Hidden = true;
        var key = (string)Await(Call(adapter, "GetAgentDocumentKeyAsync", Ct));
        dynamic request = Activator.CreateInstance(core.GetType("AiOffice.Core.Host.OpenOfficeReadRequest"));
        dynamic query = Activator.CreateInstance(core.GetType("AiOffice.Core.Word.SmartExcelQuery"));
        request.DocumentId = key;
        query.WorkbookId = key;
        query.Sheet = "SmartSource";
        query.Table = (string)table.Name;
        query.VisibleOnly = true;
        request.SmartTemplate = query;
        workbook.Date1904 = true;
        dynamic visible = Await(Call(adapter, "ReadSmartTemplateSourceAsync", request, Ct));
        Check(visible.Success && visible.Details.Total == 1 && visible.Details.Date1904, "Visible Excel rows or date system were wrong.");
        Check(visible.Details.Records[0].Cells[1].Raw == "0901234567" && visible.Details.Records[0].Cells[2].Kind == "date",
            "Excel source lost leading zeros or typed dates.");
        query.VisibleOnly = false;
        dynamic all = Await(Call(adapter, "ReadSmartTemplateSourceAsync", request, Ct));
        Check(all.Success && all.Details.Total == 3, "Table Total Row was counted as a record.");
        Console.WriteLine("PASS Excel Smart Template COM: Table total excluded, filtered/manual-hidden rows, typed 1904 date and phone.");
    }
}
'@

try {
    $source = Join-Path $scratch.FullName 'ReleaseSmoke.cs'
    [IO.File]::WriteAllText($source, $program)
    foreach ($officeApp in @('Word', 'Excel')) {
        $payload = if ($officeApp -eq 'Word') { $WordPayload } else { $ExcelPayload }
        if (!$payload) { continue }
        $payloadPath = (Resolve-Path -LiteralPath $payload).ProviderPath
        $runFolder = New-Item -ItemType Directory -Path (Join-Path $scratch.FullName $officeApp)
        foreach ($file in Get-ChildItem -LiteralPath $payloadPath -File) {
            $name = $file.Name -replace '\.deploy$', ''
            if ($name.EndsWith('.dll', [StringComparison]::OrdinalIgnoreCase) -or $name.EndsWith('.dll.config')) {
                Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $runFolder.FullName $name)
            }
        }
        $appConfig = Join-Path $runFolder.FullName ('AiOffice.' + $officeApp + 'Addin.dll.config')
        Copy-Item -LiteralPath $appConfig -Destination (Join-Path $runFolder.FullName 'ReleaseSmoke.exe.config')
        $programPath = Join-Path $runFolder.FullName 'ReleaseSmoke.exe'
        & $compiler /nologo /debug:pdbonly /target:exe /reference:Microsoft.CSharp.dll /reference:System.Windows.Forms.dll /reference:System.IO.Compression.dll /reference:System.IO.Compression.FileSystem.dll "/out:$programPath" $source
        if ($LASTEXITCODE -ne 0) { throw 'Could not compile the Release smoke harness.' }
        Push-Location -LiteralPath $runFolder.FullName
        try {
            $processName = if ($officeApp -eq 'Word') { 'WINWORD' } else { 'EXCEL' }
            $before = @(Get-Process -Name $processName -ErrorAction SilentlyContinue | ForEach-Object Id)
            & $programPath $officeApp
            if ($LASTEXITCODE -ne 0) { throw "$officeApp Release payload smoke failed." }
            $remaining = Get-Process -Name $processName -ErrorAction SilentlyContinue | Where-Object Id -NotIn $before
            if ($remaining) { $remaining | Wait-Process -Timeout 8 -ErrorAction Stop }
            Write-Host "$officeApp exited after the synthetic open/write/Undo/close cycle."
        } finally { Pop-Location }
    }
} finally {
    $resolved = (Resolve-Path -LiteralPath $scratch.FullName).ProviderPath
    $tempPath = (Resolve-Path -LiteralPath ([IO.Path]::GetTempPath())).ProviderPath.TrimEnd('\')
    if ((Split-Path -Parent $resolved) -ne $tempPath -or $scratch.Name -notmatch '^aioffice-release-smoke-[0-9a-f]{32}$') {
        throw 'Unexpected temporary smoke path.'
    }
    Remove-Item -LiteralPath $resolved -Recurse -Force
}

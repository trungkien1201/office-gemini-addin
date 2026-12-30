using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using AiOffice.Core.Agent;
using AiOffice.Core.Bridge;
using AiOffice.Core.Config;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using AiOffice.Core.Word;
using AiOffice.VstoCommon;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

internal static class Phase1Live
{
    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

    [STAThread]
    private static int Main(string[] args)
    {
        dynamic excel = null;
        try
        {
            Application.EnableVisualStyles();
            if (args[0] == "Runtime")
            {
                CheckBrowserRuntime(args[2]);
                return 0;
            }
            if (args[0].StartsWith("WebView", StringComparison.Ordinal))
            {
                RunBrowserFirst(args[1], args[2], args[0].EndsWith("Reload", StringComparison.Ordinal),
                    args[0].StartsWith("WebViewNative", StringComparison.Ordinal));
                return 0;
            }
            if (args[0] == "SmartWebView")
            {
                CheckSmartWordWebView(args[1], args[2]);
                return 0;
            }
            if (args[0] == "SmartBenchmark")
            {
                BenchmarkSmartPdf(args[2]);
                return 0;
            }
            if (args[0] == "SmartWordRevision")
            {
                CheckSmartWordRevision(args[2]);
                return 0;
            }
            if (args[0] == "SmartPipe")
            {
                CheckLiveSmartPipe(int.Parse(args[3]), int.Parse(args[4]), int.Parse(args[5]));
                return 0;
            }
            if (args[0] == "SmartWordResult")
            {
                CheckSmartWordResult(args[2]);
                return 0;
            }
            if (args[0] == "WordReview" || args[0] == "WordReviewWebView")
            {
                if (args[0] == "WordReviewWebView") CheckWordReviewWebView(args[1], args[2]);
                else CheckWordReviewMode(args[2], args[5] == "simple");
                return 0;
            }
            if (args[0] == "WordReviewRouter")
            {
                BenchmarkWordReviewRouter();
                return 0;
            }
            if (args[0] == "BetaReviewRouter")
            {
                ScoreBetaReviewRouter(args[2]);
                return 0;
            }
            if (args[0] == "BetaTestData")
            {
                CheckBetaTestData(args[2]);
                return 0;
            }
            excel = StartExcel();
            var adapter = ExcelAdapter(excel);
            if (args[0] == "Router") RunRouter(excel, adapter, int.Parse(args[3]), args[4] == "optimized", args[5] == "simple");
            else if (args[0] == "Regression") RunRegression(excel, adapter);
            else if (args[0] == "QuickEdit") RunQuickEdits(excel, adapter);
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(args[0] == "Router" ? ex.GetType().Name + ": Phase 1 Router verification failed." : ex.ToString());
            return 1;
        }
        finally
        {
            if (excel != null && excel.Workbooks.Count == 0) excel.Quit();
        }
    }

    private static object StartExcel()
    {
        var existing = new HashSet<int>(Process.GetProcessesByName("EXCEL").Select(process => process.Id));
        dynamic excel = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
        Require(excel.Workbooks.Count == 0, "Excel automation is already in use.");
        uint pid;
        GetWindowThreadProcessId(new IntPtr((int)excel.Hwnd), out pid);
        Require(pid != 0 && !existing.Contains((int)pid), "Excel did not create a separate fixture process.");
        excel.DisplayAlerts = false;
        return excel;
    }

    private static void BenchmarkSmartPdf(string scratch)
    {
        var existing = new HashSet<int>(Process.GetProcessesByName("WINWORD").Select(process => process.Id));
        dynamic word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        dynamic document = null;
        bool owns = false;
        int pid = 0;
        try
        {
            Require(word.Documents.Count == 0, "Word automation is already in use.");
            document = word.Documents.Add();
            uint windowProcess;
            GetWindowThreadProcessId(new IntPtr((int)document.ActiveWindow.Hwnd), out windowProcess);
            pid = (int)windowProcess;
            owns = pid != 0 && !existing.Contains(pid);
            Require(owns, "Could not establish an isolated Word benchmark process.");
            document.Content.Text = "Synthetic record {{Name}}";
            var adapter = (ISmartTemplateWordHost)Activator.CreateInstance(Assembly.Load("AiOffice.WordAddin")
                .GetType("AiOffice.WordAddin.WordComExecutor"), new object[] { word, StaThreadInvoker.CreatePersistent() });
            var template = Await(adapter.CaptureSmartTemplateAsync(null, CancellationToken.None), 30);
            using (var process = Process.GetProcessById(pid))
            {
                foreach (var count in new[] { 10, 100, 500 })
                {
                    var output = Directory.CreateDirectory(Path.Combine(scratch, count.ToString())).FullName;
                    var rows = Enumerable.Range(1, count).Select(i => new SmartRecord { Row = i, FileName = "Record_" + i,
                        Values = new Dictionary<string, string> { { "brace:Name", "Sample " + i } } }).ToList();
                    var results = rows.ToDictionary(row => row.Row, row => new SmartExportResult { Row = row.Row });
                    long peak = 0;
                    int ticks = 0;
                    using (var cancel = new CancellationTokenSource())
                    using (var pulse = new System.Windows.Forms.Timer { Interval = 25 })
                    {
                        pulse.Tick += (sender, args) => { ticks++; process.Refresh(); peak = Math.Max(peak, process.WorkingSet64); };
                        pulse.Start();
                        var watch = Stopwatch.StartNew();
                        Action<SmartExportResult> progress = item =>
                        {
                            if (count == 10 && item.Row == 3) cancel.Cancel();
                            if (item.Row % 50 == 0) Console.WriteLine("PDF batch " + count + " progress " + item.Row);
                        };
                        Await(SmartTemplateExport.RunAsync(template.Bytes, rows, results, output, "pdf", null,
                            adapter.ExportSmartTemplatePdfAsync, progress, cancel.Token), 1500);
                        if (count == 10)
                        {
                            Require(results.Values.Count(item => item.Status == "done") == 3, "Cancel did not stop at three records.");
                            var first = results[1].Pdf;
                            var contents = File.ReadAllBytes(first);
                            var changed = File.GetLastWriteTimeUtc(first);
                            Await(SmartTemplateExport.RunAsync(template.Bytes, rows, results, output, "pdf", null,
                                adapter.ExportSmartTemplatePdfAsync, _ => { }, CancellationToken.None), 1500);
                            Require(contents.SequenceEqual(File.ReadAllBytes(first)) && changed == File.GetLastWriteTimeUtc(first),
                                "Resume overwrote a completed PDF.");
                        }
                        watch.Stop();
                        pulse.Stop();
                        process.Refresh();
                        peak = Math.Max(peak, process.WorkingSet64);
                        var done = results.Values.Count(item => item.Status == "done");
                        var errors = results.Values.Where(item => item.Status == "failed").ToList();
                        Console.WriteLine("PDF COM rows=" + count + "; done=" + done + "; failed=" + errors.Count
                            + "; elapsedMs=" + watch.ElapsedMilliseconds + "; perRowMs=" + (watch.ElapsedMilliseconds / (double)count).ToString("F1", System.Globalization.CultureInfo.InvariantCulture)
                            + "; wordSampledPeakBytes=" + peak + "; wordProcessPeakBytes=" + process.PeakWorkingSet64
                            + "; staTimerTicks=" + ticks + "; openDocs=" + word.Documents.Count
                            + "; cancelledAndResumed=" + (count == 10));
                        Require(done == count && word.Documents.Count == 1, errors.Count == 0 ? "ABORT: Word leaked fixture documents." : errors[0].Error);
                    }
                }
            }
        }
        finally
        {
            if (document != null) document.Close(0);
            if (owns && word.Documents.Count == 0) word.Quit(0);
            if ((object)document != null) Marshal.ReleaseComObject((object)document);
            if ((object)word != null) Marshal.ReleaseComObject((object)word);
        }
        if (pid > 0)
        {
            try
            {
                using (var process = Process.GetProcessById(pid)) Require(process.WaitForExit(8000), "Fixture Word is still running.");
            }
            catch (ArgumentException) { }
        }
        Console.WriteLine("PASS Word PDF benchmark fixture closed normally.");
    }

    private static void CheckSmartWordRevision(string scratch)
    {
        var existing = new HashSet<int>(Process.GetProcessesByName("WINWORD").Select(process => process.Id));
        dynamic word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        dynamic document = null;
        dynamic other = null;
        bool owns = false;
        try
        {
            Require(word.Documents.Count == 0, "Word automation is already in use.");
            document = word.Documents.Open(Path.Combine(scratch, "SmartWordFixture.docx"));
            uint processId;
            GetWindowThreadProcessId(new IntPtr((int)document.ActiveWindow.Hwnd), out processId);
            owns = processId != 0 && !existing.Contains((int)processId);
            Require(owns, "Could not establish an isolated Word revision fixture process.");
            var adapter = (ISmartTemplateWordHost)Activator.CreateInstance(Assembly.Load("AiOffice.WordAddin")
                .GetType("AiOffice.WordAddin.WordComExecutor"), new object[] { word, StaThreadInvoker.CreatePersistent() });
            var saved = (bool)document.Saved;
            var before = Await(adapter.CaptureSmartTemplateAsync(null, CancellationToken.None), 30);
            var repeat = Await(adapter.CaptureSmartTemplateAsync(null, CancellationToken.None), 30);
            var copy = WordMailMergeEngine.RenderSmartRecord(before.Bytes, new Dictionary<string, string> { { "brace:Name", "Synthetic 002" } });
            Await(adapter.ExportSmartTemplatePdfAsync(copy, Path.Combine(scratch, "preview.pdf"), CancellationToken.None), 30);
            var after = Await(adapter.CaptureSmartTemplateAsync(null, CancellationToken.None), 30);
            Console.WriteLine("Preview identitySame=" + (before.Identity == after.Identity) + "; repeatedIdentitySame=" + (before.Identity == repeat.Identity)
                + "; revisionSame=" + (before.Revision == after.Revision) + "; repeatedRevisionSame=" + (before.Revision == repeat.Revision)
                + "; saved before/after=" + saved + "/" + document.Saved + "; doc count=" + word.Documents.Count);
            Require(before.Identity == repeat.Identity && before.Revision == repeat.Revision, "Repeated capture changed the template identity or revision.");
            Require(before.Identity == after.Identity && before.Revision == after.Revision && word.Documents.Count == 1,
                "Preview changed the captured Word template or left a document open.");
            other = word.Documents.Open(Path.Combine(scratch, "AnotherWordFixture.docx"));
            var switched = Await(adapter.CaptureSmartTemplateAsync(null, CancellationToken.None), 30);
            Require(switched.Identity != before.Identity, "A different Word document kept the template identity.");
            document.Activate();
            document.Content.InsertAfter("\rSynthetic edit after preview");
            var edited = Await(adapter.CaptureSmartTemplateAsync(null, CancellationToken.None), 30);
            Require(edited.Identity == before.Identity && edited.Revision != after.Revision, "Unsaved edit was not detected.");
            var savedFields = WordMailMergeEngine.InspectSmartTemplate(before.Bytes).Select(field => field.Id).OrderBy(id => id).ToArray();
            var unsavedFields = WordMailMergeEngine.InspectSmartTemplate(edited.Bytes).Select(field => field.Id).OrderBy(id => id).ToArray();
            Require(savedFields.Length == 43 && savedFields.SequenceEqual(unsavedFields), "Saved/unsaved fixture field inventory changed: " +
                string.Join(", ", savedFields.Except(unsavedFields)) + "; found " + unsavedFields.Length);
            var editedAgain = Await(adapter.CaptureSmartTemplateAsync(null, CancellationToken.None), 30);
            Require(edited.Revision == editedAgain.Revision, "Repeated capture changed an unmodified unsaved revision.");
            var editedCopy = WordMailMergeEngine.RenderSmartRecord(edited.Bytes, new Dictionary<string, string> { { "brace:Name", "New synthetic" } });
            Await(adapter.ExportSmartTemplatePdfAsync(editedCopy, Path.Combine(scratch, "unsaved-preview.pdf"), CancellationToken.None), 30);
            var afterUnsavedPreview = Await(adapter.CaptureSmartTemplateAsync(null, CancellationToken.None), 30);
            Require(afterUnsavedPreview.Identity == edited.Identity && afterUnsavedPreview.Revision == edited.Revision,
                "Preview changed the captured unsaved Word template.");
            Console.WriteLine("PASS Word capture guards active document and unsaved edits after real PDF preview.");
        }
        finally
        {
            if ((object)other != null) { other.Close(0); Marshal.ReleaseComObject((object)other); }
            if ((object)document != null) { document.Close(0); Marshal.ReleaseComObject((object)document); }
            if (owns && word.Documents.Count == 0) word.Quit(0);
            Marshal.ReleaseComObject((object)word);
        }
    }

    private static void CheckSmartWordResult(string folder)
    {
        var existing = new HashSet<int>(Process.GetProcessesByName("WINWORD").Select(process => process.Id));
        dynamic word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        dynamic fixture = null;
        bool owns = false;
        bool? updateLinks = null;
        int? automationSecurity = null;
        try
        {
            Require(word.Documents.Count == 0, "Word automation is already in use.");
            fixture = word.Documents.Add();
            uint pid;
            GetWindowThreadProcessId(new IntPtr((int)fixture.ActiveWindow.Hwnd), out pid);
            owns = pid != 0 && !existing.Contains((int)pid);
            Require(owns, "Could not establish an isolated Word result verifier.");
            fixture.Content.Text = "Synthetic verifier document";
            updateLinks = (bool)word.Options.UpdateLinksAtOpen;
            automationSecurity = (int)word.AutomationSecurity;
            word.AutomationSecurity = 3;
            word.Options.UpdateLinksAtOpen = false;
            for (var index = 1; index <= 2; index++)
            {
                dynamic result = word.Documents.Open(Path.Combine(folder, index + ".docx"), ReadOnly: true, AddToRecentFiles: false);
                try
                {
                    var name = "ALPHA Synthetic " + (index + 1).ToString("D3");
                    Require(result.Paragraphs[2].Range.Text.Trim() == name && result.Paragraphs[2].Range.Font.Bold == -1 &&
                        result.Paragraphs[2].Range.Font.Size == 14 && result.Paragraphs[2].Alignment == 1,
                        "Word lost data or heading formatting.");
                    Require(result.InlineShapes.Count == 1 && result.Tables.Count == 1 &&
                        result.Tables[1].Range.Text.Contains("0900000000"), "Word lost the image, table or phone number.");
                    Require(result.Sections[1].Headers[1].Range.Text.Contains("HEADER " + name) &&
                        result.Sections[1].Footers[1].Range.Text.Contains("FOOTER " + name), "Word lost the header or footer.");
                    Console.WriteLine("PASS Word COM reopened synthetic " + index + ".docx, including logo, formatting, table, header and footer.");
                }
                finally { result.Close(0); Marshal.ReleaseComObject((object)result); }
            }
            Require(word.Documents.Count == 1, "Word left an output document open.");
        }
        finally
        {
            try
            {
                if (updateLinks.HasValue) word.Options.UpdateLinksAtOpen = updateLinks.Value;
                if (automationSecurity.HasValue) word.AutomationSecurity = automationSecurity.Value;
            }
            finally
            {
                if ((object)fixture != null) { fixture.Close(0); Marshal.ReleaseComObject((object)fixture); }
                if (owns && word.Documents.Count == 0) word.Quit(0);
                Marshal.ReleaseComObject((object)word);
            }
        }
    }

    private static object ExcelAdapter(object excel)
    {
        return Activator.CreateInstance(Assembly.Load("AiOffice.ExcelAddin").GetType("AiOffice.ExcelAddin.ExcelComExecutor"),
            new[] { excel, StaThreadInvoker.CreatePersistent() });
    }

    private static void CheckWordReviewMode(string scratch, bool shortRun)
    {
        var existing = new HashSet<int>(Process.GetProcessesByName("WINWORD").Select(process => process.Id));
        dynamic word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        dynamic doc = null;
        bool owns = false;
        int pid = 0;
        try
        {
            Require(word.Documents.Count == 0, "Word automation is already in use.");
            doc = word.Documents.Add();
            uint processId;
            GetWindowThreadProcessId(new IntPtr((int)doc.ActiveWindow.Hwnd), out processId);
            pid = (int)processId;
            owns = pid != 0 && !existing.Contains(pid);
            Require(owns, "Could not establish an isolated Word Review test process.");
            doc.Content.Text = "Báo cáo  thử nghiệm! còn lỗi.\rDòng kế tiếp giữ nguyên.\r";
            doc.Range(0, 16).Font.Bold = -1;
            doc.Range(0, 16).Font.Italic = -1;
            doc.Range(0, 16).Font.Color = 192;
            dynamic firstParagraph = doc.Paragraphs[1].Range;
            var fixture = Activator.CreateInstance(Assembly.Load("AiOffice.WordAddin").GetType("AiOffice.WordAddin.WordComExecutor"),
                new object[] { word, StaThreadInvoker.CreatePersistent() });
            var adapter = (IWordReviewHost)fixture;
            var options = new WordReviewOptions { Scope = "paragraph" };
            doc.Range(0, 0).Select();
            var snap = Await(adapter.CaptureWordReviewAsync(options, CancellationToken.None), 30);
            var issues = WordReviewPlan.Scan(snap, options, CancellationToken.None);
            Require(issues.Count == 2, "Local fixture did not expose the two intended issues.");
            var overlapping = new WordReviewIssue { Block = issues[0].Block, Start = issues[0].Start,
                Original = issues[0].Original, Replacement = " " };
            doc.Range(0, 8).Select();
            var selected = Await(adapter.CaptureWordReviewAsync(new WordReviewOptions { Scope = "selection" }, CancellationToken.None), 30);
            Require(selected.Blocks.Count == 1 && selected.Blocks[0].Length == 8, "Review ignored clipped selection.");
            Func<AgentConfirmationRequest, Task<bool>> approve = _ => Task.FromResult(true);
            Func<AgentConfirmationRequest, Task<bool>> deny = _ => Task.FromResult(false);
            try
            {
                Await(adapter.ApplyWordReviewAsync(snap.Key, new[] { issues[0], overlapping }, false, false, approve, CancellationToken.None), 30);
                throw new InvalidOperationException("Overlapping review edits were accepted.");
            }
            catch (ArgumentException error) { Require(error.Message.Contains("chồng lấn"), "Unexpected conflict error."); }
            var refused = Await(adapter.ApplyWordReviewAsync(snap.Key, issues, false, true, deny, CancellationToken.None), 30);
            Require(refused.Cancelled && doc.Revisions.Count == 0 && doc.Comments.Count == 0, "Declining confirmation changed the document.");
            var applied = Await(adapter.ApplyWordReviewAsync(snap.Key, issues, false, true, approve, CancellationToken.None), 30);
            Require(applied.Success && !doc.TrackRevisions && doc.Comments.Count == 2 && doc.Revisions.Count >= 2 && applied.WordUndoId != null,
                "Tracked edits or comments failed: " + applied.Error);
            Require(doc.Paragraphs[2].Range.Text == "Dòng kế tiếp giữ nguyên.\r" && doc.Range(0, 7).Font.Bold == -1 &&
                doc.Range(0, 7).Font.Color == 192 && doc.Range(0, 7).Font.Italic == -1, "Changed text or formatting outside the proposals.");
            var undone = Await(((IScopedWordWriteHost)adapter).RestoreWordWriteAsync(applied.WordUndoId, CancellationToken.None), 30);
            Require(undone.Success && doc.Revisions.Count == 0 && doc.Comments.Count == 0 && ((string)firstParagraph.Text).Contains("  thử"),
                "Word review group undo failed: " + undone.Error);
            var unchanged = (string)doc.Content.Text;
            doc.Range(0, 1).Text = "X";
            ExpectInvalidReview(() => Await(adapter.ApplyWordReviewAsync(snap.Key, issues, false, false, approve, CancellationToken.None), 30), "đã thay đổi");
            doc.Content.Text = unchanged;
            dynamic different = word.Documents.Add();
            try { ExpectInvalidReview(() => Await(adapter.ApplyWordReviewAsync(snap.Key, issues, false, false, approve, CancellationToken.None), 30), "đã đổi"); }
            finally { different.Close(0); Marshal.ReleaseComObject((object)different); }
            doc.Activate();
            doc.TrackRevisions = true;
            doc.Range(0, 1).Text = "K";
            snap = Await(adapter.CaptureWordReviewAsync(options, CancellationToken.None), 30);
            issues = WordReviewPlan.Scan(snap, options, CancellationToken.None);
            Require(issues.Count > 0, "Tracked fixture no longer has a pending test issue.");
            ExpectInvalidReview(() => Await(adapter.ApplyWordReviewAsync(snap.Key, issues, false, false, approve, CancellationToken.None), 30), "revision");
            Require(doc.TrackRevisions && doc.Revisions.Count > 0, "Existing revisions were changed.");
            doc.TrackRevisions = false;
            doc.Sections[1].Headers[1].Range.Text = "Đầu trang  thử nghiệm";
            var headers = Await(adapter.CaptureWordReviewAsync(new WordReviewOptions { Scope = "headers" }, CancellationToken.None), 30);
            var headerIssue = WordReviewPlan.Scan(headers, options, CancellationToken.None).Single(i => i.Block.Story == "headerFooter");
            var headerWrite = Await(adapter.ApplyWordReviewAsync(headers.Key, new[] { headerIssue }, false, false, approve, CancellationToken.None), 30);
            Require(headerWrite.Success && !doc.TrackRevisions && doc.Sections[1].Headers[1].Range.Revisions.Count > 0, "Header tracked write failed: " + headerWrite.Error);
            var end = (int)doc.Content.End - 1;
            dynamic table = doc.Tables.Add(doc.Range(end, end), 1, 2);
            table.Cell(1, 1).Range.Text = "Số lượng";
            table.Cell(1, 2).Range.Text = "10  bộ";
            var tables = Await(adapter.CaptureWordReviewAsync(new WordReviewOptions { Scope = "tables" }, CancellationToken.None), 30);
            Require(tables.Blocks.Count == 2 && tables.Blocks.All(b => b.Story == "table"), "Table scope included body text.");
            var cellIssue = WordReviewPlan.Scan(tables, options, CancellationToken.None).Single();
            var tableWrite = Await(adapter.ApplyWordReviewAsync(tables.Key, new[] { cellIssue }, false, false, approve, CancellationToken.None), 30);
            Require(tableWrite.Success && !doc.TrackRevisions && table.Cell(1, 2).Range.Revisions.Count > 0 &&
                table.Cell(1, 1).Range.Text.Contains("Số lượng"), "Table tracked correction failed: " + tableWrite.Error);
            doc.Protect(3);
            ExpectInvalidReview(() => Await(adapter.ApplyWordReviewAsync(snap.Key, issues, true, false, approve, CancellationToken.None), 30), "không cho phép");
            Console.WriteLine("PASS Word Review COM: selection, tracked edit/comment, group Undo, stale/different target, pre-existing revision, header, table and document protection.");
            CheckBetaReviewRanges(word, adapter);
            if (shortRun) return;
            foreach (var pages in new[] { 1, 10, 50, 100 })
            {
                dynamic longDoc = word.Documents.Open(Path.Combine(scratch, "WordReviewFixture-" + pages.ToString("D3") + ".docx"),
                    ReadOnly: true, AddToRecentFiles: false);
                try
                {
                    longDoc.Repaginate();
                    Require((int)longDoc.ComputeStatistics(2) == pages, "Fixture page count is wrong.");
                    var watch = Stopwatch.StartNew();
                    var longOptions = new WordReviewOptions { Scope = "document", Mode = "deep" };
                    var contents = Await(adapter.CaptureWordReviewAsync(longOptions, CancellationToken.None), 90);
                    var report = WordReviewPlan.Scan(contents, longOptions, CancellationToken.None);
                    Require(contents.Blocks.Count == pages * 5 && report.Count(item => item.Kind == "money") == pages &&
                        report.Count(item => item.Kind == "spacing") == pages && report.Count(item => item.Kind == "case") == pages &&
                        report.Count(item => item.Kind == "duplicate") == pages - 1 && report.Count == pages * 4 - 1,
                        "Review lost or misclassified a seeded problem.");
                    var precise = report.Count(item => item.Kind == "spacing" && item.Block.Id % 5 == 2 && item.Start == 8 ||
                        item.Kind == "case" && item.Block.Id % 5 == 2 && item.Start == item.Block.Text.IndexOf("còn", StringComparison.Ordinal) ||
                        item.Kind == "money" && item.Block.Id % 5 == 4 && item.Start == item.Block.Text.IndexOf("1.000", StringComparison.Ordinal) ||
                        item.Kind == "duplicate" && item.Block.Id % 5 == 0 && item.Start == 0);
                    Require(precise == report.Count, "Review reported an issue outside the expected source position.");
                    Console.WriteLine("Word COM pages=" + pages + "; blocks=" + contents.Blocks.Count + "; expectedIssues=" + report.Count +
                        "; locationMatches=" + precise +
                        "; ms=" + watch.ElapsedMilliseconds + "; AI=0");
                    if (pages == 100)
                    {
                        using (var stop = new CancellationTokenSource(20))
                        {
                            try { Await(adapter.CaptureWordReviewAsync(longOptions, stop.Token), 30); throw new InvalidOperationException("Word scan ignored cancellation."); }
                            catch (OperationCanceledException) { Console.WriteLine("PASS interrupted 100-page scan before publication."); }
                        }
                    }
                }
                finally { longDoc.Close(0); Marshal.ReleaseComObject((object)longDoc); }
            }
        }
        finally
        {
            if ((object)doc != null) { doc.Close(0); Marshal.ReleaseComObject((object)doc); }
            if (owns && word.Documents.Count == 0) word.Quit(0);
            Marshal.ReleaseComObject((object)word);
            if (owns)
                try { using (var process = Process.GetProcessById(pid)) Require(process.WaitForExit(8000), "Fixture Word did not exit."); }
                catch (ArgumentException) { }
        }
    }

    private static void ExpectInvalidReview(Action action, string expected)
    {
        try { action(); }
        catch (InvalidOperationException ex) { Require(ex.Message.Contains(expected), "Unexpected Word Review refusal: " + ex.Message); return; }
        throw new InvalidOperationException("The Word Review write should have been blocked.");
    }

    private static void CheckBetaReviewRanges(dynamic word, IWordReviewHost adapter)
    {
        dynamic sample = word.Documents.Add();
        try
        {
            const string text = "KẾT QUẢ: Văn bẳn gửi đúng nơi. Xem hướng dẫn.";
            int titleEnd = text.IndexOf("Văn", StringComparison.Ordinal);
            int typo = text.IndexOf("bẳn", StringComparison.Ordinal);
            int linkStart = text.IndexOf("hướng", StringComparison.Ordinal);
            sample.Content.Text = text;
            sample.Range(0, titleEnd).Font.Bold = -1;
            sample.Range(0, titleEnd).Font.Color = 192;
            sample.Range(typo, typo + 3).Font.Italic = -1;
            sample.Hyperlinks.Add(sample.Range(linkStart, linkStart + "hướng dẫn".Length), "https://example.invalid/synthetic");
            var opts = new WordReviewOptions { Scope = "document" };
            var captured = Await(adapter.CaptureWordReviewAsync(opts, CancellationToken.None), 30);
            var block = captured.Blocks.Single();
            Func<AgentConfirmationRequest, Task<bool>> confirm = _ => Task.FromResult(true);
            Func<int, int, string, WordReviewIssue> issue = (start, length, replacement) => new WordReviewIssue
            { Block = block, Start = start, Original = block.Text.Substring(start, length), Replacement = replacement, Reason = "Synthetic review change" };
            ExpectInvalidReview(() => Await(adapter.ApplyWordReviewAsync(captured.Key, new[] { issue(linkStart + 1, 3, "xxx") }, false, false, confirm,
                CancellationToken.None), 30), "đối tượng Word");
            ExpectInvalidReview(() => Await(adapter.ApplyWordReviewAsync(captured.Key, new[] { issue(titleEnd - 2, 4, "xxx") }, false, false, confirm,
                CancellationToken.None), 30), "định dạng hỗn hợp");
            var changed = Await(adapter.ApplyWordReviewAsync(captured.Key, new[] { issue(typo, 3, "bản") }, false, false, confirm, CancellationToken.None), 30);
            Require(changed.Success && sample.Revisions.Count > 0 && !sample.TrackRevisions && sample.Hyperlinks.Count == 1 &&
                sample.Hyperlinks[1].Address == "https://example.invalid/synthetic" && sample.Range(0, titleEnd).Font.Bold == -1 &&
                sample.Range(0, titleEnd).Font.Color == 192, "Safe local correction changed surrounding format or hyperlink.");
            var xml = new System.Xml.XmlDocument(); xml.LoadXml((string)sample.WordOpenXML);
            var inserted = xml.SelectSingleNode("//*[local-name()='ins']//*[local-name()='r'][.//*[local-name()='t' and text()='bản']]");
            Require(inserted != null && inserted.SelectSingleNode("./*[local-name()='rPr']/*[local-name()='i']") != null,
                "Word did not preserve italic formatting on the tracked replacement.");
            var undo = Await(((IScopedWordWriteHost)adapter).RestoreWordWriteAsync(changed.WordUndoId, CancellationToken.None), 30);
            Require(undo.Success && sample.Hyperlinks.Count == 1 && ((string)sample.Content.Text).Contains("Văn bẳn"),
                "Undo did not restore the isolated correction.");
            Console.WriteLine("PASS beta Word Review: mixed paragraph and neighboring hyperlink preserved; mixed span and link edit blocked; italic revision and Undo verified.");
        }
        finally { sample.Close(0); Marshal.ReleaseComObject((object)sample); }
    }



    private static void CheckWordReviewWebView(string ui, string scratch)
    {
        Exception failure = null;
        var config = new SharedConfigService(Path.Combine(scratch, "ReviewConfig"));
        config.Save(new SharedConfigPatch { Provider = "google", ApiKey = "" });
        using (var form = new Form { Text = "Word Review WebView2 fixture", ClientSize = new Size(430, 680), ShowInTaskbar = false })
        using (var pane = new TaskPaneHostControl { Dock = DockStyle.Fill })
        using (var offline = new OfflineOnly())
        using (var gateway = new AiGatewayClient(offline))
        using (var bootstrap = new WebViewBridgeDispatcher(config, gateway))
        {
            form.Controls.Add(pane);
            form.Shown += async (sender, args) =>
            {
                dynamic word = null, doc = null;
                bool owns = false;
                WebViewBridgeDispatcher dispatcher = null;
                try
                {
                    await pane.InitializeAsync(bootstrap, "Word", ui, "taskpane.html");
                    var web = (WebView2)typeof(TaskPaneHostControl).GetField("_webView", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pane);
                    if (web.CoreWebView2 == null)
                    {
                        var fallback = (TextBox)typeof(TaskPaneHostControl).GetField("_errorTextBox", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pane);
                        throw new InvalidOperationException(fallback.Text);
                    }
                    var old = new HashSet<int>(Process.GetProcessesByName("WINWORD").Select(process => process.Id));
                    word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
                    Require(word.Documents.Count == 0, "Word automation is already in use.");
                    doc = word.Documents.Add();
                    uint pid;
                    GetWindowThreadProcessId(new IntPtr((int)doc.ActiveWindow.Hwnd), out pid);
                    owns = pid != 0 && !old.Contains((int)pid);
                    Require(owns, "Word fixture process could not be verified.");
                    doc.Content.Text = "Báo cáo  thử nghiệm! còn lỗi.\rDòng kế tiếp giữ nguyên.";
                    var fixture = Activator.CreateInstance(Assembly.Load("AiOffice.WordAddin").GetType("AiOffice.WordAddin.WordComExecutor"),
                        new object[] { word, StaThreadInvoker.CreatePersistent() });
                    dispatcher = new WebViewBridgeDispatcher(config, gateway,
                        (IOfficeHostContext)fixture, (IWordHostAdapter)fixture);
                    typeof(TaskPaneHostControl).GetField("_dispatcher", BindingFlags.NonPublic | BindingFlags.Instance).SetValue(pane, dispatcher);
                    web.CoreWebView2.Settings.AreDefaultScriptDialogsEnabled = false;
                    web.CoreWebView2.ScriptDialogOpening += (host, dialog) => dialog.Accept();
                    await WaitFor(web, "!document.getElementById('word-review').hidden", "Review entry exposed");
                    await ConfirmAsset(web, ui, "wordReview.js");
                    await Script(web, "document.querySelector('#word-review summary').click()");
                    await ReviewClick(web, "Quét văn bản");
                    await WaitFor(web, "document.querySelector('#word-review').innerText.includes('2 vấn đề')", "Two local issues in the review pane");
                    foreach (var width in new[] { 185, 270, 400, 590 })
                    {
                        form.ClientSize = new Size(width, 680);
                        var fit = "Math.abs(innerWidth-" + width + ")<=1&&Array.from(document.querySelectorAll('#word-review button,#word-review select,#word-review article'))" +
                            ".filter(e=>e.getClientRects().length).every(e=>e.getBoundingClientRect().right<=innerWidth+1 && e.getBoundingClientRect().left>=-1)";
                        await WaitFor(web, fit, "Review pane width " + width);
                        await Click(web, "btn-theme");
                        await WaitFor(web, "document.body.classList.contains('theme-light')&&" + fit, "Review light theme " + width);
                        await Click(web, "btn-theme");
                    }
                    await ReviewClick(web, "Áp dụng");
                    await WaitFor(web, "Array.from(document.querySelectorAll('#word-review article p')).some(p=>p.textContent==='Đã tạo revision')&&" +
                        "Array.from(document.querySelectorAll('#word-review button')).some(b=>b.getClientRects().length&&b.textContent==='Hoàn tác lần ghi')",
                        "Observed native revision result");
                    await ReviewClick(web, "Hoàn tác lần ghi");
                    await WaitFor(web, "document.querySelector('#word-review').innerText.includes('Đã hoàn tác')", "Observed native Undo result");
                    Require(offline.Calls == 0, "Local review called the gateway.");
                    Console.WriteLine("PASS Release Word Review WebView2 + real Word COM: two findings, exact four widths, both themes, confirmed apply, Undo and zero AI requests.");
                }
                catch (Exception error) { failure = error; }
                finally
                {
                    if (dispatcher != null) dispatcher.Dispose();
                    if ((object)doc != null) { doc.Close(0); Marshal.ReleaseComObject((object)doc); }
                    if (owns && word.Documents.Count == 0) word.Quit(0);
                    if ((object)word != null) Marshal.ReleaseComObject((object)word);
                    form.Close();
                }
            };
            Application.Run(form);
        }
        if (failure != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
    }

    private static Task ReviewClick(WebView2 web, string caption)
    {
        return Script(web, "Array.from(document.querySelectorAll('#word-review button')).find(b=>b.getClientRects().length&&b.textContent===" + Quote(caption) + ").click()");
    }

    private static void BenchmarkWordReviewRouter()
    {
        var configured = new SharedConfigService().Load();
        if (configured.Provider != "9router" || string.IsNullOrWhiteSpace(configured.ApiKey) || string.IsNullOrWhiteSpace(configured.RouterModel))
        {
            Console.WriteLine("BLOCKED 9Router is not the active configured provider with a usable model and credential.");
            return;
        }
        var blocks = new[] { "Đơn vị đã gữi báo cáo.", "Văn bẳn đã hoàn tất.", "Bộ phận được phân công phụ trach.", "Kinh phí dự kiến là 5.000.000 đồng." }
            .Select((text, index) => new WordReviewBlock { Id = index + 1, Paragraph = text, Length = text.Length }).ToArray();
        var watch = Stopwatch.StartNew();
        using (var gateway = new AiGatewayClient())
        using (var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(40)))
        {
            try
            {
                var result = Await(gateway.ChatAsync(new AiChatRequest { Provider = "9router", ApiKey = configured.ApiKey,
                    RouterBaseUrl = configured.RouterBaseUrl, Model = configured.RouterModel,
                    SystemInstruction = WordReviewPlan.AiInstructions,
                    Prompt = WordReviewPlan.EncodeAiBlocks(blocks) }, cancellation.Token), 45);
                var found = WordReviewPlan.DecodeAi(result.Text, blocks).ToArray();
                var expected = new[] { "gửi", "bản", "trách" };
                var hits = 0;
                foreach (var block in blocks.Take(3))
                {
                    var normalized = block.Text;
                    foreach (var item in found.Where(value => value.Block.Id == block.Id).OrderByDescending(value => value.Start))
                        if (item.Start + item.Original.Length <= normalized.Length && normalized.Substring(item.Start, item.Original.Length) == item.Original)
                            normalized = normalized.Remove(item.Start, item.Original.Length).Insert(item.Start, item.Replacement);
                    if (normalized.Contains(expected[block.Id - 1])) hits++;
                }
                Console.WriteLine("9Router real fixture request=1; inputTokens=" + (result.InputTokens.HasValue ? result.InputTokens.ToString() : "missing") +
                    "; outputTokens=" + (result.OutputTokens.HasValue ? result.OutputTokens.ToString() : "missing") +
                    "; acceptedSuggestions=" + found.Length + "; seededCorrections=" + hits + "/3; unchangedControlSuggestions=" +
                    found.Count(item => item.Block.Id == 4) + "; elapsedMs=" + watch.ElapsedMilliseconds);
            }
            catch (AiGatewayException error) { Console.WriteLine("BLOCKED 9Router returned status " + error.StatusCode + "."); }
            catch (OperationCanceledException) { Console.WriteLine("BLOCKED 9Router request timed out."); }
        }
    }

    private static void ScoreBetaReviewRouter(string folder)
    {
        var config = new SharedConfigService().Load();
        if (config.Provider != "9router" || string.IsNullOrWhiteSpace(config.ApiKey) || string.IsNullOrWhiteSpace(config.RouterModel))
        {
            Console.WriteLine("BLOCKED: 9Router is not configured for this user.");
            return;
        }
        using (var notes = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "Corpus_RaSoatAI.json"))))
        using (var gateway = new AiGatewayClient())
        {
            var rows = notes.RootElement.EnumerateArray().ToArray();
            Require(rows.Length == 10, "This evaluation is bounded to the ten synthetic cases.");
            for (var offset = 0; offset < rows.Length; offset += 5)
            {
                var cases = rows.Skip(offset).Take(5).ToArray();
                var blocks = cases.Select((row, index) =>
                {
                    var text = row.GetProperty("text").GetString();
                    return new WordReviewBlock { Id = index + 1, Paragraph = text, Length = text.Length };
                }).ToArray();
                using (var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(55)))
                {
                    try
                    {
                        var watch = Stopwatch.StartNew();
                        var response = Await(gateway.ChatAsync(new AiChatRequest { Provider = "9router", ApiKey = config.ApiKey,
                            RouterBaseUrl = config.RouterBaseUrl, Model = config.RouterModel, SystemInstruction = WordReviewPlan.AiInstructions,
                            Prompt = WordReviewPlan.EncodeAiBlocks(blocks) }, deadline.Token), 60);
                        var issues = WordReviewPlan.DecodeAi(response.Text, blocks).ToArray();
                        var raw = response.Text.Trim();
                        if (raw.StartsWith("```", StringComparison.Ordinal)) raw = raw.Substring(raw.IndexOf('\n') + 1, raw.LastIndexOf("```", StringComparison.Ordinal) - raw.IndexOf('\n') - 1);
                        int wrongLocation = 0, changedNumberOrDate = 0, rawCount = 0;
                        using (var document = JsonDocument.Parse(raw))
                        {
                            foreach (var item in document.RootElement.EnumerateArray())
                            {
                                rawCount++;
                                JsonElement blockId, old, updated;
                                int id;
                                if (item.ValueKind != JsonValueKind.Object || !item.TryGetProperty("blockId", out blockId) ||
                                    blockId.ValueKind != JsonValueKind.Number || !blockId.TryGetInt32(out id) || id < 1 || id > blocks.Length ||
                                    !item.TryGetProperty("original", out old) || old.ValueKind != JsonValueKind.String || string.IsNullOrEmpty(old.GetString()))
                                { wrongLocation++; continue; }
                                var start = blocks[id - 1].Text.IndexOf(old.GetString(), StringComparison.Ordinal);
                                if (start < 0 || blocks[id - 1].Text.IndexOf(old.GetString(), start + 1, StringComparison.Ordinal) >= 0) wrongLocation++;
                                if (item.TryGetProperty("replacement", out updated) && updated.ValueKind == JsonValueKind.String &&
                                    !NumberFragments(old.GetString()).SequenceEqual(NumberFragments(updated.GetString()))) changedNumberOrDate++;
                            }
                        }
                        int hits = 0, misses = 0, extras = 0, onClean = 0;
                        foreach (var block in blocks)
                        {
                            var row = cases[block.Id - 1];
                            var original = row.GetProperty("original").GetString();
                            var expected = original.Length == 0 ? block.Text : block.Text.Replace(original, row.GetProperty("replacement").GetString());
                            var proposals = issues.Where(issue => issue.Block.Id == block.Id).ToArray();
                            var exact = proposals.Count(issue => block.Text.Remove(issue.Start, issue.Original.Length).Insert(issue.Start, issue.Replacement) == expected);
                            var hit = original.Length != 0 && exact > 0;
                            if (hit) hits++;
                            else if (original.Length != 0) misses++;
                            extras += proposals.Length - (hit ? 1 : 0);
                            if (original.Length == 0) onClean += proposals.Length;
                            Console.WriteLine("Case " + (offset + block.Id) + " " + row.GetProperty("kind").GetString() +
                                ": expected=" + (original.Length == 0 ? 0 : 1) + "; exact=" + (hit ? 1 : 0) + "; accepted=" + proposals.Length);
                        }
                        Console.WriteLine("Beta AI batch=" + (offset / 5 + 1) + "; raw=" + rawCount + "; exact=" + hits + "; missed=" + misses +
                            "; extra=" + extras + "; falsePositiveOnClean=" + onClean + "; wrongLocation=" + wrongLocation +
                            "; changedNumberOrDate=" + changedNumberOrDate + "; rejected=" + (rawCount - issues.Length) + "; inputTokens=" + response.InputTokens +
                            "; outputTokens=" + response.OutputTokens + "; elapsedMs=" + watch.ElapsedMilliseconds);
                        foreach (var issue in issues.Where(issue => cases[issue.Block.Id - 1].GetProperty("original").GetString().Length == 0 ||
                            !cases[issue.Block.Id - 1].GetProperty("original").GetString().Contains(issue.Original)))
                            Console.WriteLine("Synthetic extra case " + (offset + issue.Block.Id) + ": " + issue.Original + " -> " + issue.Replacement);
                    }
                    catch (AiGatewayException error) { Console.WriteLine("BLOCKED: provider status " + error.StatusCode); break; }
                    catch (OperationCanceledException) { Console.WriteLine("BLOCKED: synthetic AI batch timed out."); break; }
                    catch (JsonException) { Console.WriteLine("FAIL: model response was not valid review JSON for batch " + (offset / 5 + 1)); }
                }
            }
        }
    }

    private static IEnumerable<string> NumberFragments(string text)
    {
        return System.Text.RegularExpressions.Regex.Matches(text, @"\d+(?:[.,:/-]\d+)*")
            .Cast<System.Text.RegularExpressions.Match>().Select(match => match.Value);
    }

    private static void CheckBetaTestData(string folder)
    {
        var pids = UseBetaTestData(folder);
        // Drop temporary dynamic RCWs held by the fixture after its method frame has exited.
        GC.Collect();
        GC.WaitForPendingFinalizers();
        foreach (var fixture in pids)
            try
            {
                using (var process = Process.GetProcessById(fixture.Value))
                    Require(process.WaitForExit(8000), "Synthetic " + fixture.Key + " process did not exit: " + fixture.Value);
            }
            catch (ArgumentException) { }
        Console.WriteLine("PASS both synthetic Office processes exited.");
    }

    private static Dictionary<string, int> UseBetaTestData(string folder)
    {
        var existingWord = new HashSet<int>(Process.GetProcessesByName("WINWORD").Select(p => p.Id));
        dynamic word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        dynamic empty = null;
        dynamic excel = null;
        bool owns = false;
        int wordPid = 0;
        int excelPid = 0;
        try
        {
            Require(word.Documents.Count == 0, "Word automation is already in use.");
            empty = word.Documents.Add();
            uint pid;
            GetWindowThreadProcessId(new IntPtr((int)empty.ActiveWindow.Hwnd), out pid);
            owns = pid != 0 && !existingWord.Contains((int)pid);
            Require(owns, "Word fixture must use an isolated process.");
            wordPid = (int)pid;
            empty.Content.Text = "Synthetic validation ownership marker";
            excel = StartExcel();
            GetWindowThreadProcessId(new IntPtr((int)excel.Hwnd), out pid);
            excelPid = (int)pid;
            var adapter = (IWordReviewHost)Activator.CreateInstance(Assembly.Load("AiOffice.WordAddin").GetType("AiOffice.WordAddin.WordComExecutor"),
                new object[] { word, StaThreadInvoker.CreatePersistent() });
            foreach (var name in new[] { "Word_MauHopDong", "Word_KiemTraChinhTa", "Word_KiemTraChuyenSau" })
            {
                dynamic doc = word.Documents.Open(Path.Combine(folder, name + ".docx"), ReadOnly: true, AddToRecentFiles: false);
                try
                {
                    if (name == "Word_MauHopDong")
                    {
                        doc.Repaginate();
                        Require(doc.ComputeStatistics(2) >= 2 && doc.Tables.Count == 2 && doc.Sections[1].Headers[1].Range.InlineShapes.Count == 1 &&
                            doc.Sections[1].Footers[1].Range.Fields.Count == 1, "Contract logo, pages, tables or footer are missing.");
                        var bytes = File.ReadAllBytes(Path.Combine(folder, name + ".docx"));
                        Require(WordMailMergeEngine.InspectSmartTemplate(bytes).Count == 6, "Contract mapping fields are missing.");
                    }
                    else
                    {
                        var options = new WordReviewOptions { Mode = name == "Word_KiemTraChuyenSau" ? "deep" : "quick" };
                        var captured = Await(adapter.CaptureWordReviewAsync(options, CancellationToken.None), 30);
                        var issues = WordReviewPlan.Scan(captured, options, CancellationToken.None);
                        var expected = name == "Word_KiemTraChuyenSau" ? new[] { "money", "number", "date", "duplicate", "reference" } :
                            new[] { "spacing", "punctuation", "brackets", "repetition", "case" };
                        Require(expected.All(kind => issues.Any(issue => issue.Kind == kind)), "Expected review issue is missing from " + name);
                    }
                    Console.WriteLine("PASS opened and inspected real Word fixture " + name);
                }
                finally { doc.Close(0); Marshal.ReleaseComObject((object)doc); }
            }
            foreach (var name in new[] { "Excel_KiemTraDuLieu", "Excel_DanhSachNhanVien" })
            {
                dynamic book = excel.Workbooks.Open(Path.Combine(folder, name + ".xlsx"), UpdateLinks: 0, ReadOnly: true);
                try
                {
                    dynamic sheet = book.Worksheets[1];
                    try
                    {
                        if (name == "Excel_DanhSachNhanVien")
                            Require(sheet.UsedRange.Rows.Count == 101 && sheet.Range["C2"].Value2 == "000000000001" &&
                                sheet.Range["E2"].Value2 == "0000000001" && sheet.Range["C2"].NumberFormat == "@", "Synthetic employee fixture lost text IDs.");
                        else
                            Require(sheet.Range["A2"].Value2 == sheet.Range["A3"].Value2 && sheet.Range["C3"].Value2 == null &&
                                sheet.Range["E2"].Text == "#DIV/0!" && sheet.Range["B3"].Value2 == "31/02/2026", "Excel issue fixture did not expose its planted issues.");
                    }
                    finally { Marshal.ReleaseComObject((object)sheet); }
                    Console.WriteLine("PASS opened and inspected real Excel fixture " + name);
                }
                finally { book.Close(false); Marshal.ReleaseComObject((object)book); }
            }
            Require(word.Documents.Count == 1 && excel.Workbooks.Count == 0, "One or more fixture files stayed open.");
            using (var wordProcess = Process.GetProcessById(wordPid))
            using (var excelProcess = Process.GetProcessById(excelPid))
                Console.WriteLine("Beta fixture Word peak bytes=" + wordProcess.PeakWorkingSet64 + "; Excel peak bytes=" + excelProcess.PeakWorkingSet64);
        }
        finally
        {
            if ((object)excel != null && excel.Workbooks.Count == 0) { excel.Quit(); Marshal.ReleaseComObject((object)excel); }
            if ((object)empty != null) { empty.Close(0); Marshal.ReleaseComObject((object)empty); }
            if (owns && word.Documents.Count == 0) word.Quit(0);
            Marshal.ReleaseComObject((object)word);
        }
        return new Dictionary<string, int> { { "Word", wordPid }, { "Excel", excelPid } };
    }

    private static void CheckLiveSmartPipe(int alpha, int beta, int closedAlpha)
    {
        var ct = CancellationToken.None;
        using (var pipe = new OpenOfficeDocumentPipe("word",
            _ => Task.FromResult<IReadOnlyList<OpenOfficeDocument>>(new OpenOfficeDocument[0]),
            (unused, token) => Task.FromResult(new HostActionResult { Success = false })))
        {
            var documents = Await(pipe.ListAsync("excel", ct), 15);
            Func<int, OpenOfficeDocument> getFixture = pid => documents.Single(doc => doc.ProcessId == pid && doc.Name == "TwinFixture.xlsx");
            Func<OpenOfficeDocument, string, HostActionResult> read = (doc, id) => Await(pipe.ReadAsync(doc, new OpenOfficeReadRequest
            {
                DocumentId = id,
                SmartTemplate = new SmartExcelQuery { WorkbookId = id, Sheet = "SyntheticData", Table = "FixtureTable",
                    Rows = new[] { 2, 3 }, VisibleOnly = true }
            }, ct), 15);
            var a = getFixture(alpha);
            var b = getFixture(beta);
            Require(a.Id != b.Id && documents.All(doc => doc.ProcessId != closedAlpha), "Workbook discovery used a stale identity.");
            var fromA = read(a, a.Id);
            var fromB = read(b, b.Id);
            Require(fromA.Success && fromB.Success, "A fixture did not respond over the live Office pipe.");
            Require(JsonSerializer.Serialize(fromA.Details).Contains("ALPHA Synthetic 002") &&
                JsonSerializer.Serialize(fromB.Details).Contains("BETA Synthetic 002"), "The two live Excel sources were confused.");
            Require(!read(b, a.Id).Success, "A worksheet read was accepted with a different server's workbook ID.");
            var stale = new OpenOfficeDocument { Name = a.Name, App = "excel", Id = a.Id, ProcessId = closedAlpha };
            Require(!read(stale, a.Id).Success, "The closed Excel PID accepted a worksheet read.");
            Console.WriteLine("PASS live Excel Add-in named pipes: reopened ALPHA and existing BETA selected by PID; crossed and closed identities rejected.");
            var unsaved = documents.SingleOrDefault(doc => doc.ProcessId == alpha && doc.Name == "Book1" && string.IsNullOrEmpty(doc.Folder));
            if (unsaved != null)
            {
                var pending = Await(pipe.ReadAsync(unsaved, new OpenOfficeReadRequest
                {
                    DocumentId = unsaved.Id,
                    SmartTemplate = new SmartExcelQuery { WorkbookId = unsaved.Id }
                }, ct), 15);
                Require(pending.Success && JsonSerializer.Serialize(pending.Details).Contains("Sheet1"), "Unsaved fixture workbook was not readable.");
                Console.WriteLine("PASS live named pipe: unsaved Book1 discovered and read without a disk path.");
            }
        }
    }

    private sealed class SmartUiSource : IOpenOfficeDocuments
    {
        private readonly OpenOfficeDocument book;
        private readonly Func<OpenOfficeReadRequest, CancellationToken, Task<HostActionResult>> read;
        public SmartUiSource(string id, Func<OpenOfficeReadRequest, CancellationToken, Task<HostActionResult>> read)
        {
            this.read = read;
            book = new OpenOfficeDocument { App = "excel", Id = id, Name = "Synthetic workbook", ProcessId = 1 };
        }
        public Task<IReadOnlyList<OpenOfficeDocument>> ListAsync(string app, CancellationToken ct)
        { return Task.FromResult<IReadOnlyList<OpenOfficeDocument>>(new[] { book }); }
        public Task<HostActionResult> ReadAsync(OpenOfficeDocument source, OpenOfficeReadRequest request, CancellationToken ct)
        { return read(request, ct); }
    }

    private sealed class SmartUiWord : System.Runtime.Remoting.Proxies.RealProxy
    {
        private readonly object adapter;
        private readonly string folder;
        internal interface IFixtureWord : IWordHostAdapter, ISmartTemplateWordHost { }
        public SmartUiWord(object adapter, string folder) : base(typeof(IFixtureWord)) { this.adapter = adapter; this.folder = folder; }
        public override System.Runtime.Remoting.Messaging.IMessage Invoke(System.Runtime.Remoting.Messaging.IMessage message)
        {
            var call = (System.Runtime.Remoting.Messaging.IMethodCallMessage)message;
            try
            {
                object reply;
                if (call.MethodName == "ConfirmSmartTemplateAsync") reply = Task.FromResult(true);
                else if (call.MethodName == "PickSmartTemplateAsync" && (bool)call.Args[0]) reply = Task.FromResult(folder);
                else reply = call.MethodBase.Invoke(adapter, call.Args);
                return new System.Runtime.Remoting.Messaging.ReturnMessage(reply, null, 0, call.LogicalCallContext, call);
            }
            catch (Exception error) { return new System.Runtime.Remoting.Messaging.ReturnMessage(error.GetBaseException(), call); }
        }
    }

    private static void CheckSmartWordWebView(string ui, string scratch)
    {
        using (var pane = new TaskPaneHostControl { Dock = DockStyle.Fill })
        using (var form = new Form { Text = "Smart Template Release fixture", ClientSize = new Size(430, 840), ShowInTaskbar = false })
        {
            form.Controls.Add(pane);
            Exception failure = null;
            form.Shown += async (sender, args) =>
            {
                dynamic word = null, doc = null, excel = null, book = null;
                object fixtureExcelAdapter = null;
                bool ownsWord = false;
                try
                {
                    var config = new SharedConfigService(Path.Combine(scratch, "SmartUiConfig"));
                    config.Save(new SharedConfigPatch { Provider = "google", ApiKey = "" });
                    using (var offline = new OfflineOnly())
                    using (var gateway = new AiGatewayClient(offline))
                    using (var bootstrap = new WebViewBridgeDispatcher(config, gateway))
                    {
                        await pane.InitializeAsync(bootstrap, "Word", ui, "taskpane.html");
                        var web = (WebView2)typeof(TaskPaneHostControl).GetField("_webView", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pane);
                        Require(web.CoreWebView2 != null, "Word WebView2 did not initialize.");
                        excel = StartExcel();
                        var excelAdapter = ExcelAdapter(excel);
                        fixtureExcelAdapter = excelAdapter;
                        book = excel.Workbooks.Add();
                        dynamic sheet = book.ActiveSheet;
                        sheet.Name = "Source";
                        var sampleRows = new object[501, 1];
                        sampleRows[0, 0] = "HoTen";
                        sampleRows[1, 0] = "Synthetic Word Data";
                        for (var row = 2; row < sampleRows.GetLength(0); row++) sampleRows[row, 0] = "Synthetic Row " + row;
                        sheet.Range["A1:A501"].Value2 = sampleRows;
                        var old = new HashSet<int>(Process.GetProcessesByName("WINWORD").Select(process => process.Id));
                        word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
                        Require(word.Documents.Count == 0, "Word automation is already in use.");
                        doc = word.Documents.Add();
                        uint pid;
                        GetWindowThreadProcessId(new IntPtr((int)doc.ActiveWindow.Hwnd), out pid);
                        ownsWord = pid != 0 && !old.Contains((int)pid);
                        Require(ownsWord, "Word fixture process could not be verified.");
                        doc.Content.Text = "{{HoTen}}\r" + string.Join("\r", Enumerable.Range(1, 42)
                            .Select(i => "{{FixtureFieldWithAVeryLongNameForPaneLayout" + i + "}}"));
                        object file = Path.Combine(scratch, "word-template.docx");
                        object format = 16;
                        doc.SaveAs2(ref file, ref format);
                        var adapter = Activator.CreateInstance(Assembly.Load("AiOffice.WordAddin").GetType("AiOffice.WordAddin.WordComExecutor"),
                            new object[] { word, StaThreadInvoker.CreatePersistent() });
                        var dataReader = excelAdapter.GetType().GetMethod("ReadSmartTemplateSourceAsync");
                        var excelId = await ((IAgentSelectionHost)excelAdapter).GetAgentDocumentKeyAsync(CancellationToken.None);
                        using (var dispatcher = new WebViewBridgeDispatcher(config, gateway, (IOfficeHostContext)adapter,
                            (IWordHostAdapter)new SmartUiWord(adapter, scratch).GetTransparentProxy(), null, null, null, null, null, null))
                        {
                            dispatcher.OpenOfficeDocuments = new SmartUiSource(excelId, (request, ct) =>
                                (Task<HostActionResult>)dataReader.Invoke(excelAdapter, new object[] { request, ct }));
                            dispatcher.RenderAttachmentPdfPage = WindowsPdfPreview.RenderAttachmentPageAsync;
                            dispatcher.RenderSmartPreviewPage = WindowsPdfPreview.RenderSmartPageAsync;
                            typeof(TaskPaneHostControl).GetField("_dispatcher", BindingFlags.NonPublic | BindingFlags.Instance)
                                .SetValue(pane, dispatcher);
                            web.CoreWebView2.Settings.AreDefaultScriptDialogsEnabled = false;
                            web.CoreWebView2.ScriptDialogOpening += (host, dialog) => dialog.Accept();
                            await WaitFor(web, "!!document.querySelector('#smart-template:not([hidden]) button')", "Word Smart Template controls");
                            await ConfirmAsset(web, ui, "smartTemplate.js");
                            await Script(web, "document.querySelector('#smart-template summary').click()");
                            await WaitFor(web, "document.querySelector('#smart-template select').options.length===1", "Excel workbook list in Word");
                            await SmartClick(web, "Chọn workbook");
                            await WaitFor(web, "document.querySelector('#smart-template input[maxlength=\"32\"]').value==='A1:A501'", "Excel source scope loaded");
                            await SmartClick(web, "Đọc vùng và chọn hàng");
                            await WaitFor(web, "document.querySelector('#smart-template').innerText.includes('500 bản ghi được chọn')", "Excel 500-row count in Word");
                            await Script(web, "Array.from(document.querySelectorAll('#smart-template label')).find(l=>" +
                                "l.textContent.includes('Chọn toàn bộ bản ghi')).querySelector('input').click()");
                            await WaitFor(web, "document.querySelector('#smart-template .smart-records input')!==null", "Displayed first page of Excel records");
                            await Script(web, "document.querySelector('#smart-template .smart-records input').click()");
                            await WaitFor(web, "document.querySelector('#smart-template').innerText.includes('1 bản ghi được chọn')", "Excel row count in Word");
                            await SmartClick(web, "Dùng Word đang mở");
                            await WaitFor(web, "document.querySelector('#smart-template').innerText.includes('43 trường')", "Read active Word template");
                            await SmartClick(web, "Ánh xạ dữ liệu");
                            await WaitFor(web, "!!document.querySelector('#smart-template .smart-card select')&&" +
                                "document.querySelector('#smart-template .smart-card select').value==='A'", "C# mapping visible in Word");
                            foreach (var width in new[] { 185, 270, 400, 590 })
                            {
                                form.ClientSize = new Size(width, 740);
                                var fit = "document.querySelectorAll('#smart-template .smart-card').length===43&&" +
                                    "Array.from(document.querySelectorAll('#smart-template button,#smart-template input,#smart-template select,#smart-template .smart-card'))" +
                                    ".filter(b=>b.getClientRects().length).every(b=>b.getBoundingClientRect().right<=innerWidth+1&&b.getBoundingClientRect().left>=-1)";
                                await WaitFor(web, "Math.abs(innerWidth-" + width + ")<=1&&" + fit, "Smart Template dark " + width);
                                await Click(web, "btn-theme");
                                await WaitFor(web, "document.body.classList.contains('theme-light')&&" + fit, "Smart Template light " + width);
                                await Click(web, "btn-theme");
                            }
                            var presetName = "document.querySelector('#smart-template input[maxlength=\"80\"]')";
                            await Script(web, presetName + ".value='Synthetic mapping'");
                            await SmartClick(web, "Lưu");
                            var options = "Array.from(document.querySelectorAll('#smart-template select option'))";
                            await WaitFor(web, options + ".some(o=>o.textContent==='Synthetic mapping')", "Saved Smart Template mapping");
                            await Script(web, presetName + ".value='Updated synthetic mapping'");
                            await SmartClick(web, "Lưu");
                            await WaitFor(web, options + ".some(o=>o.textContent==='Updated synthetic mapping')", "Edited Smart Template mapping");
                            await Script(web, presetName + ".value='Synthetic mapping copy'");
                            await SmartClick(web, "Sao chép");
                            await WaitFor(web, options + ".some(o=>o.textContent==='Synthetic mapping copy')", "Copied Smart Template mapping");
                            await SmartClick(web, "Xóa");
                            await WaitFor(web, "!" + options + ".some(o=>o.textContent==='Synthetic mapping copy')", "Deleted only the Smart Template copy");
                            await SmartClick(web, "Kiểm tra trước khi xuất");
                            await SmartClick(web, "Chọn thư mục");
                            await WaitFor(web, "document.querySelector('#smart-template').innerText.includes(" + Quote(scratch) + ")", "Destination folder shown");
                            await SmartClick(web, "Xem trước");
                            await WaitFor(web, "document.querySelector('#smart-template').textContent.includes('Synthetic Word Data')", "Record value preview");
                            await SmartClick(web, "Xem trang Word");
                            await WaitFor(web, "!!document.querySelector('#smart-template img[src]')&&document.querySelector('#smart-template img[src]').complete&&" +
                                "document.querySelector('#smart-template img[src]').naturalWidth>0", "Rendered Word preview image");
                            sheet.Range["A1"].Value2 = "Changed header";
                            await SmartClick(web, "Tiếp tục xuất");
                            await WaitFor(web, "document.querySelector('#smart-template-status').textContent.includes('Cấu trúc nguồn đã đổi')", "Changed live Excel column schema rejected");
                            Require(!File.Exists(Path.Combine(scratch, "1.docx")), "Changed Excel schema produced a file.");
                            sheet.Range["A1"].Value2 = "HoTen";
                            await SmartClick(web, "Quay lại xem trước");
                            sheet.Range["A2"].Value2 = "Changed after preview";
                            await SmartClick(web, "Tiếp tục xuất");
                            await WaitFor(web, "document.querySelector('#smart-template-status').textContent.includes('Dữ liệu hoặc hàng hiển thị đã đổi')", "Stale live Excel values rejected");
                            Require(!File.Exists(Path.Combine(scratch, "1.docx")), "Stale Excel data produced a file.");
                            await SmartClick(web, "Quay lại xem trước");
                            await SmartClick(web, "Xem trước");
                            await WaitFor(web, "document.querySelector('#smart-template').textContent.includes('Changed after preview')", "Refresh live Excel snapshot");
                            dynamic switched = word.Documents.Add();
                            try
                            {
                                await SmartClick(web, "Tiếp tục xuất");
                                await WaitFor(web, "document.querySelector('#smart-template-status').textContent.includes('tài liệu Word đang mở đã đổi')", "Changed active Word fixture rejected");
                                Require(!File.Exists(Path.Combine(scratch, "1.docx")), "Export accepted a different active Word document.");
                            }
                            finally { switched.Close(0); }
                            await SmartClick(web, "Quay lại xem trước");
                            await SmartClick(web, "Xem trước");
                            await WaitFor(web, "document.querySelector('#smart-template').textContent.includes('Changed after preview')", "Preview current Word document again");
                            await SmartClick(web, "Tiếp tục xuất");
                            await WaitFor(web, "document.querySelector('#smart-template').innerText.includes('Thành công')", "Successful export status");
                            Require(File.Exists(Path.Combine(scratch, "1.docx")), "Smart Template UI export did not create DOCX.");
                            Require(offline.Calls == 0, "Smart Template sent a model request.");
                            await SmartClick(web, "Quay lại xem trước");
                            book.Close(false);
                            book = null;
                            await SmartClick(web, "Xem trước");
                            await WaitFor(web, "document.querySelector('#smart-template-status').textContent.includes('Workbook đã đóng')&&" +
                                "!Array.from(document.querySelectorAll('#smart-template button')).some(b=>b.getClientRects().length&&b.textContent==='Tiếp tục xuất')&&" +
                                "!document.querySelector('#smart-template img[src]')", "Closed source clears preview and export controls");
                            Console.WriteLine("PASS Word WebView2 + Word/Excel COM: source, snapshot, mapping, page preview, DOCX export, four widths and both themes, AI=0.");
                        }
                    }
                }
                catch (Exception error) { failure = error; }
                finally
                {
                    if (doc != null) doc.Close(0);
                    if (word != null && ownsWord && word.Documents.Count == 0) word.Quit(0);
                    if (fixtureExcelAdapter != null)
                        fixtureExcelAdapter.GetType().GetMethod("ClearSmartWorkbookPins", BindingFlags.NonPublic | BindingFlags.Instance)
                            .Invoke(fixtureExcelAdapter, null);
                    if (book != null) book.Close(false);
                    if (excel != null && excel.Workbooks.Count == 0) excel.Quit();
                    book = null;
                    excel = null;
                    fixtureExcelAdapter = null;
                    form.Close();
                }
            };
            Application.Run(form);
            GC.Collect();
            GC.WaitForPendingFinalizers();
            if (failure != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
        }
    }

    private static Task SmartClick(WebView2 web, string caption)
    {
        return Script(web, "Array.from(document.querySelectorAll('#smart-template button'))" +
            ".find(b=>b.getClientRects().length&&b.textContent===" + Quote(caption) + ").click()");
    }

    private static void Require(bool pass, string message)
    {
        if (!pass) throw new InvalidOperationException(message);
    }

    private static void CheckBrowserRuntime(string scratch)
    {
        using (var form = new Form { Text = "Office Add-in WebView2 fixture", Size = new Size(320, 260), ShowInTaskbar = false })
        {
            var web = new WebView2 { Dock = DockStyle.Fill };
            form.Controls.Add(web);
            Exception failure = null;
            form.Shown += async (sender, args) =>
            {
                try
                {
                    var env = await CoreWebView2Environment.CreateAsync(null, Path.Combine(scratch, "Browser"));
                    Console.WriteLine("Bare WebView2 runtime " + env.BrowserVersionString + " window=" + web.Handle);
                    await web.EnsureCoreWebView2Async(env);
                    web.NavigateToString("<body>Test fixture</body>");
                    Console.WriteLine("PASS bare WebView2 controller.");
                }
                catch (Exception error) { failure = error; }
                finally { form.Close(); }
            };
            Application.Run(form);
            if (failure != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
        }
    }

    private static void Await(Task task, int seconds)
    {
        var deadline = Stopwatch.StartNew();
        while (!task.IsCompleted && deadline.Elapsed.TotalSeconds < seconds)
        {
            Application.DoEvents();
            Thread.Sleep(12);
        }
        Require(task.IsCompleted, "Operation did not finish.");
        task.GetAwaiter().GetResult();
    }

    private static T Await<T>(Task<T> task, int seconds)
    {
        Await((Task)task, seconds);
        return task.GetAwaiter().GetResult();
    }

    private sealed class WireSample
    {
        public long Milliseconds;
        public int Status, Tools;
        public int SystemBytes, SchemaBytes, HistoryBytes, WorkbookBytes, ToolResultBytes, ReplayedBytes, PayloadBytes;
        public int? Input, Output, Cached;
        public string Model;
    }

    private sealed class RouterMeter : DelegatingHandler
    {
        public readonly List<WireSample> Calls = new List<WireSample>();
        private readonly HashSet<string> previousBlocks = new HashSet<string>(StringComparer.Ordinal);

        public RouterMeter() : base(new HttpClientHandler { UseProxy = false, AllowAutoRedirect = false }) { }

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
        {
            Require(request.RequestUri.IsLoopback, "Use the local configured 9Router.");
            var sample = new WireSample();
            lock (Calls) Calls.Add(sample);
            var payload = await request.Content.ReadAsStringAsync();
            sample.PayloadBytes = Encoding.UTF8.GetByteCount(payload);
            using (var requestDocument = JsonDocument.Parse(payload))
            {
                JsonElement tools;
                if (requestDocument.RootElement.TryGetProperty("tools", out tools))
                {
                    sample.Tools = tools.GetArrayLength();
                    sample.SchemaBytes = CountBytes(tools, sample);
                }
                var names = new Dictionary<string, string>();
                foreach (var message in requestDocument.RootElement.GetProperty("messages").EnumerateArray())
                {
                    JsonElement calls, text;
                    if (message.TryGetProperty("tool_calls", out calls) && calls.ValueKind == JsonValueKind.Array)
                        foreach (var call in calls.EnumerateArray())
                            names[call.GetProperty("id").GetString()] = call.GetProperty("function").GetProperty("name").GetString();
                    var bytes = CountBytes(message, sample);
                    var role = message.GetProperty("role").GetString();
                    if (role == "system") sample.SystemBytes += bytes;
                    if (role == "tool")
                    {
                        string name;
                        if (names.TryGetValue(message.GetProperty("tool_call_id").GetString(), out name) &&
                            (name == "scan_workspace" || name == "inspect_range")) sample.WorkbookBytes += bytes;
                        else sample.ToolResultBytes += bytes;
                    }
                    if (message.TryGetProperty("content", out text) && text.ValueKind == JsonValueKind.String &&
                        text.GetString().StartsWith("[Benchmark history] ", StringComparison.Ordinal)) sample.HistoryBytes += bytes;
                }
            }
            var watch = Stopwatch.StartNew();
            var response = await base.SendAsync(request, token);
            sample.Status = (int)response.StatusCode;
            var body = await response.Content.ReadAsStringAsync();
            sample.Milliseconds = watch.ElapsedMilliseconds;
            try
            {
                using (var responseDocument = JsonDocument.Parse(body))
                {
                    var root = responseDocument.RootElement;
                    JsonElement model, usage, details;
                    if (root.TryGetProperty("model", out model) && model.ValueKind == JsonValueKind.String)
                        sample.Model = model.GetString();
                    if (root.TryGetProperty("usage", out usage) && usage.ValueKind == JsonValueKind.Object)
                    {
                        sample.Input = ReadInt(usage, "prompt_tokens");
                        sample.Output = ReadInt(usage, "completion_tokens");
                        if (usage.TryGetProperty("prompt_tokens_details", out details) && details.ValueKind == JsonValueKind.Object)
                            sample.Cached = ReadInt(details, "cached_tokens");
                    }
                }
            }
            catch (JsonException) { }
            return response;
        }

        private int CountBytes(JsonElement value, WireSample sample)
        {
            var raw = value.GetRawText();
            var bytes = Encoding.UTF8.GetByteCount(raw);
            if (!previousBlocks.Add(raw)) sample.ReplayedBytes += bytes;
            return bytes;
        }
    }

    private static int? ReadInt(JsonElement root, string name)
    {
        JsonElement value;
        int parsed;
        return root.TryGetProperty(name, out value) && value.ValueKind == JsonValueKind.Number && value.TryGetInt32(out parsed)
            ? parsed : (int?)null;
    }

    private static string SumUsage(IEnumerable<int?> values)
    {
        var metrics = values.ToArray();
        if (metrics.Length == 0 || metrics.All(value => !value.HasValue)) return "n/a";
        var sum = metrics.Where(value => value.HasValue).Sum(value => value.Value).ToString();
        return metrics.All(value => value.HasValue) ? sum : sum + "+unknown";
    }

    private static void RunRouter(dynamic excel, object adapter, int repeats, bool optimizedOnly, bool simpleOnly)
    {
        var service = new SharedConfigService();
        var config = (SharedConfig)typeof(SharedConfigService).GetMethod("Read", BindingFlags.NonPublic | BindingFlags.Instance)
            .Invoke(service, new object[] { false });
        Require(config.Provider == "9router" && new Uri(config.RouterBaseUrl).IsLoopback, "The configured provider is not local 9Router.");
        Console.WriteLine("Configured 9Router model: " + config.RouterModel);
        var goals = new[] {
            "Chỉ tô ô thiếu trong A2:A4 bằng định dạng có điều kiện, giữ nguyên font và độ rộng cột. Giữ nguyên nội dung mọi ô.",
            "Sửa số liệu Excel: đổi B2 thành 42. Chỉ sửa B2 và giữ nguyên nội dung các ô còn lại."
        };
        var allCorrect = true;
        for (var scenario = simpleOnly ? 1 : 0; scenario < goals.Length; scenario++)
        {
            for (var trial = 1; trial <= repeats; trial++)
            foreach (var optimize in optimizedOnly ? new[] { true } : new[] { false, true })
            {
                dynamic book = excel.Workbooks.Add();
                try
                {
                    dynamic sheet = book.ActiveSheet;
                    sheet.Name = "Fixture";
                    sheet.Range["A1"].Value2 = "Item";
                    sheet.Range["A2"].Value2 = "synthetic";
                    sheet.Range["A4"].Value2 = "keep";
                    sheet.Range["B2"].Value2 = 7;
                    sheet.Range["B3"].Formula = "=B2*2";
                    sheet.Range["A2:A4"].Font.Name = "Arial";
                    sheet.Range["A2:A4"].ColumnWidth = 18;
                    var result = MeasureRouterCase(config, adapter, goals[scenario], optimize, scenario + 1, trial);
                    sheet = book.ActiveSheet;
                    var unchanged = sheet.Range["A2"].Value2 == "synthetic" && sheet.Range["A3"].Value2 == null &&
                        sheet.Range["A4"].Value2 == "keep" && sheet.Range["B3"].Formula == "=B2*2" &&
                        sheet.Range["A2:A4"].Font.Name == "Arial" && (double)sheet.Range["A2:A4"].ColumnWidth == 18;
                    bool correct = result != null && result.Completed && unchanged && book.Worksheets.Count == 1 &&
                        (scenario == 0
                            ? sheet.Range["A2:A4"].FormatConditions.Count == 1 && (double)sheet.Range["B2"].Value2 == 7 &&
                              sheet.Range["A2"].DisplayFormat.Interior.Color == sheet.Range["A4"].DisplayFormat.Interior.Color &&
                              sheet.Range["A3"].DisplayFormat.Interior.Color != sheet.Range["A2"].DisplayFormat.Interior.Color
                            : (double)sheet.Range["B2"].Value2 == 42 && sheet.Range["A2:A4"].FormatConditions.Count == 0);
                    allCorrect &= correct;
                    Console.WriteLine("Case " + (scenario + 1) + " trial=" + trial + " optimize=" + optimize + " workbook result: " + (correct ? "PASS" : "FAIL"));
                }
                finally { book.Close(false); }
            }
        }
        Require(allCorrect, "At least one live model test produced an incorrect workbook result.");
    }

    private static AgentRunResult MeasureRouterCase(SharedConfig config, object adapter, string goal, bool optimize, int scenario, int trial)
    {
        var host = (IAgentSelectionHost)adapter;
        using (var limit = new CancellationTokenSource(TimeSpan.FromSeconds(150)))
        using (var meter = new RouterMeter())
        using (var gateway = new AiGatewayClient(meter))
        {
            var token = limit.Token;
            var request = new AgentRunRequest
            {
                Host = "excel", UserGoal = goal, MaxTurns = 6, AutoResume = false, EnableDualAgentAudit = false,
                ContextOptions = new AgentExecutionOptions
                {
                    Host = "excel", ExcelAdapter = (IExcelHostAdapter)adapter, OptimizeTools = optimize,
                    Selection = Await(host.CaptureAgentSelectionAsync(token), 10), ReadActiveDocumentKey = host.GetAgentDocumentKeyAsync
                }
            };
            var total = Stopwatch.StartNew();
            AgentRunResult result = null;
            try
            {
                result = Await(OfficeAgentLoop.RunAgentLoopAsync(request, (messages, tools) => gateway.ChatAsync(new AiChatRequest
                {
                    Provider = "9router", ApiKey = config.ApiKey, RouterBaseUrl = config.RouterBaseUrl, Model = config.RouterModel,
                    Temperature = config.Temperature, Messages = messages, Tools = tools
                }, token), step =>
                {
                    if (step.Type != "tool_call") return;
                    var before = request.ContextOptions.Selection;
                    var now = host.CaptureAgentSelectionAsync(token).GetAwaiter().GetResult();
                    if (before.DocumentKey != now.DocumentKey || before.TargetKey != now.TargetKey || before.Address != now.Address)
                        Console.WriteLine("Fixture selection changed before " + step.Name + ": workbook=" + (before.DocumentKey == now.DocumentKey) +
                            ", sheet=" + before.TargetKey + " -> " + now.TargetKey + ", address=" + before.Address + " -> " + now.Address);
                }, token, null), 155);
            }
            catch (Exception error)
            {
                var upstream = error as AiGatewayException;
                Console.WriteLine("Agent error type=" + error.GetType().Name + (upstream == null ? "" : " HTTP=" + upstream.StatusCode));
            }
            var calls = meter.Calls.ToArray();
            Console.WriteLine("Case " + scenario + " trial=" + trial + " optimize=" + optimize + "; requests=" + calls.Length +
                "; tools=" + string.Join(",", calls.Select(call => call.Tools)) + "; HTTP=" +
                string.Join(",", calls.Select(call => call.Status)) + "; input=" + SumUsage(calls.Select(call => call.Input)) +
                "; output=" + SumUsage(calls.Select(call => call.Output)) + "; cached=" + SumUsage(calls.Select(call => call.Cached)) +
                "; HTTP ms=" + calls.Sum(call => call.Milliseconds) + "; total ms=" + total.ElapsedMilliseconds +
                "; reported models=" + string.Join(",", calls.Select(call => call.Model).Where(model => model != null).Distinct()));
            Console.WriteLine("Wire bytes per request (system/schema/history/workbook/other-tool/replayed/total): " +
                string.Join(", ", calls.Select(call => string.Join("/", call.SystemBytes, call.SchemaBytes, call.HistoryBytes,
                    call.WorkbookBytes, call.ToolResultBytes, call.ReplayedBytes, call.PayloadBytes))));
            if (result != null)
            {
                Console.WriteLine("Actions: " + string.Join(",", result.ActionsTaken.Select(action => action.Name + "=" +
                    (action.Result.Success ? "OK" : action.Result.ErrorType ?? "error"))) + "; completed=" + result.Completed);
                foreach (var action in result.ActionsTaken.Where(action => !action.Result.Success))
                {
                    using (var args = JsonDocument.Parse(action.ArgumentsJson))
                    {
                        JsonElement sheetName, address;
                        var target = args.RootElement.TryGetProperty("sheetName", out sheetName) ? sheetName.ToString() : "(active)";
                        if (args.RootElement.TryGetProperty("targetAddress", out address)) target += "!" + address;
                        Console.WriteLine("Fixture tool failure " + action.Name + " on " + target + ": " + action.Result.Error);
                    }
                }
            }
            return result;
        }
    }

    private static void RunRegression(dynamic excel, object adapter)
    {
        dynamic book = excel.Workbooks.Add();
        dynamic source = null;
        try
        {
            dynamic sheet = book.ActiveSheet;
            sheet.Name = "Fixture";
            sheet.Range["A1:B4"].Value2 = new object[,] { { "Item", "Amount" }, { "K-1", 2 }, { "K-2", 6 }, { "K-20", 3 } };
            var selectionHost = (IAgentSelectionHost)adapter;
            var initial = Await(selectionHost.CaptureAgentSelectionAsync(CancellationToken.None), 10);
            GC.Collect();
            GC.WaitForPendingFinalizers();
            var afterCollection = Await(selectionHost.CaptureAgentSelectionAsync(CancellationToken.None), 10);
            Console.WriteLine("Fixture CodeName: '" + sheet.CodeName + "', lease " + initial.TargetKey + " -> " + afterCollection.TargetKey);
            source = excel.Workbooks.Add();
            source.ActiveSheet.Name = "Source";
            source.ActiveSheet.Range["A1:A4"].Value2 = new object[,] { { "Item" }, { "K-1" }, { "K-3" }, { "K-20" } };
            book.Activate();
            sheet.Activate();
            Require((string)excel.ActiveWorkbook.Name == (string)book.Name, "The destination fixture is not Excel's active workbook.");
            var sources = Await(((IOpenExcelWorkbookHost)adapter).ListOpenWorkbooksAsync(CancellationToken.None), 10);
            var sourceName = (string)source.Name;
            Console.WriteLine("Open fixtures: " + string.Join(",", sources.Select(item => item.Name + ":" + item.IsActive)));
            var sourceId = sources.Single(item => item.Name == sourceName).Id;
            int approvals = 0;
            var comparison = RunFixtureAgent(adapter, "Đối chiếu hai workbook rồi tô mã lệch ở cột A.",
                new[] { FixtureCall("reconcile_excel_tables", new {
                    left = new { sheetName = "Fixture", address = "A1:A4", keyColumn = "Item" },
                    right = new { workbookId = sourceId, sheetName = "Source", address = "A1:A4", keyColumn = "Item" }
                }),
                    FixtureCall("inspect_range", new { host = "excel", sheetName = "Fixture", targetAddress = "A2:A4", includeMetadata = true }),
                    FixtureCall("apply_styling", new { host = "excel", targetAddress = "A2:A4", conditionalFormatType = "textEquals", conditionalFormula1 = "K-2" }) },
                confirmation => { approvals++; return Task.FromResult(true); });
            using (var diff = JsonDocument.Parse(JsonSerializer.Serialize(comparison.ActionsTaken[0].Result.Details)))
            {
                Require(approvals == 1 && diff.RootElement.GetProperty("onlyLeft")[0].GetString() == "K-2" &&
                    diff.RootElement.GetProperty("onlyRight")[0].GetString() == "K-3", "Reconciliation missed key or source permission.");
            }
            sheet = book.ActiveSheet;
            Require(sheet.Range["A2"].DisplayFormat.Interior.Color == sheet.Range["A4"].DisplayFormat.Interior.Color &&
                sheet.Range["A3"].DisplayFormat.Interior.Color != sheet.Range["A2"].DisplayFormat.Interior.Color &&
                source.ActiveSheet.Range["A1:A4"].FormatConditions.Count == 0, "Highlight was not restricted to the mismatched key and target workbook.");
            Console.WriteLine("PASS Agent stub + Excel COM: compared two workbooks and highlighted only the mismatch after source approval.");

            var pivot = FixtureCall("insert_excel_pivot", new { sourceSheetName = "Fixture", sourceRange = "A1:B4",
                destinationSheetName = "Fixture", destinationCell = "E1", pivotTableName = "FixturePivot",
                rowFields = new[] { "Item" }, dataFields = new[] { new { fieldName = "Amount", function = "sum" } } });
            var chart = FixtureCall("insert_excel_chart", new { sheetName = "Fixture", sourceRange = "E1:F4", chartType = "column" });
            var write = FixtureCall("write_range_data", new { host = "excel", targetAddress = "B2", values = new[] { new[] { "8" } } });
            var repeated = FixtureCall("write_range_data", new { values = new[] { new[] { "8" } }, targetAddress = "B2", host = "excel" });
            var inspect = FixtureCall("inspect_range", new { host = "excel", sheetName = "Fixture", targetAddress = "B2", includeMetadata = true });
            var mixed = RunFixtureAgent(adapter, "Tạo pivot và biểu đồ rồi sửa B2 thành 8.", new[] { pivot, chart, inspect, write, repeated }, null);
            sheet = book.ActiveSheet;
            Require(sheet.PivotTables().Count == 1 && sheet.ChartObjects().Count == 1 && Convert.ToInt32(sheet.Range["B2"].Value2) == 8 &&
                mixed.ActionsTaken.Count(action => action.Name == "write_range_data" && action.Result.Success) == 1 &&
                !mixed.ActionsTaken.Last().Result.Success, "Pivot/chart, compound write, or duplicate suppression failed.");
            Console.WriteLine("PASS Agent stub + Excel COM: one Pivot, one chart, one write. Reordered duplicate was blocked.");
        }
        finally
        {
            if (source != null) source.Close(false);
            book.Close(false);
        }
    }

    private static AgentRunResult RunFixtureAgent(object adapter, string goal, AiToolCall[] calls,
        Func<AgentConfirmationRequest, Task<bool>> approve)
    {
        int next = 0;
        var host = (IAgentSelectionHost)adapter;
        var token = CancellationToken.None;
        var request = new AgentRunRequest
        {
            Host = "excel", UserGoal = goal, MaxTurns = calls.Length + 1, AutoResume = false, EnableDualAgentAudit = false,
            ContextOptions = new AgentExecutionOptions
            {
                Host = "excel", ExcelAdapter = (IExcelHostAdapter)adapter, OptimizeTools = true,
                RequestUserConfirmation = approve, Selection = Await(host.CaptureAgentSelectionAsync(token), 10),
                ReadActiveDocumentKey = host.GetAgentDocumentKeyAsync
            }
        };
        var result = Await(OfficeAgentLoop.RunAgentLoopAsync(request, (messages, tools) =>
        {
            if (next >= calls.Length) return Task.FromResult(new AiChatResponse { Text = "Đã xử lý dữ liệu giả lập." });
            var call = calls[next++];
            call.Id = "synthetic-" + next;
            return Task.FromResult(new AiChatResponse { ToolCalls = new List<AiToolCall> { call } });
        }, null, token, null), 75);
        foreach (var action in result.ActionsTaken)
            Console.WriteLine(action.Name + ": " + (action.Result.Success ? "ok" : action.Result.Error ?? action.Result.ErrorType));
        Require(result.ActionsTaken.Count >= 2 && result.ActionsTaken[0].Result.Success && result.ActionsTaken[1].Result.Success,
            "Required native actions did not execute.");
        return result;
    }

    private static AiToolCall FixtureCall(string name, object arguments)
    {
        return new AiToolCall { Function = new AiToolFunctionCall { Name = name, Arguments = JsonSerializer.Serialize(arguments) } };
    }

    private static void RunQuickEdits(dynamic excel, object adapter)
    {
        dynamic book = excel.Workbooks.Add();
        dynamic other = null;
        try
        {
            dynamic sheet = book.ActiveSheet;
            sheet.Range["A1:B2"].Value2 = new object[,] { { "Name", "Amount" }, { "Synthetic", 7 } };
            sheet.Range["A1:B1"].Font.Bold = false;
            sheet.Range["A1"].Font.Italic = true;
            sheet.Range["C5"].Value2 = "Old";
            sheet.Range["B3"].Formula = "=B2*2";
            var commands = new[] { "Đổi B2 thành 42.", "Ghi chữ Đã thanh toán vào C5.", "Tô đỏ vùng A1:A10.",
                "Căn giữa vùng A1:D20.", "Ghi chữ \"=1+1\" vào C5." };
            foreach (var command in commands)
            {
                var result = RunQuickEdit(adapter, command, true, null);
                var action = result.ActionsTaken.Single().Result;
                Require(result.Completed && result.Turns == 0, command + " " + result.FinalMessage);
                if (command.Contains("42")) Require((double)sheet.Range["B2"].Value2 == 42, "Numeric value changed type.");
                if (command.Contains("thanh toán")) Require((string)sheet.Range["C5"].Value2 == "Đã thanh toán", "Text changed.");
                if (command.Contains("=1+1")) Require((string)sheet.Range["C5"].Value2 == "=1+1" &&
                    !(bool)sheet.Range["C5"].HasFormula, "Literal was evaluated as a formula.");
                if (command.Contains("Tô đỏ")) Require(Convert.ToInt32(sheet.Range["A1:A10"].Interior.Color) == 255, "Wrong fill.");
                if (command.Contains("Căn giữa")) Require(Convert.ToInt32(sheet.Range["A1:D20"].HorizontalAlignment) == -4108, "Wrong alignment.");
                var token = (string)action.Details.GetType().GetProperty("snapshot").GetValue(action.Details, null);
                Require(Await(((IExcelHostAdapter)adapter).RestoreSnapshotAsync(token), 20).Success, "Local Undo failed.");
                Require((double)sheet.Range["B2"].Value2 == 7 && (string)sheet.Range["C5"].Value2 == "Old" &&
                    (string)sheet.Range["B3"].Formula == "=B2*2" && (bool)sheet.Range["A1"].Font.Italic &&
                    Convert.ToInt32(sheet.Range["A1"].Interior.Pattern) == -4142 &&
                    Convert.ToInt32(sheet.Range["A1"].HorizontalAlignment) == 1, "Undo changed neighboring content or formatting.");
            }
            Require(!RunQuickEdit(adapter, "In đậm hàng tiêu đề.", true, null).Completed,
                "A header was assumed outside an Excel Table.");
            dynamic table = sheet.ListObjects.Add(1, sheet.Range["A1:B2"], Type.Missing, 1);
            sheet.Range["A1:B2"].Font.Bold = false;
            sheet.Range["A2"].Select();
            var header = RunQuickEdit(adapter, "In đậm hàng tiêu đề.", true, null);
            Require(header.Completed && (bool)sheet.Range["A1:B1"].Font.Bold && !(bool)sheet.Range["A2:B2"].Font.Bold,
                "Table header formatting affected data rows.");
            var headerDetails = header.ActionsTaken.Single().Result.Details;
            var headerUndo = (string)headerDetails.GetType().GetProperty("snapshot").GetValue(headerDetails, null);
            Require(Await(((IExcelHostAdapter)adapter).RestoreSnapshotAsync(headerUndo), 20).Success &&
                !(bool)sheet.Range["A1:B1"].Font.Bold, "Undo failed for the table header.");

            var refused = RunQuickEdit(adapter, "Đổi B2 thành 42.", false, _ => Task.FromResult(false));
            Require(refused.Cancelled && (double)sheet.Range["B2"].Value2 == 7, "Manual refusal still wrote.");
            var approved = RunQuickEdit(adapter, "Đổi B2 thành 42.", false, request =>
            {
                Require(request.PreviewText.Contains("B2") && request.PreviewText.Contains("42"), "Confirmation omitted the range or value.");
                return Task.FromResult(true);
            });
            Require(approved.Completed && (double)sheet.Range["B2"].Value2 == 42, "Confirmed write did not execute.");
            Require(!RunQuickEdit(adapter, "Đổi B3 thành 15.", true, null).Completed &&
                (string)sheet.Range["B3"].Formula == "=B2*2", "The local path overwrote a formula.");
            var sta = StaThreadInvoker.CreatePersistent();
            other = excel.Workbooks.Add();
            book.Activate();
            sheet.Activate();
            var wrong = RunQuickEdit(adapter, "Đổi B2 thành 54.", false, _ =>
                sta.InvokeAsync(() => { other.Activate(); return true; }));
            Require(!wrong.Completed && (double)sheet.Range["B2"].Value2 == 42 &&
                other.ActiveSheet.Range["B2"].Value2 == null, "A workbook switch after preview bypassed the target check.");
            book.Activate();
            sheet.Activate();
            var stale = RunQuickEdit(adapter, "Đổi B2 thành 54.", false, _ =>
                sta.InvokeAsync(() => { sheet.Range["B2"].Value2 = 50; return true; }));
            Require(!stale.Completed && (double)sheet.Range["B2"].Value2 == 50, "A manual edit after preview was overwritten.");
            Console.WriteLine("PASS local Excel COM: five literal/style actions, real Table header, confirmations, scope, verification and Undo.");
        }
        finally
        {
            if (other != null) other.Close(false);
            book.Close(false);
        }
    }

    private static AgentRunResult RunQuickEdit(object adapter, string command, bool autoApply, Func<AgentConfirmationRequest, Task<bool>> confirm)
    {
        var host = (IAgentSelectionHost)adapter;
        var request = new AgentRunRequest
        {
            Host = "excel", UserGoal = command, ContextOptions = new AgentExecutionOptions
            {
                Host = "excel", ExcelAdapter = (IExcelHostAdapter)adapter, Selection = Await(host.CaptureAgentSelectionAsync(CancellationToken.None), 10),
                ReadActiveDocumentKey = host.GetAgentDocumentKeyAsync, AllowExcelAutoApply = autoApply, RequestUserConfirmation = confirm
            }
        };
        return Await(OfficeAgentLoop.RunAgentLoopAsync(request, (_, __) =>
            Task.FromException<AiChatResponse>(new InvalidOperationException("Explicit local action attempted a model call."))), 35);
    }

    private sealed class OfflineOnly : HttpMessageHandler
    {
        public int Calls;

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
        {
            Calls++;
            throw new InvalidOperationException("The fixture must work without an AI API.");
        }
    }

    private static async Task AttachNativeWebView(WebView2 web, WebViewBridgeDispatcher dispatcher, string ui, string scratch)
    {
        if (web.CoreWebView2 == null)
        {
            var env = await CoreWebView2Environment.CreateAsync(null, Path.Combine(scratch, "Browser"));
            await web.EnsureCoreWebView2Async(env);
        }
        var view = web.CoreWebView2;
        view.SetVirtualHostNameToFolderMapping("app.local", ui, CoreWebView2HostResourceAccessKind.Deny);
        view.NavigationStarting += (sender, args) => { if (!OfficePaneBoundary.IsInternalPage(args.Uri)) args.Cancel = true; };
        view.NewWindowRequested += (sender, args) => args.Handled = true;
        view.WebMessageReceived += async (sender, args) =>
        {
            if (!OfficePaneBoundary.IsInternalPage(args.Source)) return;
            var response = await dispatcher.DispatchPaneJsonAsync(args.WebMessageAsJson, "synthetic-edge-pane", evt =>
                web.BeginInvoke((Action)(() => view.PostWebMessageAsJson(JsonSerializer.Serialize(new {
                    type = "event", paneId = evt.PaneId, runId = evt.RunId, @event = evt.Event, data = evt.Data
                }, new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase })))), CancellationToken.None);
            view.PostWebMessageAsJson(response);
        };
        Console.WriteLine("Using the standalone WebView2 control with the Release dispatcher and Excel COM.");
        view.Navigate("https://app.local/taskpane.html?host=Excel");
    }

    private static void RunBrowserFirst(string ui, string scratch, bool reload, bool native)
    {
        using (var pane = native ? null : new TaskPaneHostControl { Dock = DockStyle.Fill })
        using (var form = new Form { Text = "Office Add-in Release fixture", ClientSize = new Size(430, 840), ShowInTaskbar = false })
        {
            var web = native ? new WebView2 { Dock = DockStyle.Fill } :
                (WebView2)typeof(TaskPaneHostControl).GetField("_webView", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pane);
            form.Controls.Add(native ? (Control)web : pane);
            Exception failure = null;
            form.Shown += async (sender, args) =>
            {
                dynamic excel = null;
                dynamic book = null;
                try
                {
                    var config = new SharedConfigService(Path.Combine(scratch, "Config"));
                    if (!reload) config.Save(new SharedConfigPatch { Provider = "google", ApiKey = "" });
                    using (var offline = new OfflineOnly())
                    using (var gateway = new AiGatewayClient(offline))
                    using (var startup = new WebViewBridgeDispatcher(config, gateway))
                    {
                        if (native)
                        {
                            var env = await CoreWebView2Environment.CreateAsync(null, Path.Combine(scratch, "Browser"));
                            var handle = web.Handle;
                            await web.EnsureCoreWebView2Async(env);
                        }
                        else
                        {
                            await pane.InitializeAsync(startup, "Excel", ui, "taskpane.html");
                            if (web.CoreWebView2 == null)
                            {
                                var fallback = (TextBox)typeof(TaskPaneHostControl).GetField("_errorTextBox", BindingFlags.NonPublic | BindingFlags.Instance)
                                    .GetValue(pane);
                                throw new InvalidOperationException(fallback.Text);
                            }
                        }
                        excel = StartExcel();
                        var adapter = ExcelAdapter(excel);
                        book = excel.Workbooks.Add();
                        book.SaveAs(Path.Combine(scratch, reload ? "ReloadFixture.xlsx" : "PhaseFixture.xlsx"), 51);
                        dynamic sheet = book.ActiveSheet;
                        sheet.Name = "Fixture";
                        sheet.Range["A1"].Value2 = "Item";
                        sheet.Range["A2"].Formula = "=1/0";
                        sheet.Range["A3"].Value2 = "keep";
                        sheet.Range["A1:A4"].Select();
                        using (var dispatcher = new WebViewBridgeDispatcher(config, gateway, (IOfficeHostContext)adapter, null,
                            (IExcelHostAdapter)adapter, null, null, null, null, null))
                        {
                            if (native) await AttachNativeWebView(web, dispatcher, ui, scratch);
                            else typeof(TaskPaneHostControl).GetField("_dispatcher", BindingFlags.NonPublic | BindingFlags.Instance)
                                .SetValue(pane, dispatcher);
                            await CheckWebView(form, web, (object)book, (object)sheet, ui, reload);
                        }
                        Require(offline.Calls == 0, "Excel presets invoked the AI API.");
                    }
                }
                catch (Exception error) { failure = error; }
                finally
                {
                    if (book != null) book.Close(false);
                    if (excel != null && excel.Workbooks.Count == 0) excel.Quit();
                    form.Close();
                }
            };
            Application.Run(form);
            if (failure != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(failure).Throw();
        }
    }

    private static async Task CheckWebView(Form form, WebView2 web, dynamic book, dynamic sheet, string ui, bool reload)
    {
        bool approve = false;
        var confirmations = new List<string>();
        web.CoreWebView2.Settings.AreDefaultScriptDialogsEnabled = false;
        web.CoreWebView2.ScriptDialogOpening += (sender, dialog) =>
        {
            confirmations.Add(dialog.Message);
            if (approve && dialog.Kind == CoreWebView2ScriptDialogKind.Confirm) dialog.Accept();
        };
        await WaitFor(web, "location.origin==='https://app.local' && !!document.getElementById('preset-new')?.onclick", "Release page and presets");
        await ConfirmAsset(web, ui, "taskpane.js");
        await ConfirmAsset(web, ui, "officePresets.js");
        await ConfirmAsset(web, ui, "taskpane.css");
        Console.WriteLine("WebView2 loaded and verified Release UI assets.");
        await Script(web, "document.querySelector('#office-presets summary').click()");
        await WaitFor(web, "document.querySelector('#preset-list').options.length>=4", "Excel presets load");

        if (reload)
        {
            await WaitFor(web, "!document.querySelector('#setting-optimize-tools').checked", "Saved optimizer preference after restart");
            await SelectPreset(web, "Fixture edited");
            await Click(web, "preset-edit");
            await WaitFor(web, "document.querySelector('#quality-address').value==='A1:A4' && document.querySelector('#quality-header').value==='1'",
                "Preset options restored after process restart");
            await Click(web, "preset-close");
            approve = true;
            await Click(web, "preset-delete");
            await WaitFor(web, "!Array.from(document.querySelector('#preset-list').options).some(x=>x.textContent==='Fixture edited')",
                "Preset delete");
            Require(confirmations.Count == 1, "Preset delete did not request confirmation.");
            Console.WriteLine("PASS WebView2 restart retained preset name and options. Delete passed after confirmation.");
            return;
        }

        await Click(web, "preset-new");
        await Script(web, "document.querySelector('#preset-name').value='Fixture preset';document.querySelector('#quality-scope').value='range';" +
            "document.querySelector('#quality-address').value='A1:A4';document.querySelector('#quality-header').value='1';");
        await Click(web, "preset-save");
        await SelectPreset(web, "Fixture preset");
        await Click(web, "preset-edit");
        await Script(web, "document.querySelector('#preset-name').value='Fixture edited'");
        await Click(web, "preset-save");
        await SelectPreset(web, "Fixture edited");
        Console.WriteLine("WebView2 created and edited a preset.");
        await Click(web, "preset-run");
        await WaitFor(web, "!document.querySelector('#quality-results').hidden && !!document.querySelector('#quality-results input[value=formula]')",
            "Run and read-only results");
        Require(sheet.Range["A2"].FormatConditions.Count == 0 && book.Worksheets.Count == 1, "Scan modified the workbook.");
        await Script(web, "document.querySelector('#quality-results input[value=formula]').click();" +
            "document.querySelector('#quality-results input[aria-label]').value='FixtureSummary';");
        await ClickResult(web, "Xem trước thay đổi");
        await WaitFor(web, "Array.from(document.querySelectorAll('#quality-results button')).some(x=>x.textContent==='Xem trước thay đổi'&&!x.disabled)",
            "Cancelled preview confirmation");
        Require(confirmations.Count == 1 && confirmations[0].Contains("PhaseFixture.xlsx") && confirmations[0].Contains("A1:A4") &&
            sheet.Range["A2"].FormatConditions.Count == 0 && book.Worksheets.Count == 1, "Cancel wrote data or failed to show the target.");
        approve = true;
        await ClickResult(web, "Xem trước thay đổi");
        await WaitFor(web, "Array.from(document.querySelectorAll('#quality-results button')).some(x=>x.textContent==='Hoàn tác lần áp dụng')",
            "Apply creates an Undo control");
        Require(sheet.Range["A2"].FormatConditions.Count == 1 && book.Worksheets["FixtureSummary"].ChartObjects().Count == 1,
            "Apply did not add the rule and summary chart.");
        await ClickResult(web, "Hoàn tác lần áp dụng");
        await WaitFor(web, "document.querySelector('#preset-status').textContent.includes('Đã hoàn tác')", "Undo");
        Require(sheet.Range["A2"].FormatConditions.Count == 0 && book.Worksheets.Count == 1, "Undo left a rule or report.");
        await RunLayoutChecks(form, web);
        sheet.Range["GS15001"].Value2 = "Synthetic scan boundary";
        await SelectPreset(web, "Quét lỗi công thức");
        await Script(web, "document.querySelector('#preset-run').click(); document.querySelector('#quality-cancel').click();");
        await WaitFor(web, "!document.querySelector('#preset-run').disabled && !document.querySelector('#quality-results').hidden && " +
            "Array.from(document.querySelectorAll('#quality-results button')).some(x=>x.textContent==='Xem trước thay đổi'&&x.disabled)",
            "Cancel running scan leaves a partial result and blocks Apply");
        await Script(web, "let setting=document.querySelector('#setting-optimize-tools'); setting.checked=false; document.querySelector('#btn-save-settings').click()");
        await WaitFor(web, "document.querySelector('#settings-status').textContent.includes('Đã lưu')", "Saved optimizer preference");
        Console.WriteLine("PASS WebView2 Release hashes, create/edit/run, preview and scan cancellation, apply/Undo on real Excel and light/dark layout.");
    }

    private static async Task ConfirmAsset(WebView2 web, string ui, string fileName)
    {
        string expected;
        using (var hash = SHA256.Create())
            expected = BitConverter.ToString(hash.ComputeHash(File.ReadAllBytes(Path.Combine(ui, fileName)))).Replace("-", "").ToLowerInvariant();
        await Script(web, "window.fixtureHash='';fetch(" + Quote(fileName) + ").then(x=>x.arrayBuffer()).then(x=>crypto.subtle.digest('SHA-256',x))" +
            ".then(x=>window.fixtureHash=Array.from(new Uint8Array(x),n=>n.toString(16).padStart(2,'0')).join(''))");
        await WaitFor(web, "window.fixtureHash===" + Quote(expected), "Release hash for " + fileName);
    }

    private static async Task RunLayoutChecks(Form form, WebView2 web)
    {
        const string fits = "(() => { const r=document.querySelector('#office-presets').getBoundingClientRect();" +
            "return [...document.querySelectorAll('#office-presets button:not([hidden])')].filter(b=>b.getClientRects().length)" +
            ".every(b=>b.getBoundingClientRect().right<=Math.min(r.right,innerWidth)+1) })()";
        const string chatFits = "(() => { const editor=document.querySelector('#input-chat').getBoundingClientRect();" +
            "const send=document.querySelector('#btn-send-chat').getBoundingClientRect();" +
            "const compact=innerWidth<=290; " +
            "return editor.width>=innerWidth-(compact?40:145)&&" +
            "(compact?send.top>=editor.bottom:send.top<editor.bottom)&&send.right<=innerWidth&&" +
            "[...document.querySelectorAll('.nav-tabs button')].every(b=>b.getBoundingClientRect().right<=innerWidth&&b.scrollWidth<=b.clientWidth+1) })()";
        foreach (var width in new[] { 400, 270, 185, 590 })
        {
            form.ClientSize = new Size(width, 740);
            await WaitFor(web, "Math.abs(innerWidth-" + width + ")<=1", "WebView width " + width);
            await WaitFor(web, "document.body.classList.contains('theme-dark') && " + chatFits + " && " + fits, "Dark pane at " + width + " px");
            await Click(web, "btn-theme");
            await WaitFor(web, "document.body.classList.contains('theme-light') && " + chatFits + " && " + fits, "Light pane at " + width + " px");
            await Click(web, "btn-theme");
            await WaitFor(web, "document.body.classList.contains('theme-dark')", "Restore dark theme at " + width + " px");
            Console.WriteLine("PASS WebView2 layout at " + width + " px (dark/light).");
        }

        form.ClientSize = new Size(185, 740);
        await WaitFor(web, "Math.abs(innerWidth-185)<=1", "Narrowed again after expansion");
        await Script(web, "document.querySelector('[data-tab=tab-settings]').click()");
        await WaitFor(web, "Array.from(document.querySelectorAll('#tab-settings .form-actions button')).every(b=>" +
            "b.getBoundingClientRect().right<=innerWidth&&b.scrollWidth<=b.clientWidth+1)", "Settings actions fit at 185 px");
        await Script(web, "document.querySelector('[data-tab=tab-teacher]').click()");
        await WaitFor(web, "Array.from(document.querySelectorAll('.teacher-toolbar button')).every(b=>" +
            "b.getBoundingClientRect().right<=innerWidth&&b.scrollWidth<=b.clientWidth+1) && " +
            "document.getElementById('teacher-frame').getBoundingClientRect().top>=document.querySelector('.teacher-toolbar').getBoundingClientRect().bottom",
            "Teacher toolbar and iframe fit at 185 px");
        await Script(web, "document.querySelector('[data-tab=tab-chat]').click()");
    }

    private static async Task SelectPreset(WebView2 web, string name)
    {
        await WaitFor(web, "Array.from(document.querySelector('#preset-list').options).some(x=>x.textContent===" + Quote(name) + ")", name);
        await Script(web, "document.querySelector('#preset-list').value=Array.from(document.querySelector('#preset-list').options)" +
            ".find(x=>x.textContent===" + Quote(name) + ").value");
    }

    private static string Quote(string text) { return JsonSerializer.Serialize(text); }

    private static Task Click(WebView2 web, string id) { return Script(web, "document.getElementById(" + Quote(id) + ").click()"); }

    private static async Task ClickResult(WebView2 web, string label)
    {
        await Script(web, "Array.from(document.querySelectorAll('#quality-results button')).find(x=>x.textContent===" + Quote(label) + ").click()");
    }

    private static async Task<string> Script(WebView2 web, string script)
    {
        var operation = web.ExecuteScriptAsync(script);
        if (await Task.WhenAny(operation, Task.Delay(TimeSpan.FromSeconds(10))) != operation)
            throw new TimeoutException("The WebView2 script did not return.");
        return await operation;
    }

    private static async Task WaitFor(WebView2 web, string predicate, string label)
    {
        var watch = Stopwatch.StartNew();
        while (watch.Elapsed.TotalSeconds < 20)
        {
            if (await Script(web, predicate) == "true") return;
            await Task.Delay(60);
        }
        throw new InvalidOperationException("WebView2 did not reach: " + label + ". UI status: " +
            await Script(web, "document.querySelector('#smart-template-status')?.textContent||document.querySelector('#preset-status')?.textContent"));
    }
}

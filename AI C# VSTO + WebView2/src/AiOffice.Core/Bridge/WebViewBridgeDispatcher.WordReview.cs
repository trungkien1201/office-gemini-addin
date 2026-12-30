using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using AiOffice.Core.Word;

namespace AiOffice.Core.Bridge
{
    public sealed partial class WebViewBridgeDispatcher
    {
        private sealed class WordReviewSession
        {
            public string Id { get; } = Guid.NewGuid().ToString("N");
            public DateTime Created { get; } = DateTime.UtcNow;
            public SemaphoreSlim Operation { get; } = new SemaphoreSlim(1, 1);
            public WordReviewSnapshot Snapshot { get; set; } = new WordReviewSnapshot();
            public List<WordReviewIssue> Issues { get; set; } = new List<WordReviewIssue>();
            public Dictionary<string, string> Cache { get; } = new Dictionary<string, string>(StringComparer.Ordinal);
            public string? Undo { get; set; }
            public bool InvalidateAfterWrite { get; set; }
        }

        private readonly ConcurrentDictionary<string, WordReviewSession> _wordReviewSessions =
            new ConcurrentDictionary<string, WordReviewSession>(StringComparer.Ordinal);

        private async Task<object?> RunWordReviewAsync(string action, JsonElement payload, CancellationToken ct)
        {
            var pane = _pane.Value ?? throw new InvalidOperationException("Mở pane trong Word để rà soát.");
            var host = _wordAdapter as IWordReviewHost ?? throw new InvalidOperationException("Rà soát văn bản chỉ hỗ trợ trong Word.");
            if (action == "word_review_scan") return await ScanWordReviewAsync(pane.Id, pane.RunId, host, payload, ct).ConfigureAwait(false);
            if (!_wordReviewSessions.TryGetValue(pane.Id, out var session) || session.Id != GetString(payload, "reviewId") ||
                session.Created < DateTime.UtcNow.AddMinutes(-30))
                throw new InvalidOperationException("Phiên rà soát đã hết. Hãy quét lại.");
            if (!await session.Operation.WaitAsync(0, ct).ConfigureAwait(false))
                throw new InvalidOperationException("Một thao tác rà soát đang chạy.");
            try
            {
                switch (action)
                {
                    case "word_review_page": return ReviewPage(session, payload);
                    case "word_review_go":
                        await host.NavigateWordReviewAsync(session.Snapshot.Key, ReviewIssues(session, payload).Single(), ct).ConfigureAwait(false);
                        return new { moved = true };
                    case "word_review_dismiss":
                        foreach (var issue in ReviewIssues(session, payload).Where(i => i.Status == "open")) issue.Status = "dismissed";
                        return ReviewPage(session, payload);
                    case "word_review_apply":
                    case "word_review_comment":
                        return await WriteWordReviewAsync(host, session, action, payload, ct).ConfigureAwait(false);
                    case "word_review_undo":
                    {
                        if (session.Undo == null || _wordAdapter is not IScopedWordWriteHost writer)
                            throw new InvalidOperationException("Không có nhóm hoàn tác rà soát.");
                        var result = await writer.RestoreWordWriteAsync(session.Undo, ct).ConfigureAwait(false);
                        if (result.Success) _wordReviewSessions.TryRemove(pane.Id, out _);
                        return new { result };
                    }
                    default: throw new ArgumentException("Thao tác rà soát không hợp lệ.");
                }
            }
            finally { session.Operation.Release(); }
        }

        private async Task<object> ScanWordReviewAsync(string pane, string runId, IWordReviewHost host,
            JsonElement payload, CancellationToken ct)
        {
            var options = Deserialize<WordReviewOptions>(payload) ?? throw new ArgumentException("Thiếu tùy chọn rà soát.");
            options.Validate();
            using var run = CancellationTokenSource.CreateLinkedTokenSource(ct);
            var key = (pane, runId);
            if (!_agentRuns.TryAdd(key, run)) throw new InvalidOperationException("Phiên rà soát đang chạy.");
            _wordReviewSessions.TryGetValue(pane, out var previous);
            var previousLocked = false;
            var watch = Stopwatch.StartNew();
            try
            {
                if (previous != null)
                {
                    previousLocked = await previous.Operation.WaitAsync(0, run.Token).ConfigureAwait(false);
                    if (!previousLocked) throw new InvalidOperationException("Một thao tác rà soát đang chạy.");
                }
                if (options.Mode == "smart" && !await AskWriteConfirmationAsync("office_write_confirm_request", "word-review-scan",
                    new AgentConfirmationRequest { Host = "word", ActionType = "word_review_scan", Title = "Dùng AI để rà soát?",
                        PreviewText = "Gửi các đoạn cần rà soát trong phạm vi đã chọn đến model hiện tại.",
                        Warning = "Kiểm tra nhanh và Kiểm tra chuyên sâu chạy cục bộ." }, run.Token).ConfigureAwait(false))
                    return new { cancelled = true };

                EmitEvent("word_review_progress", new { text = "Đang đọc phạm vi Word…" });
                var snapshot = await host.CaptureWordReviewAsync(options, run.Token).ConfigureAwait(false);
                var session = new WordReviewSession { Snapshot = snapshot };
                session.Issues = await Task.Run(() => WordReviewPlan.Scan(snapshot, options, run.Token), run.Token).ConfigureAwait(false);
                var requests = 0; var reused = 0; var skipped = 0; var errors = 0;
                string? providerWarning = null;
                int? inputTokens = 0, outputTokens = 0;
                if (options.Mode == "smart")
                {
                    var config = _configService.Load();
                    var model = config.Provider == "google" ? config.GoogleModel : config.RouterModel;
                    var plan = ReviewAiBatches(snapshot.Blocks, out skipped);
                    var canReuse = previous != null && previous.Created > DateTime.UtcNow.AddMinutes(-30) && previous.Snapshot.Key == snapshot.Key;
                    for (var index = 0; index < plan.Count; index++)
                    {
                        run.Token.ThrowIfCancellationRequested();
                        var batch = plan[index];
                        EmitEvent("word_review_progress", new { text = $"Đang rà soát nhóm {index + 1}/{plan.Count}…" });
                        // Use local IDs so a shifted group can reuse its result when the text is identical.
                        var text = WordReviewPlan.EncodeAiBlocks(batch);
                        var signature = AgentSelection.Fingerprint(config.Provider + "\n" + model + "\n" + config.RouterBaseUrl + "\n" + text);
                        string response;
                        try
                        {
                            if (canReuse && previous!.Cache.TryGetValue(signature, out var saved)) { response = saved; reused++; }
                            else
                            {
                                requests++;
                                using var timeout = CancellationTokenSource.CreateLinkedTokenSource(run.Token);
                                timeout.CancelAfter(TimeSpan.FromSeconds(60));
                                var reply = await _gatewayClient.ChatAsync(new AiChatRequest { Provider = config.Provider,
                                    ApiKey = config.ApiKey, RouterBaseUrl = config.RouterBaseUrl, Model = model, Prompt = text,
                                    SystemInstruction = WordReviewPlan.AiInstructions }, timeout.Token).ConfigureAwait(false);
                                response = reply.Text;
                                inputTokens += reply.InputTokens;
                                outputTokens += reply.OutputTokens;
                            }
                            var logical = batch.Select((block, offset) => new WordReviewBlock
                                { Id = offset + 1, Paragraph = block.Text, Length = block.Length }).ToList();
                            foreach (var issue in WordReviewPlan.DecodeAi(response, logical))
                            {
                                issue.Block = batch[issue.Block.Id - 1];
                                if (session.Issues.Count < 2000 && !session.Issues.Any(i => i.Block.Id == issue.Block.Id &&
                                    i.Start == issue.Start && i.Original == issue.Original && i.Replacement == issue.Replacement)) session.Issues.Add(issue);
                            }
                            session.Cache[signature] = response;
                        }
                        catch (JsonException) { errors++; }
                        catch (Exception error) when (error is AiGatewayException || error is OperationCanceledException && !run.IsCancellationRequested)
                        {
                            errors++;
                            skipped += plan.Skip(index).Sum(items => items.Count);
                            providerWarning = error is OperationCanceledException || error is AiGatewayException { StatusCode: 504 }
                                ? "AI quá thời gian phản hồi. Vẫn hiển thị kết quả kiểm tra cục bộ."
                                : "AI không khả dụng. Vẫn hiển thị kết quả kiểm tra cục bộ.";
                            break;
                        }
                    }
                }
                run.Token.ThrowIfCancellationRequested();
                foreach (var entry in _wordReviewSessions.Where(item => item.Value.Created < DateTime.UtcNow.AddMinutes(-30) && item.Value.Operation.CurrentCount > 0))
                    _wordReviewSessions.TryRemove(entry.Key, out _);
                if (previous == null && _wordReviewSessions.Count >= 8) throw new InvalidOperationException("Có quá nhiều pane rà soát đang mở.");
                var published = previous == null ? _wordReviewSessions.TryAdd(pane, session) : _wordReviewSessions.TryUpdate(pane, session, previous);
                if (!published) throw new InvalidOperationException("Phiên rà soát vừa thay đổi. Hãy quét lại.");
                return new { cancelled = false, page = ReviewPage(session, payload), blocks = snapshot.Blocks.Count,
                    requests, reused, skipped, errors, providerWarning, inputTokens, outputTokens, elapsedMs = watch.ElapsedMilliseconds };
            }
            catch (OperationCanceledException) when (run.IsCancellationRequested) { return new { cancelled = true }; }
            finally
            {
                if (previousLocked) previous!.Operation.Release();
                _agentRuns.TryRemove(key, out _);
            }
        }

        private static List<List<WordReviewBlock>> ReviewAiBatches(List<WordReviewBlock> blocks, out int skipped)
        {
            const int budget = 3600;
            var groups = new List<List<WordReviewBlock>>();
            var bytes = 0;
            skipped = 0;
            foreach (var block in blocks)
            {
                if (block.HasComplexContent || block.Length < 16 || !block.Text.Any(char.IsLetter)) continue;
                var cost = System.Text.Encoding.UTF8.GetByteCount(block.Text) + 48;
                if (cost > budget) { skipped++; continue; }
                if (groups.Count == 0 || cost + bytes > budget || groups[groups.Count - 1].Count >= 14)
                {
                    if (groups.Count >= 48) { skipped++; continue; }
                    groups.Add(new List<WordReviewBlock>());
                    bytes = 0;
                }
                groups[groups.Count - 1].Add(block);
                bytes += cost;
            }
            return groups;
        }

        private static WordReviewIssue[] ReviewIssues(WordReviewSession session, JsonElement payload)
        {
            var ids = payload.TryGetProperty("ids", out var raw) && raw.ValueKind == JsonValueKind.Array
                ? raw.EnumerateArray().Take(31).Select(value => value.ValueKind == JsonValueKind.String ? value.GetString() : null).ToArray()
                : new[] { GetString(payload, "issueId") };
            if (ids.Length == 0 || ids.Length > 30 || ids.Any(id => !Guid.TryParseExact(id, "N", out _)) || ids.Distinct().Count() != ids.Length)
                throw new ArgumentException("Danh sách đề xuất không hợp lệ.");
            var issues = session.Issues.Where(issue => ids.Contains(issue.Id)).ToArray();
            if (issues.Length != ids.Length) throw new InvalidOperationException("Đề xuất không thuộc phiên rà soát hiện tại.");
            return issues;
        }

        private static object ReviewPage(WordReviewSession session, JsonElement payload)
        {
            var status = GetString(payload, "status");
            var kind = GetString(payload, "kind");
            var matching = session.Issues.Where(i => (string.IsNullOrEmpty(status) || i.Status == status) &&
                (string.IsNullOrEmpty(kind) || i.Kind == kind)).ToArray();
            var offset = Math.Min(Math.Max(0, GetInt(payload, "offset") ?? 0), Math.Max(0, matching.Length - 1));
            return new { reviewId = session.Id, document = session.Snapshot.Document, total = session.Issues.Count, filtered = matching.Length,
                undo = session.Undo != null, mustRescan = session.InvalidateAfterWrite, offset,
                kinds = session.Issues.Select(i => i.Kind).Distinct().OrderBy(value => value).ToArray(),
                items = matching.Skip(offset).Take(20).Select(i => new { i.Id, i.Kind, i.Severity, i.Original,
                    i.Replacement, i.Reason, i.Status, i.Commented, i.CanApply, location = i.Block.Location }).ToArray() };
        }

        private async Task<object> WriteWordReviewAsync(IWordReviewHost host, WordReviewSession session,
            string action, JsonElement payload, CancellationToken ct)
        {
            if (session.InvalidateAfterWrite) throw new InvalidOperationException("Tài liệu có nhóm ghi chưa hoàn tất. Hãy kiểm tra trong Word hoặc hoàn tác rồi quét lại.");
            var issues = ReviewIssues(session, payload);
            var commentOnly = action == "word_review_comment";
            if (issues.Any(issue => issue.Status != "open" || commentOnly && issue.Commented))
                throw new InvalidOperationException("Mục đã xử lý. Chọn đề xuất còn mở.");
            var withComment = commentOnly || GetBool(payload, "withComment") == true;
            var result = await host.ApplyWordReviewAsync(session.Snapshot.Key, issues, commentOnly, withComment,
                request => AskWriteConfirmationAsync("office_write_confirm_request", "word-review-apply", request, ct), ct).ConfigureAwait(false);
            if (result.Success)
                foreach (var issue in issues)
                {
                    if (!commentOnly) issue.Status = "applied";
                    if (withComment) issue.Commented = true;
                }
            if (result.PartialWrite) session.InvalidateAfterWrite = true;
            if (result.WordUndoId != null) session.Undo = result.WordUndoId;
            return new { result, page = ReviewPage(session, payload) };
        }
    }
}

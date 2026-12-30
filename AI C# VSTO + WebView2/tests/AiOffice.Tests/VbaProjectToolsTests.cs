using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Bridge;
using AiOffice.Core.Config;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using Xunit;

namespace AiOffice.Tests
{
    public sealed class VbaProjectToolsTests
    {
        private sealed class FakeVbaHostAdapter : IVbaHostAdapter
        {
            public bool SimulateTrustDenied { get; set; }
            public bool SimulateLocked { get; set; }
            public int WriteCallCount { get; private set; }
            public Dictionary<string, (string ComponentType, string Code)> Modules { get; } =
                new Dictionary<string, (string, string)>(StringComparer.OrdinalIgnoreCase)
                {
                    ["Module1"] = ("StandardModule", "Sub TinhTong()\n    MsgBox \"Chua sua\"\nEnd Sub"),
                    ["Sheet1"] = ("Document", "Private Sub Worksheet_Change(ByVal Target As Range)\nEnd Sub")
                };

            public Task<VbaProjectScanResult> ListVbaModulesAsync(bool includeCode = false, CancellationToken ct = default)
            {
                if (SimulateTrustDenied)
                {
                    return Task.FromResult(new VbaProjectScanResult
                    {
                        Success = false,
                        Host = "Excel",
                        TrustAccessRequired = true,
                        ErrorType = "TRUST_ACCESS_REQUIRED",
                        Error = "Office đang chặn quyền đọc/ghi dự án VBA.",
                        Recommendation = "Vào File -> Options -> Trust Center -> Macro Settings -> tick 'Trust access to the VBA project object model'."
                    });
                }

                if (SimulateLocked)
                {
                    return Task.FromResult(new VbaProjectScanResult
                    {
                        Success = false,
                        Host = "Excel",
                        IsLocked = true,
                        ErrorType = "VBA_PROJECT_LOCKED",
                        Error = "Dự án VBA đang được khóa bảo vệ bằng mật khẩu."
                    });
                }

                var list = Modules.Select(kv => new VbaModuleInfo
                {
                    Name = kv.Key,
                    ComponentType = kv.Value.ComponentType,
                    LineCount = string.IsNullOrEmpty(kv.Value.Code) ? 0 : kv.Value.Code.Split('\n').Length,
                    Procedures = kv.Value.Code.Split('\n')
                        .Where(l => l.TrimStart().StartsWith("Sub ", StringComparison.OrdinalIgnoreCase) ||
                                    l.TrimStart().StartsWith("Private Sub ", StringComparison.OrdinalIgnoreCase))
                        .Select(l => l.Split('(')[0].Split(' ').Last())
                        .ToList(),
                    Code = includeCode ? kv.Value.Code : null
                }).ToList();

                return Task.FromResult(new VbaProjectScanResult
                {
                    Success = true,
                    Host = "Excel",
                    ProjectName = "VBAProject",
                    Modules = list
                });
            }

            public Task<VbaModuleReadResult> ReadVbaModuleAsync(string moduleName, int? startLine = null, int? endLine = null, CancellationToken ct = default)
            {
                if (!Modules.TryGetValue(moduleName, out var entry))
                {
                    return Task.FromResult(new VbaModuleReadResult
                    {
                        Success = false,
                        Host = "Excel",
                        ModuleName = moduleName,
                        ErrorType = "MODULE_NOT_FOUND",
                        Error = $"Không tìm thấy module '{moduleName}'."
                    });
                }

                var lines = entry.Code.Split('\n');
                var s = Math.Max(1, startLine ?? 1);
                var e = Math.Min(lines.Length, endLine ?? lines.Length);
                var sliced = e >= s ? string.Join("\n", lines.Skip(s - 1).Take(e - s + 1)) : string.Empty;

                return Task.FromResult(new VbaModuleReadResult
                {
                    Success = true,
                    Host = "Excel",
                    ModuleName = moduleName,
                    ComponentType = entry.ComponentType,
                    LineCount = lines.Length,
                    StartLine = s,
                    EndLine = e,
                    Code = sliced
                });
            }

            public Task<HostActionResult> WriteVbaModuleAsync(VbaWriteRequest request, CancellationToken ct = default)
            {
                WriteCallCount++;
                var existed = Modules.TryGetValue(request.ModuleName, out var prev);
                if (!existed && !request.CreateIfMissing && !string.Equals(request.Mode, "create", StringComparison.OrdinalIgnoreCase))
                {
                    return Task.FromResult(new HostActionResult
                    {
                        Success = false,
                        Host = "Excel",
                        Action = "write_vba_module",
                        Error = $"Không tìm thấy module '{request.ModuleName}'."
                    });
                }

                var compType = existed ? prev.ComponentType : "StandardModule";
                var prevCode = existed ? prev.Code : string.Empty;
                Modules[request.ModuleName] = (compType, request.Code ?? string.Empty);

                var snapshot = new VbaBackupSnapshot
                {
                    ModuleName = request.ModuleName,
                    ComponentType = compType,
                    PreviousCode = prevCode,
                    ExistedBefore = existed,
                    NewLineCount = (request.Code ?? string.Empty).Split('\n').Length,
                    TimestampUtc = DateTime.UtcNow.ToString("O")
                };

                return Task.FromResult(new HostActionResult
                {
                    Success = true,
                    Host = "Excel",
                    Action = "write_vba_module",
                    Message = $"Đã cập nhật module '{request.ModuleName}'.",
                    Details = snapshot
                });
            }

            public Task<HostActionResult> RestoreVbaSnapshotAsync(VbaBackupSnapshot snapshot, CancellationToken ct = default)
            {
                if (!snapshot.ExistedBefore)
                {
                    Modules.Remove(snapshot.ModuleName);
                }
                else
                {
                    Modules[snapshot.ModuleName] = (snapshot.ComponentType, snapshot.PreviousCode);
                }

                return Task.FromResult(new HostActionResult
                {
                    Success = true,
                    Host = "Excel",
                    Action = "vba_restore_snapshot",
                    Message = $"Đã khôi phục code gốc của '{snapshot.ModuleName}'."
                });
            }
        }

        [Fact]
        public void OpenAiToolDeclarations_IncludeAllThreeVbaTools()
        {
            var decls = OfficeAgentTools.GetOpenAiToolsDeclaration();
            var names = decls.Select(d => d.Function.Name).ToList();
            Assert.Contains("list_vba_modules", names);
            Assert.Contains("read_vba_module", names);
            Assert.Contains("write_vba_module", names);
        }

        [Fact]
        public async Task ListAndReadVbaModules_HandleTrustAccessAndLockedProjectCleanly()
        {
            var vba = new FakeVbaHostAdapter();
            var opts = new AgentExecutionOptions { Host = "excel", VbaAdapter = vba };

            using var listArgs = JsonDocument.Parse(@"{""host"":""excel"",""includeCode"":false}");
            var listRes = await OfficeAgentTools.ExecuteToolAsync("list_vba_modules", listArgs.RootElement, opts);
            Assert.True(listRes.Success);
            Assert.Contains("Module1", listRes.Message);
            Assert.Contains("TinhTong", listRes.Message);

            using var readArgs = JsonDocument.Parse(@"{""host"":""excel"",""moduleName"":""Module1"",""startLine"":1,""endLine"":2}");
            var readRes = await OfficeAgentTools.ExecuteToolAsync("read_vba_module", readArgs.RootElement, opts);
            Assert.True(readRes.Success);
            Assert.Contains("Sub TinhTong()", readRes.Message);
            Assert.DoesNotContain("End Sub", readRes.Message);

            vba.SimulateTrustDenied = true;
            var trustErr = await OfficeAgentTools.ExecuteToolAsync("list_vba_modules", listArgs.RootElement, opts);
            Assert.False(trustErr.Success);
            Assert.Equal("TRUST_ACCESS_REQUIRED", trustErr.ErrorType);
            Assert.Contains("Trust access", trustErr.Recommendation);

            vba.SimulateTrustDenied = false;
            vba.SimulateLocked = true;
            var lockErr = await OfficeAgentTools.ExecuteToolAsync("list_vba_modules", listArgs.RootElement, opts);
            Assert.False(lockErr.Success);
            Assert.Equal("VBA_PROJECT_LOCKED", lockErr.ErrorType);
        }

        [Fact]
        public async Task WriteVbaModule_RequiresConfirmationEvenWhenConfirmedFlagTrue_AndSupportsBackupRestore()
        {
            var vba = new FakeVbaHostAdapter();
            var confirmPromptSeen = false;
            var approveWrite = false;

            var opts = new AgentExecutionOptions
            {
                Host = "excel",
                Confirmed = true, // Simulate UI passing confirmed=true globally; RequestUserConfirmation must still gate VBA writes!
                VbaAdapter = vba,
                RequestUserConfirmation = req =>
                {
                    confirmPromptSeen = true;
                    Assert.Equal("write_vba_module", req.ActionType);
                    Assert.Contains("Module1", req.Title);
                    Assert.Contains("MsgBox \"Da sua xong\"", req.PreviewText);
                    return Task.FromResult(approveWrite);
                }
            };

            using var writeArgs = JsonDocument.Parse(@"{""host"":""excel"",""moduleName"":""Module1"",""mode"":""replace"",""code"":""Sub TinhTong()\n    MsgBox \""Da sua xong\""\nEnd Sub"",""description"":""Sửa thông báo TinhTong""}");

            // 1. User rejects confirmation -> Cancelled, zero writes to VBProject
            var cancelledRes = await OfficeAgentTools.ExecuteToolAsync("write_vba_module", writeArgs.RootElement, opts);
            Assert.True(confirmPromptSeen);
            Assert.False(cancelledRes.Success);
            Assert.True(cancelledRes.Cancelled);
            Assert.Equal(0, vba.WriteCallCount);
            Assert.Contains("Chua sua", vba.Modules["Module1"].Code);

            // 2. User approves -> writes code AND returns VbaBackupSnapshot for undo
            approveWrite = true;
            var okRes = await OfficeAgentTools.ExecuteToolAsync("write_vba_module", writeArgs.RootElement, opts);
            Assert.True(okRes.Success);
            Assert.Equal(1, vba.WriteCallCount);
            Assert.Contains("Da sua xong", vba.Modules["Module1"].Code);

            var snap = Assert.IsType<VbaBackupSnapshot>(okRes.Details);
            Assert.Equal("Module1", snap.ModuleName);
            Assert.True(snap.ExistedBefore);
            Assert.Contains("Chua sua", snap.PreviousCode);

            // 3. Undo via RestoreVbaSnapshotAsync restores original code cleanly
            var restoreRes = await vba.RestoreVbaSnapshotAsync(snap);
            Assert.True(restoreRes.Success);
            Assert.Contains("Chua sua", vba.Modules["Module1"].Code);
        }

        [Fact]
        public async Task OfficeAgentLoop_InspectsAndFixesVbaModuleEndToEnd()
        {
            var vba = new FakeVbaHostAdapter();
            var turnSeq = 0;

            var req = new AgentRunRequest
            {
                UserGoal = "Xem và sửa lỗi thông báo trong Module1 giúp tôi",
                Host = "excel",
                EnableDualAgentAudit = false,
                ContextOptions = new AgentExecutionOptions
                {
                    Host = "excel",
                    VbaAdapter = vba,
                    RequestUserConfirmation = _ => Task.FromResult(true)
                }
            };

            var result = await OfficeAgentLoop.RunAgentLoopAsync(req, (msgs, tools) =>
            {
                turnSeq++;
                return Task.FromResult(turnSeq switch
                {
                    1 => new AiChatResponse
                    {
                        ToolCalls = new List<AiToolCall>
                        {
                            new AiToolCall { Id = "c1", Function = new AiToolFunctionCall { Name = "list_vba_modules", Arguments = @"{""host"":""excel""}" } }
                        }
                    },
                    2 => new AiChatResponse
                    {
                        ToolCalls = new List<AiToolCall>
                        {
                            new AiToolCall { Id = "c2", Function = new AiToolFunctionCall { Name = "read_vba_module", Arguments = @"{""host"":""excel"",""moduleName"":""Module1""}" } }
                        }
                    },
                    3 => new AiChatResponse
                    {
                        ToolCalls = new List<AiToolCall>
                        {
                            new AiToolCall
                            {
                                Id = "c3",
                                Function = new AiToolFunctionCall
                                {
                                    Name = "write_vba_module",
                                    Arguments = @"{""host"":""excel"",""moduleName"":""Module1"",""mode"":""replace"",""code"":""Sub TinhTong()\n    MsgBox \""Fixed!\""\nEnd Sub""}"
                                }
                            }
                        }
                    },
                    _ => new AiChatResponse { Text = "Đã đọc Module1 và sửa Sub TinhTong theo xác nhận của bạn." }
                });
            });

            Assert.True(result.Success);
            Assert.Equal(3, result.ActionsTaken.Count);
            Assert.Contains("Fixed!", vba.Modules["Module1"].Code);
        }

        [Fact]
        public async Task WebViewBridgeDispatcher_RoutesVbaActionsAndInteractiveConfirmations()
        {
            var vba = new FakeVbaHostAdapter();
            var tempDir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "aioffice_vba_bridge_" + Guid.NewGuid().ToString("N"));
            using var gateway = new AiGatewayClient();
            WebViewBridgeDispatcher? dispatcher = null;
            dispatcher = new WebViewBridgeDispatcher(
                new SharedConfigService(tempDir),
                gateway,
                vbaAdapter: vba,
                eventPublisher: (evName, payload) =>
                {
                    if (evName == "agent_confirm_request")
                    {
                        var json = JsonSerializer.Serialize(payload);
                        using var doc = JsonDocument.Parse(json);
                        var id = doc.RootElement.GetProperty("id").GetString()!;
                        _ = Task.Run(async () =>
                        {
                            await dispatcher!.DispatchJsonAsync(JsonSerializer.Serialize(new
                            {
                                id = "confirm-reply",
                                action = "resolve_agent_confirmation",
                                payload = new { id, approved = true }
                            }));
                        });
                    }
                });

            try
            {
                var listJson = await dispatcher.DispatchJsonAsync(@"{""id"":""v1"",""action"":""vba_list_modules"",""payload"":{""includeCode"":true}}");
                using (var listDoc = JsonDocument.Parse(listJson))
                {
                    Assert.True(listDoc.RootElement.GetProperty("ok").GetBoolean());
                    Assert.True(listDoc.RootElement.GetProperty("data").GetProperty("success").GetBoolean());
                }

                var readJson = await dispatcher.DispatchJsonAsync(@"{""id"":""v2"",""action"":""vba_read_module"",""payload"":{""moduleName"":""Module1""}}");
                using (var readDoc = JsonDocument.Parse(readJson))
                {
                    Assert.True(readDoc.RootElement.GetProperty("ok").GetBoolean());
                    Assert.Contains("Chua sua", readDoc.RootElement.GetProperty("data").GetProperty("code").GetString());
                }

                var writeJson = await dispatcher.DispatchJsonAsync(@"{""id"":""v3"",""action"":""vba_write_module"",""payload"":{""moduleName"":""Module1"",""mode"":""replace"",""code"":""Sub BridgeUpdated()\nEnd Sub""}}");
                using var writeDoc = JsonDocument.Parse(writeJson);
                Assert.True(writeDoc.RootElement.GetProperty("ok").GetBoolean());
                var snapEl = writeDoc.RootElement.GetProperty("data").GetProperty("details");
                Assert.True(snapEl.TryGetProperty("undoId", out _));
                Assert.False(snapEl.TryGetProperty("previousCode", out _));
                Assert.DoesNotContain("Chua sua", writeJson);
                Assert.Contains("BridgeUpdated", vba.Modules["Module1"].Code);

                var restoreJson = await dispatcher.DispatchJsonAsync(JsonSerializer.Serialize(new
                {
                    id = "v4",
                    action = "vba_restore_snapshot",
                    payload = snapEl
                }));
                using var restoreDoc = JsonDocument.Parse(restoreJson);
                Assert.True(restoreDoc.RootElement.GetProperty("ok").GetBoolean());
                Assert.Contains("Chua sua", vba.Modules["Module1"].Code);
            }
            finally
            {
                dispatcher.Dispose();
                try { if (System.IO.Directory.Exists(tempDir)) System.IO.Directory.Delete(tempDir, true); } catch { }
            }
        }

        [Theory]
        [InlineData("sửa các shapes cho tôi")]
        [InlineData("chèn ký tự unicode và format superscript")]
        public async Task WriteVbaModule_BlocksWhenUserGoalDoesNotRequestVba_AndAllowsWhenRequested(string nonVbaGoal)
        {
            var vba = new FakeVbaHostAdapter();
            using var writeArgs = JsonDocument.Parse(
                @"{""host"":""word"",""moduleName"":""Module1"",""mode"":""replace"",""code"":""Sub EditShapes()\nEnd Sub""}");

            // 1. UserGoal does not request VBA -> blocked with VBA_NOT_REQUESTED & SelfCorrectionNeeded = true
            var blockedOpts = new AgentExecutionOptions
            {
                Host = "word",
                UserGoal = nonVbaGoal,
                Confirmed = true,
                VbaAdapter = vba
            };
            var blockedRes = await OfficeAgentTools.ExecuteToolAsync("write_vba_module", writeArgs.RootElement, blockedOpts);
            Assert.False(blockedRes.Success);
            Assert.True(blockedRes.SelfCorrectionNeeded);
            Assert.Equal("VBA_NOT_REQUESTED", blockedRes.ErrorType);
            Assert.Equal(0, vba.WriteCallCount);

            // 2. UserGoal explicitly requests VBA macro -> allowed
            var allowedOpts = new AgentExecutionOptions
            {
                Host = "word",
                UserGoal = "viết macro VBA để tự động đánh số trang",
                Confirmed = true,
                VbaAdapter = vba
            };
            var allowedRes = await OfficeAgentTools.ExecuteToolAsync("write_vba_module", writeArgs.RootElement, allowedOpts);
            Assert.True(allowedRes.Success);
            Assert.Equal(1, vba.WriteCallCount);
        }
    }
}

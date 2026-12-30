using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Host;
using Microsoft.Win32.SafeHandles;

namespace AiOffice.VstoCommon
{
    public sealed class OpenOfficeDocumentPipe : IOpenOfficeDocuments, IDisposable
    {
        private const int Version = 1;
        private const int MaxBytes = 1024 * 1024;
        private readonly string _app;
        private readonly Func<CancellationToken, Task<IReadOnlyList<OpenOfficeDocument>>> _list;
        private readonly Func<OpenOfficeReadRequest, CancellationToken, Task<HostActionResult>> _read;
        private readonly SecurityIdentifier _sid;
        private readonly int _session;
        private readonly int _pid;
        private readonly string _name;
        private readonly CancellationTokenSource _stop = new CancellationTokenSource();

        public sealed class Request
        {
            public int Version { get; set; }
            public OpenOfficeReadRequest? Read { get; set; }
        }

        public sealed class Response
        {
            public int Version { get; set; } = OpenOfficeDocumentPipe.Version;
            public List<OpenOfficeDocument>? Documents { get; set; }
            public HostActionResult? Result { get; set; }
        }

        public OpenOfficeDocumentPipe(string app,
            Func<CancellationToken, Task<IReadOnlyList<OpenOfficeDocument>>> list,
            Func<OpenOfficeReadRequest, CancellationToken, Task<HostActionResult>> read)
        {
            _app = app;
            _list = list;
            _read = read;
            using (var identity = WindowsIdentity.GetCurrent())
                _sid = identity.User ?? throw new InvalidOperationException("Không lấy được tài khoản Windows.");
            using (var process = Process.GetCurrentProcess())
            {
                _session = process.SessionId;
                _pid = process.Id;
                _name = NameFor(process);
            }
            _ = Task.Run(() => ListenAsync(_stop.Token));
        }

        private string NameFor(Process process) =>
            $"AiOffice.OpenDocuments.{_sid.Value}.{_session}.{process.Id}.{process.StartTime.ToUniversalTime().Ticks}";

        public async Task<IReadOnlyList<OpenOfficeDocument>> ListAsync(string app, CancellationToken ct)
        {
            var processName = ProcessName(app);
            var tasks = Process.GetProcessesByName(processName).Select(async process =>
            {
                using (process)
                {
                    try
                    {
                        if (process.SessionId != _session) return new List<OpenOfficeDocument>();
                        var response = await SendAsync(process, new Request { Version = Version }, ct).ConfigureAwait(false);
                        return response.Documents?.Where(document => document.ProcessId == process.Id && document.App == app).ToList()
                            ?? new List<OpenOfficeDocument>();
                    }
                    catch (Exception) when (!ct.IsCancellationRequested) { return new List<OpenOfficeDocument>(); }
                }
            });
            return (await Task.WhenAll(tasks).ConfigureAwait(false)).SelectMany(documents => documents).ToArray();
        }

        public async Task<HostActionResult> ReadAsync(OpenOfficeDocument document, OpenOfficeReadRequest request, CancellationToken ct)
        {
            try
            {
                using var process = Process.GetProcessById(document.ProcessId);
                if (process.SessionId != _session || !string.Equals(process.ProcessName, ProcessName(document.App), StringComparison.OrdinalIgnoreCase))
                    return Failure("Phiên Office nguồn đã thay đổi.");
                var response = await SendAsync(process, new Request { Version = Version, Read = request }, ct).ConfigureAwait(false);
                return response.Result ?? Failure("Add-in nguồn không trả kết quả đọc.");
            }
            catch (Exception) when (!ct.IsCancellationRequested)
            {
                return Failure("Không kết nối được add-in nguồn. Kiểm tra file còn mở và hai ứng dụng dùng cùng bản add-in.");
            }
        }

        private async Task<Response> SendAsync(Process process, Request request, CancellationToken ct)
        {
            using var pipe = new NamedPipeClientStream(".", NameFor(process), PipeDirection.InOut,
                PipeOptions.Asynchronous, TokenImpersonationLevel.Identification);
            using var deadline = CancellationTokenSource.CreateLinkedTokenSource(ct);
            deadline.CancelAfter(TimeSpan.FromSeconds(8));
            // The .NET Framework pipe stream does not reliably cancel an in-flight read.
            using var abort = deadline.Token.Register(pipe.Dispose);
            await pipe.ConnectAsync(400, deadline.Token).ConfigureAwait(false);
            if (!GetNamedPipeServerProcessId(pipe.SafePipeHandle, out var serverPid) || serverPid != (uint)process.Id)
                throw new IOException("Office pipe server identity mismatch.");
            await WriteAsync(pipe, request, deadline.Token).ConfigureAwait(false);
            var response = await ReadMessageAsync<Response>(pipe, deadline.Token).ConfigureAwait(false);
            if (response.Version != Version) throw new IOException("Office pipe protocol version mismatch.");
            return response;
        }

        private async Task ListenAsync(CancellationToken ct)
        {
            var security = new PipeSecurity();
            security.SetAccessRuleProtection(true, false);
            security.AddAccessRule(new PipeAccessRule(_sid, PipeAccessRights.FullControl, AccessControlType.Allow));
            while (!ct.IsCancellationRequested)
            {
                try
                {
                    using var pipe = new NamedPipeServerStream(_name, PipeDirection.InOut, 1,
                        PipeTransmissionMode.Byte, PipeOptions.Asynchronous, 0, 0, security);
                    using var stop = ct.Register(pipe.Dispose);
                    await pipe.WaitForConnectionAsync(ct).ConfigureAwait(false);
                    using var deadline = CancellationTokenSource.CreateLinkedTokenSource(ct);
                    deadline.CancelAfter(TimeSpan.FromSeconds(7));
                    using var abort = deadline.Token.Register(pipe.Dispose);
                    var request = await ReadMessageAsync<Request>(pipe, deadline.Token).ConfigureAwait(false);
                    var response = await HandleAsync(request, deadline.Token).ConfigureAwait(false);
                    await WriteAsync(pipe, response, deadline.Token).ConfigureAwait(false);
                }
                catch (Exception)
                {
                    if (ct.IsCancellationRequested) return;
                    try { await Task.Delay(100, ct).ConfigureAwait(false); }
                    catch (OperationCanceledException) { return; }
                }
            }
        }

        private async Task<Response> HandleAsync(Request request, CancellationToken ct)
        {
            if (request.Version != Version) return new Response { Result = Failure("Phiên bản kết nối Office không tương thích.") };
            try
            {
                if (request.Read != null)
                    return new Response { Result = await _read(request.Read, ct).ConfigureAwait(false) };
                var documents = await _list(ct).ConfigureAwait(false);
                return new Response
                {
                    Documents = documents.Select(document => new OpenOfficeDocument
                    {
                        Id = document.Id, Name = document.Name, Folder = document.Folder, App = _app, ProcessId = _pid
                    }).ToList()
                };
            }
            catch (Exception) when (!ct.IsCancellationRequested)
            {
                return new Response { Result = Failure("Không đọc được file nguồn. Kiểm tra file và phạm vi cần đọc.") };
            }
        }

        private static async Task WriteAsync<T>(Stream pipe, T message, CancellationToken ct)
        {
            var bytes = JsonSerializer.SerializeToUtf8Bytes(message);
            if (bytes.Length > MaxBytes)
            {
                if (message is Response)
                    bytes = JsonSerializer.SerializeToUtf8Bytes(new Response { Result = Failure("Phần đọc quá lớn. Hãy đọc ít ô hoặc đoạn hơn.") });
                else throw new IOException("Office pipe request is too large.");
            }
            await pipe.WriteAsync(BitConverter.GetBytes(bytes.Length), 0, sizeof(int), ct).ConfigureAwait(false);
            await pipe.WriteAsync(bytes, 0, bytes.Length, ct).ConfigureAwait(false);
        }

        private static async Task<T> ReadMessageAsync<T>(Stream pipe, CancellationToken ct) where T : class
        {
            var header = new byte[sizeof(int)];
            await ReadExactlyAsync(pipe, header, ct).ConfigureAwait(false);
            var size = BitConverter.ToInt32(header, 0);
            if (size <= 0 || size > MaxBytes) throw new IOException("Invalid Office pipe message length.");
            var bytes = new byte[size];
            await ReadExactlyAsync(pipe, bytes, ct).ConfigureAwait(false);
            return JsonSerializer.Deserialize<T>(bytes) ?? throw new IOException("Missing Office pipe message.");
        }

        private static async Task ReadExactlyAsync(Stream pipe, byte[] buffer, CancellationToken ct)
        {
            var offset = 0;
            while (offset < buffer.Length)
            {
                var count = await pipe.ReadAsync(buffer, offset, buffer.Length - offset, ct).ConfigureAwait(false);
                if (count == 0) throw new EndOfStreamException();
                offset += count;
            }
        }

        private static HostActionResult Failure(string error) => new HostActionResult { Error = error };
        private static string ProcessName(string app) => app == "excel" ? "EXCEL" : app == "word" ? "WINWORD" :
            throw new ArgumentException("Ứng dụng nguồn phải là Excel hoặc Word.");

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GetNamedPipeServerProcessId(SafePipeHandle pipe, out uint serverProcessId);

        public void Dispose() => _stop.Cancel();
    }
}

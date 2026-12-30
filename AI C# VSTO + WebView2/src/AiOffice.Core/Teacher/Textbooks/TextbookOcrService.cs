using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Gateway;

namespace AiOffice.Core.Teacher.Textbooks
{
    /// <summary>
    /// Abstraction for optical character recognition on sparse or scanned textbook pages.
    /// </summary>
    public interface IOcrProvider
    {
        string Name { get; }
        bool IsAvailable();
        Task<OcrResult> RecognizeAsync(OcrInput input, OcrOptions? options = null, CancellationToken cancellationToken = default);
    }

    /// <summary>
    /// Production OCR provider powered by Gemini Vision / 9router via AiGatewayClient.
    /// </summary>
    public sealed class GeminiVisionOcrProvider : IOcrProvider
    {
        private const string SystemInstruction =
            "Bạn là hệ thống nhận diện quang học (OCR) chuyên biệt cho Sách giáo khoa Việt Nam (GDPT 2018).\n" +
            "Quy tắc bắt buộc:\n" +
            "1. Chép lại chính xác toàn bộ văn bản nhìn thấy trong trang sách (transcribe visible textbook text only).\n" +
            "2. Tuyệt đối KHÔNG tóm tắt.\n" +
            "3. Tuyệt đối KHÔNG suy diễn hoặc bổ sung thêm nội dung không có trong ảnh.\n" +
            "4. Giữ nguyên định dạng đoạn văn, dấu câu, các đề mục và bài tập theo thứ tự đọc từ trên xuống dưới, từ trái sang phải.\n" +
            "5. Nếu trang sách chỉ có tranh ảnh thuần túy không có chữ, chỉ trả về văn bản rỗng.";

        private const string UserPrompt = "Hãy đọc và chép lại toàn bộ chữ có trong hình ảnh trang sách giáo khoa này:";

        private readonly AiGatewayClient? _aiClient;
        private readonly string _provider;
        private readonly string? _apiKey;
        private readonly string? _model;
        private readonly string? _routerBaseUrl;
        private readonly bool? _explicitAvailability;

        public string Name => "GeminiVisionOcr";

        public GeminiVisionOcrProvider(
            AiGatewayClient? aiClient = null,
            string provider = "9router",
            string? apiKey = null,
            string? model = null,
            string? routerBaseUrl = null,
            bool? isAvailable = null)
        {
            _aiClient = aiClient;
            _provider = string.IsNullOrWhiteSpace(provider) ? "9router" : provider.Trim();
            _apiKey = apiKey;
            _model = model;
            _routerBaseUrl = routerBaseUrl;
            _explicitAvailability = isAvailable;
        }

        public bool IsAvailable()
        {
            if (_explicitAvailability.HasValue) return _explicitAvailability.Value;
            if (!string.IsNullOrWhiteSpace(_apiKey)) return true;

            if (!string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("GEMINI_API_KEY")) ||
                !string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("GOOGLE_API_KEY")) ||
                !string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("NINE_ROUTER_API_KEY")))
            {
                return true;
            }

            return false;
        }

        public async Task<OcrResult> RecognizeAsync(OcrInput input, OcrOptions? options = null, CancellationToken cancellationToken = default)
        {
            if (input == null) throw new ArgumentNullException(nameof(input));

            if (options?.MockAiResponder != null)
            {
                var mocked = await options.MockAiResponder(input, cancellationToken).ConfigureAwait(false);
                if (mocked != null)
                {
                    return new OcrResult
                    {
                        Text = mocked.Text ?? string.Empty,
                        Method = string.IsNullOrWhiteSpace(mocked.Method) ? "ocr" : mocked.Method,
                        Confidence = mocked.Confidence ?? 0.95,
                        NeedsReview = mocked.NeedsReview,
                        Warnings = mocked.Warnings ?? new System.Collections.Generic.List<string>()
                    };
                }
            }

            byte[]? bytes = input.ImageBytes;
            string mimeType = !string.IsNullOrWhiteSpace(input.ImageMimeType) ? input.ImageMimeType : "image/png";

            if (bytes == null || bytes.Length == 0)
            {
                if (string.IsNullOrWhiteSpace(input.ImagePath) || !File.Exists(input.ImagePath))
                {
                    return new OcrResult
                    {
                        Text = string.Empty,
                        Method = "ocr-failed",
                        Confidence = null,
                        NeedsReview = true,
                        Warnings = { "IMAGE_FILE_NOT_FOUND" }
                    };
                }

                try
                {
                    bytes = File.ReadAllBytes(input.ImagePath);
                    var ext = Path.GetExtension(input.ImagePath)?.ToLowerInvariant() ?? string.Empty;
                    if (ext == ".jpg" || ext == ".jpeg")
                    {
                        mimeType = "image/jpeg";
                    }
                }
                catch (Exception ex)
                {
                    return new OcrResult
                    {
                        Text = string.Empty,
                        Method = "ocr-failed",
                        Confidence = null,
                        NeedsReview = true,
                        Warnings = { $"IMAGE_READ_FAILED: {ex.Message}" }
                    };
                }
            }

            if (bytes.Length >= 3 && bytes[0] == 0xFF && bytes[1] == 0xD8 && bytes[2] == 0xFF)
            {
                mimeType = "image/jpeg";
            }

            var client = _aiClient ?? new AiGatewayClient();
            var ownsClient = _aiClient == null;
            try
            {
                var req = new AiChatRequest
                {
                    Provider = !string.IsNullOrWhiteSpace(options?.Provider) ? options!.Provider : _provider,
                    ApiKey = !string.IsNullOrWhiteSpace(options?.ApiKey) ? options!.ApiKey : _apiKey,
                    Model = !string.IsNullOrWhiteSpace(options?.Model) ? options!.Model : _model,
                    RouterBaseUrl = !string.IsNullOrWhiteSpace(options?.RouterBaseUrl) ? options!.RouterBaseUrl : _routerBaseUrl,
                    SystemInstruction = SystemInstruction,
                    Prompt = UserPrompt,
                    Temperature = options?.Temperature ?? 0.0,
                    ImageBase64 = Convert.ToBase64String(bytes),
                    ImageMime = mimeType
                };

                var response = await client.ChatAsync(req, cancellationToken).ConfigureAwait(false);
                var cleaned = (response.Text ?? string.Empty).Trim();
                var empty = cleaned.Length == 0;

                var result = new OcrResult
                {
                    Text = cleaned,
                    Method = "ocr",
                    Confidence = null,
                    NeedsReview = empty
                };
                if (empty)
                {
                    result.Warnings.Add("OCR_EMPTY_RESULT");
                }
                return result;
            }
            catch (Exception ex)
            {
                return new OcrResult
                {
                    Text = string.Empty,
                    Method = "ocr-failed",
                    Confidence = null,
                    NeedsReview = true,
                    Warnings = { $"OCR_FAILED: {ex.Message}" }
                };
            }
            finally
            {
                if (ownsClient)
                {
                    client.Dispose();
                }
            }
        }
    }

    /// <summary>
    /// Coordinates OCR trigger heuristics and multi-provider OCR fallback without fabricating text.
    /// </summary>
    public sealed class TextbookOcrService
    {
        private IOcrProvider? _defaultProvider;

        public TextbookOcrService(IOcrProvider? defaultProvider = null)
        {
            _defaultProvider = defaultProvider;
        }

        public void SetOcrProvider(IOcrProvider? provider) => _defaultProvider = provider;

        public IOcrProvider? GetOcrProvider() => _defaultProvider;

        public bool HasOcrProvider(OcrOptions? options = null)
        {
            var provider = options?.OcrProvider ?? _defaultProvider;
            return provider != null && provider.IsAvailable();
        }

        public static bool ShouldUseOcr(PdfPageExtractionResult? pageResult, int minUsableChars = 25)
        {
            if (pageResult == null) return true;
            if (pageResult.HasGarbledText) return true;
            var raw = !string.IsNullOrEmpty(pageResult.NormalizedText)
                ? pageResult.NormalizedText
                : pageResult.RawText;
            return ShouldUseOcr(raw, minUsableChars);
        }

        public static bool ShouldUseOcr(string? text, int minUsableChars = 25)
        {
            var min = minUsableChars > 0 ? minUsableChars : 25;
            var trimmed = (text ?? string.Empty).Trim();
            if (trimmed.Length == 0) return true;
            if (trimmed.Length < min) return true;
            if (TextbookPdfExtractor.DetectGarbledCidText(trimmed)) return true;

            var usableChars = 0;
            foreach (var ch in trimmed)
            {
                if (char.IsLetterOrDigit(ch)) usableChars++;
            }

            var ratio = (double)usableChars / trimmed.Length;
            return ratio < 0.5 && trimmed.Length < 100;
        }

        public async Task<OcrResult> OcrPageAsync(OcrInput input, OcrOptions? options = null, CancellationToken cancellationToken = default)
        {
            if (input == null) throw new ArgumentNullException(nameof(input));

            var provider = options?.OcrProvider ?? _defaultProvider;
            if (provider == null || !provider.IsAvailable())
            {
                return new OcrResult
                {
                    Text = string.Empty,
                    Method = "none",
                    Confidence = null,
                    NeedsReview = true,
                    Warnings = { "OCR_UNAVAILABLE" }
                };
            }

            try
            {
                var res = await provider.RecognizeAsync(input, options, cancellationToken).ConfigureAwait(false);
                if (res == null)
                {
                    return new OcrResult
                    {
                        Text = string.Empty,
                        Method = "ocr-failed",
                        NeedsReview = true,
                        Warnings = { "OCR_EMPTY_RESULT" }
                    };
                }

                return new OcrResult
                {
                    Text = res.Text ?? string.Empty,
                    Method = string.IsNullOrWhiteSpace(res.Method) ? "ocr" : res.Method,
                    Confidence = res.Confidence,
                    NeedsReview = res.NeedsReview,
                    Warnings = res.Warnings ?? new System.Collections.Generic.List<string>()
                };
            }
            catch (Exception ex)
            {
                return new OcrResult
                {
                    Text = string.Empty,
                    Method = "ocr-failed",
                    NeedsReview = true,
                    Warnings = { $"OCR_FAILED: {ex.Message}" }
                };
            }
        }
    }
}

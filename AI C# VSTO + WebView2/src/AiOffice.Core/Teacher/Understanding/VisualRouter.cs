using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace AiOffice.Core.Teacher.Understanding
{
    /// <summary>
    /// Deterministically decides whether a textbook page requires multimodal Vision analysis.
    /// </summary>
    public static class VisualRouter
    {
        private sealed class VisualKeywordPattern
        {
            public string Id { get; }
            public Regex Regex { get; }
            public double Weight { get; }

            public VisualKeywordPattern(string id, string pattern, double weight, RegexOptions extraOptions = RegexOptions.None)
            {
                Id = id;
                Regex = new Regex(pattern, RegexOptions.IgnoreCase | RegexOptions.Compiled | extraOptions);
                Weight = weight;
            }
        }

        private static readonly VisualKeywordPattern[] VisualKeywordPatterns =
        {
            new VisualKeywordPattern(
                "visual_observation",
                @"(quan sát\s+tranh|nhìn\s+tranh|dựa\s+vào\s+hình|xem\s+hình|hình\s+dưới\s+đây|tranh\s+dưới\s+đây|quan sát\s+hình)",
                1.0),
            new VisualKeywordPattern(
                "interactive_action",
                @"(nối|chỉ\s+vào|khoanh\s+vào|ghép\s+hình|điền\s+vào\s+tranh|tô\s+màu)",
                0.9),
            new VisualKeywordPattern(
                "mathematical_visual",
                @"(tia số|trục số|bảng số|sơ đồ|biểu đồ|mô hình|hình vẽ|bảng thống kê)",
                0.85),
            new VisualKeywordPattern(
                "geometry_visual",
                @"(hình vuông|hình chữ nhật|hình tam giác|hình tròn|đoạn thẳng|góc vuông|chu vi|diện tích|khối lập phương|khối hộp chữ nhật)",
                0.85),
            new VisualKeywordPattern(
                "table_layout",
                @"(bảng sau|hoàn thành bảng|điền vào bảng|theo mẫu|\|[^|\n]+\|)",
                0.75)
        };

        public static readonly Regex ExerciseMarkerRegex =
            new Regex(@"(bài|câu)\s*\d+|^\s*\d+[\.\)]\s*", RegexOptions.IgnoreCase | RegexOptions.Multiline | RegexOptions.Compiled);

        /// <summary>
        /// Convenience predicate matching the core decision contract (text, hasImage, out reason).
        /// </summary>
        public static bool ShouldAnalyzeWithVision(string? text, bool hasImage, out string reason, string mode = "fast")
        {
            var res = EvaluateVisualRouting(text, new VisualRoutingOptions
            {
                HasImages = hasImage,
                ImageAvailable = hasImage,
                ImageSourceAvailable = hasImage,
                Mode = mode
            });
            reason = res.Reason;
            return res.UseVision;
        }

        public static bool ShouldAnalyzeWithVision(string? text, bool hasImage = false)
        {
            return ShouldAnalyzeWithVision(text, hasImage, out _);
        }

        public static VisualRoutingResult EvaluateVisualRouting(string? pageText = "", VisualRoutingOptions? options = null)
        {
            var opts = options ?? new VisualRoutingOptions();
            var mode = string.IsNullOrWhiteSpace(opts.Mode) ? "fast" : opts.Mode.Trim().ToLowerInvariant();
            var text = (pageText ?? string.Empty).Trim();

            var imageSourceAvailable = opts.ImageSourceAvailable ||
                                       opts.ImageAvailable ||
                                       opts.HasMockAiResponse ||
                                       !string.IsNullOrWhiteSpace(opts.PageImageBase64);

            var hasImages = opts.HasImages || opts.ImageCount > 0;

            if (mode == "text_only")
            {
                return new VisualRoutingResult
                {
                    UseVision = false,
                    Reason = "mode_text_only",
                    Confidence = 1.0
                };
            }

            if (mode == "high_fidelity" || mode == "comprehensive")
            {
                return new VisualRoutingResult
                {
                    UseVision = true,
                    Reason = "mode_high_fidelity",
                    Triggers = new List<string> { "high_fidelity_override" },
                    Confidence = 1.0
                };
            }

            var triggers = new List<string>();
            var maxWeight = 0.0;

            if (hasImages)
            {
                if (text.Length == 0)
                {
                    triggers.Add("image_only_page");
                    maxWeight = Math.Max(maxWeight, 0.95);
                }
                else if (text.Length < 250)
                {
                    triggers.Add("sparse_text_with_image");
                    maxWeight = Math.Max(maxWeight, 0.85);
                }
            }
            else if (imageSourceAvailable && text.Length == 0)
            {
                triggers.Add("image_only_candidate");
                maxWeight = Math.Max(maxWeight, 0.95);
            }

            foreach (var pat in VisualKeywordPatterns)
            {
                if (pat.Regex.IsMatch(text))
                {
                    triggers.Add(pat.Id);
                    if (pat.Weight > maxWeight)
                    {
                        maxWeight = pat.Weight;
                    }
                }
            }

            var isSparse = text.Length > 0 && text.Length < 250;
            if (isSparse && ExerciseMarkerRegex.IsMatch(text) && !triggers.Contains("sparse_exercise_layout"))
            {
                triggers.Add("sparse_exercise_layout");
                maxWeight = Math.Max(maxWeight, 0.75);
            }

            if (text.Length > 500 && triggers.Count == 0)
            {
                return new VisualRoutingResult
                {
                    UseVision = false,
                    Reason = "dense_text_bypass",
                    Confidence = 0.95
                };
            }

            var useVision = triggers.Count > 0;
            return new VisualRoutingResult
            {
                UseVision = useVision,
                Reason = useVision ? string.Join("+", triggers) : "no_visual_triggers",
                Triggers = triggers,
                Confidence = useVision ? maxWeight : 0.80
            };
        }
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace AiOffice.Core.Teacher.Schedule
{
    /// <summary>
    /// Resolves pedagogical lessonType and componentType from subject, title, lesson part, tags, and adjustments.
    /// Port of src/teacher/schedule-parser/lessonTypeResolver.js.
    /// </summary>
    public static class LessonTypeResolver
    {
        private static readonly Regex RegexFlagCeremony = new Regex(@"dưới\s*cờ|chào\s*cờ", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexClassMeeting = new Regex(@"sinh\s*hoạt\s*lớp|\bshl\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexThematic = new Regex(@"hđtcđ|chủ\s*đề|hoạt\s*động\s*giáo\s*dục\s*theo\s*chủ\s*đề", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexLibraryTitle = new Regex(@"thư\s*viện", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexLibraryPrep = new Regex(@"chuẩn\s*bị", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexSpelling = new Regex(@"nghe\s*[-–—:]?\s*viết|chính\s*tả", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexVocabGrammar = new Regex(@"từ\s*ngữ|luyện\s*từ|câu\s*giới\s*thiệu|dấu\s*câu|từ\s*chỉ\s*sự\s*vật|từ\s*chỉ\s*hoạt\s*động", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexWriting = new Regex(@"lt\s*:\s*viết|viết\s*tin\s*nhắn|viết\s*đoạn|luyện\s*viết|tập\s*làm\s*văn", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexReadingPractice = new Regex(@"luyện\s*đọc", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexTcSubject = new Regex(@"\btc\b|tăng\s*cường|\(tc|-tc", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexTcTitle = new Regex(@"luyện\s*đọc|luyện\s*viết|luyện\s*tập\s*chung", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexMathReinforcement = new Regex(@"luyện\s*tập\s*chung", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexMathPractice = new Regex(@"ôn\s*tập|luyện\s*tập", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexStem = new Regex(@"\bstem\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexPracticeApply = new Regex(@"thực\s*hành|vận\s*dụng", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexPracticeOrReview = new Regex(@"luyện\s*tập|thực\s*hành", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static string Clean(string? value)
        {
            if (string.IsNullOrWhiteSpace(value)) return string.Empty;
            return value!.Normalize(NormalizationForm.FormC).ToLowerInvariant().Trim();
        }

        public static LessonTypeResolution ResolveLessonType(
            string? canonicalSubject,
            string? originalSubject = null,
            string? lessonTitle = null,
            string? originalLessonTitle = null,
            string? lessonPart = null,
            IEnumerable<string>? tags = null,
            string? rawAdjustment = null,
            bool isSpecialist = false)
        {
            var normSubj = Clean(!string.IsNullOrWhiteSpace(canonicalSubject) ? canonicalSubject : originalSubject);
            var normTitle = Clean(!string.IsNullOrWhiteSpace(lessonTitle) ? lessonTitle : originalLessonTitle);
            var normOrigTitle = Clean(originalLessonTitle);
            var normAdj = Clean(rawAdjustment);
            var normPart = (lessonPart ?? string.Empty).Trim().ToUpperInvariant();

            var tagList = tags != null ? tags.ToList() : new List<string>();
            var isTc = tagList.Any(t => string.Equals(t, "TC", StringComparison.OrdinalIgnoreCase))
                || (!string.IsNullOrWhiteSpace(originalSubject) && RegexTcSubject.IsMatch(originalSubject!))
                || RegexTcTitle.IsMatch(normTitle);

            // 0. Specialist skip
            if (isSpecialist)
            {
                return new LessonTypeResolution
                {
                    LessonType = "specialist_skip",
                    ComponentType = "specialist",
                    Confidence = 1.0,
                    Reason = "Tiết học do giáo viên bộ môn phụ trách",
                    Evidence = new Dictionary<string, string>(StringComparer.Ordinal)
                    {
                        ["originalSubject"] = originalSubject ?? string.Empty,
                        ["originalLessonTitle"] = originalLessonTitle ?? string.Empty
                    }
                };
            }

            // 1. Hoạt động trải nghiệm (HĐTN)
            if (normSubj == "hđtn" || normSubj == "hdtn" || normSubj.IndexOf("hoạt động trải nghiệm", StringComparison.Ordinal) >= 0)
            {
                if (RegexFlagCeremony.IsMatch(normTitle))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "flag_ceremony",
                        ComponentType = "ceremony",
                        Confidence = 0.98,
                        Reason = "Sinh hoạt dưới cờ đầu tuần",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["keyword"] = "dưới cờ" }
                    };
                }

                if (RegexClassMeeting.IsMatch(normTitle))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "class_meeting",
                        ComponentType = "homeroom_review",
                        Confidence = 0.98,
                        Reason = "Sinh hoạt lớp cuối tuần",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["keyword"] = "sinh hoạt lớp" }
                    };
                }

                if (RegexThematic.IsMatch(normTitle))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "thematic_activity",
                        ComponentType = "thematic",
                        Confidence = 0.95,
                        Reason = "Hoạt động giáo dục theo chủ đề trải nghiệm",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["keyword"] = "chủ đề" }
                    };
                }

                return new LessonTypeResolution
                {
                    LessonType = "thematic_activity",
                    ComponentType = "thematic",
                    Confidence = 0.85,
                    Reason = "Hoạt động trải nghiệm tổng quát",
                    Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["normTitle"] = normTitle }
                };
            }

            // 2. Thư viện
            if (normSubj == "thư viện" || normSubj == "thu vien" || RegexLibraryTitle.IsMatch(normTitle))
            {
                if (RegexLibraryPrep.IsMatch(normTitle))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "library_preparation",
                        ComponentType = "library_prep",
                        Confidence = 0.98,
                        Reason = "Tiết chuẩn bị hoặc công tác thư viện",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["keyword"] = "chuẩn bị thư viện" }
                    };
                }

                return new LessonTypeResolution
                {
                    LessonType = "library_activity",
                    ComponentType = "reading_session",
                    Confidence = 0.95,
                    Reason = "Tiết đọc sách thư viện",
                    Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["keyword"] = "thư viện" }
                };
            }

            // 3. Tiếng Việt
            if (normSubj == "tiếng việt" || normSubj == "t.việt" || normSubj == "tieng viet")
            {
                // 3a. Nghe - viết / Chính tả
                if (RegexSpelling.IsMatch(normTitle) || RegexSpelling.IsMatch(normOrigTitle))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "spelling_listen_write",
                        ComponentType = "orthography",
                        Confidence = 0.98,
                        Reason = "Tiết chính tả: nghe - viết",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["keyword"] = "nghe-viết" }
                    };
                }

                // 3b. Luyện từ và câu / Từ ngữ / Câu
                if (RegexVocabGrammar.IsMatch(normTitle) ||
                    (normPart == "T3" && normTitle.IndexOf("đọc", StringComparison.Ordinal) < 0))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "vocabulary_grammar",
                        ComponentType = "language_skills",
                        Confidence = 0.95,
                        Reason = "Luyện từ và câu / ngữ pháp và từ vựng",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["keyword"] = "từ ngữ / câu" }
                    };
                }

                // 3c. Luyện viết / Viết tin nhắn / Viết đoạn văn
                if (RegexWriting.IsMatch(normTitle) || normPart == "T4")
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "writing",
                        ComponentType = "composition",
                        Confidence = 0.95,
                        Reason = "Luyện tập viết / luyện viết đoạn văn hoặc tin nhắn",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["keyword"] = "viết" }
                    };
                }

                // 3d. Tiếng Việt Tăng Cường
                if (isTc)
                {
                    if (RegexReadingPractice.IsMatch(normTitle))
                    {
                        return new LessonTypeResolution
                        {
                            LessonType = "reading_practice",
                            ComponentType = "reinforcement_reading",
                            Confidence = 0.95,
                            Reason = "Tiết tăng cường: Luyện đọc củng cố bài đọc chính khóa",
                            Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["tag"] = "TC", ["keyword"] = "luyện đọc" }
                        };
                    }

                    return new LessonTypeResolution
                    {
                        LessonType = "reinforcement",
                        ComponentType = "reinforcement_vietnamese",
                        Confidence = 0.90,
                        Reason = "Tiết tăng cường môn Tiếng Việt",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["tag"] = "TC" }
                    };
                }

                // 3e. Tiết đọc chính khóa (T1, T2 hoặc bài đọc)
                if (normPart == "T1" || normPart == "T2" || string.IsNullOrEmpty(normPart))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "reading",
                        ComponentType = "reading_comprehension",
                        Confidence = 0.92,
                        Reason = "Tiết đọc hiểu văn bản Tiếng Việt chính khóa",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["lessonPart"] = string.IsNullOrEmpty(normPart) ? "T1/T2" : normPart }
                    };
                }

                return new LessonTypeResolution
                {
                    LessonType = "reading",
                    ComponentType = "reading_general",
                    Confidence = 0.85,
                    Reason = "Tiết Tiếng Việt tổng quát"
                };
            }

            // 4. Toán
            if (normSubj == "toán" || normSubj == "toan")
            {
                if (isTc || RegexMathReinforcement.IsMatch(normTitle))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "reinforcement",
                        ComponentType = "reinforcement_math",
                        Confidence = 0.95,
                        Reason = "Tiết tăng cường môn Toán: Luyện tập củng cố kiến thức",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["tag"] = "TC", ["title"] = normTitle }
                    };
                }

                if (RegexMathPractice.IsMatch(normTitle))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "practice",
                        ComponentType = "exercise_practice",
                        Confidence = 0.95,
                        Reason = "Tiết luyện tập / ôn tập toán học",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["keyword"] = "ôn tập / luyện tập" }
                    };
                }

                return new LessonTypeResolution
                {
                    LessonType = "concept",
                    ComponentType = "new_concept",
                    Confidence = 0.90,
                    Reason = "Tiết học khái niệm hoặc bài toán mới",
                    Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["normTitle"] = normTitle }
                };
            }

            // 5. Tự nhiên và Xã hội (TNXH)
            if (normSubj == "tnxh" || normSubj.IndexOf("tự nhiên và xã hội", StringComparison.Ordinal) >= 0)
            {
                if (RegexStem.IsMatch(normAdj) || RegexStem.IsMatch(normTitle))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "integrated_stem",
                        ComponentType = "stem_project",
                        Confidence = 0.98,
                        Reason = "Tiết Tự nhiên và Xã hội tích hợp bài học STEM",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["adjustment"] = rawAdjustment ?? string.Empty }
                    };
                }

                if (normPart == "T2" || RegexPracticeApply.IsMatch(normTitle))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "practice",
                        ComponentType = "science_practice",
                        Confidence = 0.90,
                        Reason = "Tiết thực hành và vận dụng môn TNXH",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["lessonPart"] = normPart }
                    };
                }

                return new LessonTypeResolution
                {
                    LessonType = "discovery",
                    ComponentType = "science_discovery",
                    Confidence = 0.92,
                    Reason = "Tiết khám phá kiến thức TNXH",
                    Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["normTitle"] = normTitle }
                };
            }

            // 6. Đạo đức
            if (normSubj == "đạo đức" || normSubj == "dao duc")
            {
                if (normPart == "T2" || RegexPracticeOrReview.IsMatch(normTitle))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "moral_practice",
                        ComponentType = "practice_application",
                        Confidence = 0.90,
                        Reason = "Tiết thực hành và rèn luyện đạo đức",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["lessonPart"] = normPart }
                    };
                }

                return new LessonTypeResolution
                {
                    LessonType = "moral_discovery",
                    ComponentType = "concept_discovery",
                    Confidence = 0.90,
                    Reason = "Tiết khám phá chuẩn mực hành vi đạo đức",
                    Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["normTitle"] = normTitle }
                };
            }

            // 7. Công nghệ
            if (normSubj == "công nghệ" || normSubj == "cong nghe")
            {
                if (normPart == "T2" || RegexPracticeOrReview.IsMatch(normTitle))
                {
                    return new LessonTypeResolution
                    {
                        LessonType = "technology_practice",
                        ComponentType = "hands_on",
                        Confidence = 0.90,
                        Reason = "Tiết thực hành công nghệ",
                        Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["lessonPart"] = normPart }
                    };
                }

                return new LessonTypeResolution
                {
                    LessonType = "technology_discovery",
                    ComponentType = "tech_concept",
                    Confidence = 0.90,
                    Reason = "Tiết khám phá bài học công nghệ",
                    Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["normTitle"] = normTitle }
                };
            }

            // Fallback
            return new LessonTypeResolution
            {
                LessonType = "concept",
                ComponentType = "general",
                Confidence = 0.70,
                Reason = "Loại tiết chuẩn cho môn học",
                Evidence = new Dictionary<string, string>(StringComparer.Ordinal) { ["normSubj"] = normSubj }
            };
        }
    }
}

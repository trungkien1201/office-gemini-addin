using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.Blueprint;
using AiOffice.Core.Teacher.Profile;

namespace AiOffice.Core.Teacher.Strategies
{
    /// <summary>
    /// Resolves pedagogical lesson strategies from canonical subject, lessonType, tags, adjustments, and TeachingProfileService.
    /// Preserves all 11 Node.js strategies plus profile-backed sub-strategies for Speaking/Listening, Storytelling, Moral, Technology, and Fallback.
    /// </summary>
    public static class LessonStrategyRegistry
    {
        public static ReadingStrategy Reading { get; } = new ReadingStrategy();
        public static SpellingStrategy Spelling { get; } = new SpellingStrategy();
        public static VocabularyGrammarStrategy VocabularyGrammar { get; } = new VocabularyGrammarStrategy();
        public static WritingStrategy Writing { get; } = new WritingStrategy();
        public static SpeakingListeningStrategy SpeakingListening { get; } = new SpeakingListeningStrategy();
        public static StorytellingStrategy Storytelling { get; } = new StorytellingStrategy();
        public static MathConceptStrategy MathConcept { get; } = new MathConceptStrategy();
        public static MathPracticeStrategy MathPractice { get; } = new MathPracticeStrategy();
        public static MathReinforcementStrategy MathReinforcement { get; } = new MathReinforcementStrategy();
        public static ScienceStrategy Science { get; } = new ScienceStrategy();
        public static StemIntegrationStrategy StemIntegration { get; } = new StemIntegrationStrategy();
        public static ActivityHdTnStrategy ActivityHdTn { get; } = new ActivityHdTnStrategy();
        public static LibraryStrategy Library { get; } = new LibraryStrategy();
        public static MoralEducationStrategy MoralEducation { get; } = new MoralEducationStrategy();
        public static TechnologyEducationStrategy TechnologyEducation { get; } = new TechnologyEducationStrategy();
        public static GeneralFallbackStrategy Fallback { get; } = new GeneralFallbackStrategy();

        /// <summary>
        /// The 11 core pedagogical strategies ported 1-to-1 from src/teacher/lesson-strategies/*.
        /// </summary>
        public static IReadOnlyList<ILessonStrategy> CoreStrategies { get; } = new ILessonStrategy[]
        {
            Reading,
            Spelling,
            VocabularyGrammar,
            Writing,
            MathConcept,
            MathPractice,
            MathReinforcement,
            Science,
            StemIntegration,
            ActivityHdTn,
            Library
        };

        /// <summary>
        /// All registered pedagogical strategies including Vietnamese sub-disciplines, Moral Education, Technology, and Fallback.
        /// </summary>
        public static IReadOnlyList<ILessonStrategy> AllStrategies { get; } = new ILessonStrategy[]
        {
            Reading,
            Spelling,
            VocabularyGrammar,
            Writing,
            SpeakingListening,
            Storytelling,
            MathConcept,
            MathPractice,
            MathReinforcement,
            Science,
            StemIntegration,
            ActivityHdTn,
            Library,
            MoralEducation,
            TechnologyEducation,
            Fallback
        };

        public static ILessonStrategy ResolveStrategy(BlueprintScheduleItemInput? item, TeachingProfileV2? profile = null)
        {
            if (item == null) return Fallback;

            var subject = !string.IsNullOrWhiteSpace(item.CanonicalSubject)
                ? item.CanonicalSubject
                : item.OriginalSubject;

            return ResolveStrategy(
                subject: subject,
                originalSubject: item.OriginalSubject,
                lessonType: item.LessonType,
                title: !string.IsNullOrWhiteSpace(item.NormalizedLessonTitle) ? item.NormalizedLessonTitle : item.OriginalLessonTitle,
                tags: item.Tags,
                adjustments: item.ParsedAdjustments,
                rawAdjustment: item.RawAdjustment,
                profile: profile);
        }

        public static ILessonStrategy ResolveStrategy(
            string? subject,
            string? originalSubject = null,
            string? lessonType = null,
            string? title = null,
            IReadOnlyCollection<string>? tags = null,
            ParsedAdjustmentInfo? adjustments = null,
            string? rawAdjustment = null,
            TeachingProfileV2? profile = null)
        {
            var type = (lessonType ?? string.Empty).Trim().ToLowerInvariant();
            var rawSubj = (subject ?? string.Empty).Trim();
            var origSubj = (originalSubject ?? string.Empty).Trim();
            var normTitle = (title ?? string.Empty).Trim();
            var tagList = tags ?? Array.Empty<string>();

            var normSubj = TeacherUtils.NormalizeSubjectV2(!string.IsNullOrEmpty(rawSubj) ? rawSubj : origSubj, out var extractedTags);
            var effectiveSubject = !string.IsNullOrWhiteSpace(normSubj) ? normSubj : rawSubj;
            var allTags = new HashSet<string>(tagList, StringComparer.OrdinalIgnoreCase);
            foreach (var et in extractedTags)
            {
                allTags.Add(et);
            }

            // Use TeachingProfileService.GetSubjectProfile to ensure canonical subject alignment
            var subjectSpec = TeachingProfileService.GetSubjectProfile(effectiveSubject);
            var canonicalName = subjectSpec.CanonicalSubject;

            // 1. STEM Integration takes precedence
            if (type == "integrated_stem" ||
                string.Equals(adjustments?.Type, "stem", StringComparison.OrdinalIgnoreCase) ||
                (!string.IsNullOrWhiteSpace(rawAdjustment) && Regex.IsMatch(rawAdjustment!, @"\bstem\b", RegexOptions.IgnoreCase)))
            {
                return StemIntegration;
            }

            // 2. Tiếng Việt sub-disciplines
            var isVietnamese = string.Equals(effectiveSubject, "Tiếng Việt", StringComparison.OrdinalIgnoreCase) ||
                               string.Equals(canonicalName, "Tiếng Việt", StringComparison.OrdinalIgnoreCase);
            if (type == "spelling_listen_write" || Regex.IsMatch(normTitle, @"nghe[\s\-–—:]*viết|chính\s*tả", RegexOptions.IgnoreCase))
            {
                return Spelling;
            }
            if (type == "vocabulary_grammar" || Regex.IsMatch(normTitle, @"từ\s*và\s*câu|luyện\s*từ", RegexOptions.IgnoreCase))
            {
                return VocabularyGrammar;
            }
            if (type == "writing" || Regex.IsMatch(normTitle, @"viết\s*đoạn|tập\s*làm\s*văn|luyện\s*viết", RegexOptions.IgnoreCase))
            {
                return Writing;
            }
            if (type == "speaking_listening" || (isVietnamese && Regex.IsMatch(normTitle, @"nói\s*(?:và|&)\s*nghe", RegexOptions.IgnoreCase)))
            {
                return SpeakingListening;
            }
            if (type == "storytelling" || (isVietnamese && Regex.IsMatch(normTitle, @"kể\s*chuyện", RegexOptions.IgnoreCase)))
            {
                return Storytelling;
            }
            if (isVietnamese)
            {
                if (type == "reinforcement" && !Regex.IsMatch(normTitle, @"đọc", RegexOptions.IgnoreCase))
                {
                    return MathReinforcement;
                }
                return Reading;
            }
            if (type == "reading" || type == "reading_practice")
            {
                return Reading;
            }

            // 3. Toán
            if (string.Equals(effectiveSubject, "Toán", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(canonicalName, "Toán", StringComparison.OrdinalIgnoreCase))
            {
                var isTc = allTags.Contains("TC") ||
                           TeacherUtils.IsReinforcementSubject(origSubj) ||
                           TeacherUtils.IsReinforcementSubject(rawSubj);
                if (type == "reinforcement" || isTc)
                {
                    return MathReinforcement;
                }
                if (type == "practice" || type == "review" || Regex.IsMatch(normTitle, @"luyện\s*tập|ôn\s*tập", RegexOptions.IgnoreCase))
                {
                    return MathPractice;
                }
                return MathConcept;
            }

            // 4. Tự nhiên và Xã hội / Khoa học
            if (string.Equals(effectiveSubject, "TNXH", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(canonicalName, "Tự nhiên và Xã hội", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(canonicalName, "Khoa học", StringComparison.OrdinalIgnoreCase) ||
                type == "discovery")
            {
                return Science;
            }

            // 5. Đạo đức
            if (string.Equals(canonicalName, "Đạo đức", StringComparison.OrdinalIgnoreCase) ||
                type == "moral_discovery" || type == "moral_practice")
            {
                return MoralEducation;
            }

            // 6. Công nghệ
            if (string.Equals(canonicalName, "Công nghệ", StringComparison.OrdinalIgnoreCase) ||
                type == "technology_discovery" || type == "technology_practice")
            {
                return TechnologyEducation;
            }

            // 7. Hoạt động trải nghiệm
            if (string.Equals(effectiveSubject, "HĐTN", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(canonicalName, "Hoạt động trải nghiệm", StringComparison.OrdinalIgnoreCase) ||
                type == "flag_ceremony" || type == "class_meeting" || type == "thematic_activity")
            {
                return ActivityHdTn;
            }

            // 8. Thư viện
            if (string.Equals(canonicalName, "Thư viện", StringComparison.OrdinalIgnoreCase) ||
                type == "library_activity" || type == "library_preparation")
            {
                return Library;
            }

            // 9. Explicit type fallback
            if (type == "reinforcement") return MathReinforcement;
            if (type == "practice" || type == "review") return MathPractice;

            return Fallback;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using AiOffice.Core.Teacher.Blueprint;
using AiOffice.Core.Teacher.Profile;

namespace AiOffice.Core.Teacher.Strategies
{
    public sealed class StrategyPhase
    {
        public string PhaseId { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public int SuggestedDuration { get; set; }
        public string Description { get; set; } = string.Empty;
    }

    public sealed class StrategyPromptContext
    {
        public BlueprintScheduleItemInput? Item { get; set; }
        public TeachingProfileV2? Profile { get; set; }
        public LessonDependencyNode? BlueprintNode { get; set; }
        public SubjectTeachingProfileSpec? SubjectProfile { get; set; }
        public string? SourceSummary { get; set; }
    }

    public interface ILessonStrategy
    {
        string Type { get; }
        string Name { get; }
        int DefaultDuration { get; }
        IReadOnlyList<string> ExpectedSections { get; }
        IReadOnlyList<StrategyPhase> Phases { get; }

        IReadOnlyList<StrategyPhase> ResolvePhases(string? lessonType = null, TeachingProfileV2? profile = null);
        string BuildPromptGuidelines(StrategyPromptContext? context = null);
        string BuildPedagogicalInstructions(StrategyPromptContext? context = null);
    }

    public abstract class LessonStrategyBase : ILessonStrategy
    {
        public static readonly IReadOnlyList<string> StandardExpectedSections = new[]
        {
            "Yêu cầu cần đạt",
            "Đồ dùng",
            "Hoạt động dạy học (GV/HS)",
            "Điều chỉnh sau bài dạy"
        };

        public abstract string Type { get; }
        public abstract string Name { get; }
        public virtual int DefaultDuration => 35;
        public virtual IReadOnlyList<string> ExpectedSections => StandardExpectedSections;
        public abstract IReadOnlyList<StrategyPhase> Phases { get; }

        protected virtual IReadOnlyList<StrategyPhase> GetBasePhasesForLessonType(string? lessonType)
        {
            return Phases;
        }

        public virtual IReadOnlyList<StrategyPhase> ResolvePhases(string? lessonType = null, TeachingProfileV2? profile = null)
        {
            var basePhases = GetBasePhasesForLessonType(lessonType);
            var targetDuration = ResolveTargetDuration(lessonType, profile);
            return ScalePhases(basePhases, targetDuration);
        }

        public abstract string BuildPromptGuidelines(StrategyPromptContext? context = null);

        public virtual string BuildPedagogicalInstructions(StrategyPromptContext? context = null)
        {
            var effectiveSubject = context?.Item?.CanonicalSubject;
            if (string.IsNullOrWhiteSpace(effectiveSubject))
            {
                effectiveSubject = context?.Item?.OriginalSubject;
            }
            var subjectSpec = context?.SubjectProfile ?? TeachingProfileService.GetSubjectProfile(effectiveSubject);
            var phases = ResolvePhases(context?.Item?.LessonType, context?.Profile);

            var sb = new StringBuilder();
            sb.AppendLine($"Chiến lược sư phạm: {Name} (type={Type})");
            if (!string.IsNullOrWhiteSpace(subjectSpec.PedagogyFocus))
            {
                sb.AppendLine($"Trọng tâm môn {subjectSpec.CanonicalSubject}: {subjectSpec.PedagogyFocus}");
            }
            sb.AppendLine($"Cấu trúc bắt buộc: {string.Join(" -> ", ExpectedSections)}");
            sb.AppendLine("Các giai đoạn dạy học dự kiến:");
            for (var i = 0; i < phases.Count; i++)
            {
                var p = phases[i];
                sb.AppendLine($"  {i + 1}. [{p.PhaseId}] {p.Name} (gợi ý ~{p.SuggestedDuration} phút): {p.Description}");
            }

            var guidelines = BuildPromptGuidelines(context);
            if (!string.IsNullOrWhiteSpace(guidelines))
            {
                sb.AppendLine("Hướng dẫn chi tiết:");
                sb.AppendLine(guidelines);
            }

            return sb.ToString().TrimEnd();
        }

        protected int ResolveTargetDuration(string? lessonType, TeachingProfileV2? profile)
        {
            if (profile != null)
            {
                if (!string.IsNullOrWhiteSpace(lessonType) &&
                    profile.DurationByType != null &&
                    profile.DurationByType.TryGetValue(lessonType!.Trim(), out var specificMins) &&
                    specificMins > 0)
                {
                    return specificMins;
                }

                if (profile.DurationByType != null &&
                    profile.DurationByType.TryGetValue(Type, out var strategyMins) &&
                    strategyMins > 0)
                {
                    return strategyMins;
                }

                if (profile.DurationByType != null &&
                    profile.DurationByType.TryGetValue("default", out var defaultTypeMins) &&
                    defaultTypeMins > 0)
                {
                    return defaultTypeMins;
                }

                if (profile.DefaultDuration > 0)
                {
                    return profile.DefaultDuration;
                }
            }

            return DefaultDuration > 0 ? DefaultDuration : 35;
        }

        public static IReadOnlyList<StrategyPhase> ScalePhases(IReadOnlyList<StrategyPhase> rawPhases, int targetDuration)
        {
            if (rawPhases == null || rawPhases.Count == 0)
            {
                return Array.Empty<StrategyPhase>();
            }

            var target = Math.Max(rawPhases.Count, targetDuration > 0 ? targetDuration : 35);
            var rawSum = rawPhases.Sum(p => Math.Max(1, p.SuggestedDuration));
            if (rawSum <= 0) rawSum = target;

            var scaled = new List<StrategyPhase>(rawPhases.Count);
            if (rawSum == target)
            {
                foreach (var p in rawPhases)
                {
                    scaled.Add(new StrategyPhase
                    {
                        PhaseId = p.PhaseId,
                        Name = p.Name,
                        SuggestedDuration = Math.Max(1, p.SuggestedDuration),
                        Description = p.Description
                    });
                }
                return scaled;
            }

            var allocated = 0;
            for (var i = 0; i < rawPhases.Count; i++)
            {
                var p = rawPhases[i];
                var baseDur = Math.Max(1, p.SuggestedDuration);
                int mins;
                if (i == rawPhases.Count - 1)
                {
                    mins = Math.Max(1, target - allocated);
                }
                else
                {
                    var remainingSlots = rawPhases.Count - 1 - i;
                    var maxAllowed = Math.Max(1, target - allocated - remainingSlots);
                    var proportional = (int)Math.Round(((double)baseDur / rawSum) * target, MidpointRounding.AwayFromZero);
                    mins = Math.Min(maxAllowed, Math.Max(1, proportional));
                    allocated += mins;
                }

                scaled.Add(new StrategyPhase
                {
                    PhaseId = p.PhaseId,
                    Name = p.Name,
                    SuggestedDuration = mins,
                    Description = p.Description
                });
            }

            var total = scaled.Sum(p => p.SuggestedDuration);
            var drift = target - total;
            for (var i = scaled.Count - 1; i >= 0 && drift != 0; i--)
            {
                if (drift > 0)
                {
                    scaled[i].SuggestedDuration += drift;
                    drift = 0;
                }
                else if (scaled[i].SuggestedDuration > 1)
                {
                    var take = Math.Min(scaled[i].SuggestedDuration - 1, -drift);
                    scaled[i].SuggestedDuration -= take;
                    drift += take;
                }
            }

            return scaled;
        }
    }
}

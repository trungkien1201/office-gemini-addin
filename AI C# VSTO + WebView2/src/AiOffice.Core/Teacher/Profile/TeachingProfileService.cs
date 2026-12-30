using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;

namespace AiOffice.Core.Teacher.Profile
{
    public sealed class SubjectBookMapping
    {
        [JsonPropertyName("series")]
        public string? Series { get; set; }

        [JsonPropertyName("volume")]
        public int? Volume { get; set; }
    }

    public sealed class SpecialLessonRules
    {
        [JsonPropertyName("reinforcementPolicy")]
        public string ReinforcementPolicy { get; set; } = "follow_weekly_anchor";

        [JsonPropertyName("aiTagPolicy")]
        public string? AiTagPolicy { get; set; }

        [JsonPropertyName("libraryPolicy")]
        public string? LibraryPolicy { get; set; }
    }

    public sealed class TeachingProfileV2
    {
        [JsonPropertyName("schemaVersion")]
        public string SchemaVersion { get; set; } = "teaching-profile-v2";

        [JsonPropertyName("profileId")]
        public string ProfileId { get; set; } = "default_profile";

        [JsonPropertyName("revision")]
        public int Revision { get; set; } = 1;

        [JsonPropertyName("school")]
        public string School { get; set; } = string.Empty;

        [JsonPropertyName("schoolName")]
        public string SchoolName { get; set; } = string.Empty;

        [JsonPropertyName("teacher")]
        public string Teacher { get; set; } = string.Empty;

        [JsonPropertyName("teacherName")]
        public string TeacherName { get; set; } = string.Empty;

        [JsonPropertyName("province")]
        public string Province { get; set; } = "Bắc Ninh";

        [JsonPropertyName("locality")]
        public string Locality { get; set; } = "Bắc Ninh";

        [JsonPropertyName("grade")]
        public int? Grade { get; set; }

        [JsonPropertyName("className")]
        public string ClassName { get; set; } = string.Empty;

        [JsonPropertyName("schoolYear")]
        public string SchoolYear { get; set; } = "2026-2027";

        [JsonPropertyName("defaultDuration")]
        public int DefaultDuration { get; set; } = 35;

        [JsonPropertyName("textbookVolume")]
        public int TextbookVolume { get; set; } = 1;

        [JsonPropertyName("defaultBookSeriesId")]
        public string? DefaultBookSeriesId { get; set; }

        [JsonPropertyName("templatePolicy")]
        public string TemplatePolicy { get; set; } = "default";

        [JsonPropertyName("libraryPolicy")]
        public string? LibraryPolicy { get; set; }

        [JsonPropertyName("reinforcementPolicy")]
        public string ReinforcementPolicy { get; set; } = "follow_weekly_anchor";

        [JsonPropertyName("subjectBooks")]
        public Dictionary<string, SubjectBookMapping> SubjectBooks { get; set; } = new Dictionary<string, SubjectBookMapping>(StringComparer.OrdinalIgnoreCase);

        [JsonPropertyName("subjectOwnership")]
        public Dictionary<string, string> SubjectOwnership { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        [JsonPropertyName("specialistTeachers")]
        public Dictionary<string, string> SpecialistTeachers { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        [JsonPropertyName("subjectTemplatePolicy")]
        public Dictionary<string, string> SubjectTemplatePolicy { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        [JsonPropertyName("durationByType")]
        public Dictionary<string, int> DurationByType { get; set; } = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

        [JsonPropertyName("specialLessonRules")]
        public SpecialLessonRules SpecialLessonRules { get; set; } = new SpecialLessonRules();

        [JsonPropertyName("approvedResources")]
        public List<string> ApprovedResources { get; set; } = new List<string>();

        [JsonPropertyName("localEducationResources")]
        public List<string> LocalEducationResources { get; set; } = new List<string>();

        [JsonPropertyName("stemResources")]
        public List<string> StemResources { get; set; } = new List<string>();

        [JsonPropertyName("createdAt")]
        public string CreatedAt { get; set; } = DateTime.UtcNow.ToString("O");

        [JsonPropertyName("updatedAt")]
        public string UpdatedAt { get; set; } = DateTime.UtcNow.ToString("O");
    }

    public sealed class ProfileValidationIssue
    {
        [JsonPropertyName("code")]
        public string Code { get; set; } = string.Empty;

        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;

        [JsonPropertyName("subject")]
        public string? Subject { get; set; }
    }

    public sealed class TeachingProfileValidationResult
    {
        [JsonPropertyName("ready")]
        public bool Ready { get; set; }

        [JsonPropertyName("blockingIssues")]
        public List<ProfileValidationIssue> BlockingIssues { get; set; } = new List<ProfileValidationIssue>();

        [JsonPropertyName("warnings")]
        public List<ProfileValidationIssue> Warnings { get; set; } = new List<ProfileValidationIssue>();
    }

    public sealed class SubjectPhaseSpec
    {
        public string Id { get; set; } = string.Empty;
        public string Title { get; set; } = string.Empty;
        public int DefaultDurationMinutes { get; set; }
    }

    public sealed class SubjectTeachingProfileSpec
    {
        public string CanonicalSubject { get; set; } = string.Empty;
        public int DefaultTotalDuration { get; set; } = 35;
        public string PedagogyFocus { get; set; } = string.Empty;
        public List<SubjectPhaseSpec> Phases { get; set; } = new List<SubjectPhaseSpec>();
    }

    /// <summary>
    /// Handles TeachingProfileV2 creation, validation, V1->V2 migration, specialist ownership aliasing,
    /// and subject pedagogical profiles. Port of src/teacher/profile/teachingProfileV2.js and subjectTeachingProfiles.js.
    /// </summary>
    public static class TeachingProfileService
    {
        public static readonly string[] DefaultHomeroomSubjects =
        {
            "Tiếng Việt", "Toán", "Tự nhiên và Xã hội", "TNXH", "Đạo đức",
            "Công nghệ", "Hoạt động trải nghiệm", "HĐTN", "Thư viện"
        };

        public static readonly string[] DefaultSpecialistSubjects =
        {
            "Tiếng Anh", "Tin học", "Mĩ thuật", "Âm nhạc", "Giáo dục thể chất", "GDTC"
        };

        public static readonly string[] DefaultBookSubjects =
        {
            "Tiếng Việt", "Toán", "Tự nhiên và Xã hội", "TNXH",
            "Đạo đức", "Công nghệ", "Hoạt động trải nghiệm", "HĐTN"
        };

        public static readonly string[] DefaultQualities =
        {
            "Yêu nước", "Nhân ái", "Chăm chỉ", "Trung thực", "Trách nhiệm"
        };

        private static readonly string[] DurationTypeKeys =
        {
            "reading", "reading_practice", "spelling_listen_write", "vocabulary_grammar",
            "writing", "speaking_listening", "storytelling", "concept", "practice", "review",
            "reinforcement", "discovery", "integrated_stem", "moral_discovery", "moral_practice",
            "technology_discovery", "technology_practice", "flag_ceremony", "thematic_activity",
            "class_meeting", "library_activity", "library_preparation", "default"
        };

        public static TeachingProfileV2 CreateTeachingProfileV2(TeachingProfileV2? seed = null)
        {
            var profile = seed ?? new TeachingProfileV2();
            if (string.IsNullOrWhiteSpace(profile.ProfileId)) profile.ProfileId = "default_profile";
            if (string.IsNullOrWhiteSpace(profile.SchemaVersion)) profile.SchemaVersion = "teaching-profile-v2";
            if (profile.Revision <= 0) profile.Revision = 1;
            if (profile.DefaultDuration <= 0) profile.DefaultDuration = 35;
            if (profile.TextbookVolume <= 0) profile.TextbookVolume = 1;
            if (string.IsNullOrWhiteSpace(profile.SchoolYear)) profile.SchoolYear = "2026-2027";
            if (string.IsNullOrWhiteSpace(profile.Province)) profile.Province = !string.IsNullOrWhiteSpace(profile.Locality) ? profile.Locality : "Bắc Ninh";
            if (string.IsNullOrWhiteSpace(profile.Locality)) profile.Locality = profile.Province;
            if (string.IsNullOrWhiteSpace(profile.SchoolName)) profile.SchoolName = profile.School;
            if (string.IsNullOrWhiteSpace(profile.School)) profile.School = profile.SchoolName;
            if (string.IsNullOrWhiteSpace(profile.TeacherName)) profile.TeacherName = profile.Teacher;
            if (string.IsNullOrWhiteSpace(profile.Teacher)) profile.Teacher = profile.TeacherName;

            if (profile.SubjectOwnership == null || profile.SubjectOwnership.Count == 0)
            {
                profile.SubjectOwnership = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var h in DefaultHomeroomSubjects) profile.SubjectOwnership[h] = "homeroom";
                foreach (var s in DefaultSpecialistSubjects) profile.SubjectOwnership[s] = "specialist";
            }

            if (profile.SpecialistTeachers == null)
            {
                profile.SpecialistTeachers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            }

            foreach (var kv in profile.SpecialistTeachers)
            {
                if (!string.IsNullOrWhiteSpace(kv.Key))
                {
                    profile.SubjectOwnership[kv.Key] = "specialist";
                }
            }

            if (profile.DurationByType == null)
            {
                profile.DurationByType = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            }
            foreach (var key in DurationTypeKeys)
            {
                if (!profile.DurationByType.ContainsKey(key) || profile.DurationByType[key] <= 0)
                {
                    profile.DurationByType[key] = profile.DefaultDuration;
                }
            }

            profile.SubjectBooks ??= new Dictionary<string, SubjectBookMapping>(StringComparer.OrdinalIgnoreCase);
            profile.SubjectTemplatePolicy ??= new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            profile.SpecialLessonRules ??= new SpecialLessonRules();
            if (!string.IsNullOrWhiteSpace(profile.LibraryPolicy))
            {
                profile.SpecialLessonRules.LibraryPolicy = profile.LibraryPolicy;
            }
            else if (!string.IsNullOrWhiteSpace(profile.SpecialLessonRules.LibraryPolicy))
            {
                profile.LibraryPolicy = profile.SpecialLessonRules.LibraryPolicy;
            }

            return profile;
        }

        public static TeachingProfileValidationResult ValidateTeachingProfileV2(TeachingProfileV2? profile)
        {
            var res = new TeachingProfileValidationResult();
            if (profile == null)
            {
                res.BlockingIssues.Add(new ProfileValidationIssue
                {
                    Code = "PROFILE_NULL",
                    Message = "Chưa có hồ sơ giảng dạy (TeachingProfileV2)."
                });
                return res;
            }

            if (!profile.Grade.HasValue || profile.Grade.Value < 1 || profile.Grade.Value > 5)
            {
                res.BlockingIssues.Add(new ProfileValidationIssue
                {
                    Code = "GRADE_NOT_CONFIGURED",
                    Message = "Chưa cấu hình khối lớp tiểu học hợp lệ (1-5)."
                });
            }

            if (string.IsNullOrWhiteSpace(profile.ClassName))
            {
                res.Warnings.Add(new ProfileValidationIssue
                {
                    Code = "CLASS_NAME_EMPTY",
                    Message = "Chưa nhập tên lớp dạy."
                });
            }

            foreach (var coreSubject in new[] { "Tiếng Việt", "Toán" })
            {
                var ownership = profile.SubjectOwnership.TryGetValue(coreSubject, out var own) ? own : "homeroom";
                if (string.Equals(ownership, "homeroom", StringComparison.OrdinalIgnoreCase))
                {
                    var hasSeries = profile.SubjectBooks.TryGetValue(coreSubject, out var mapping) &&
                                    !string.IsNullOrWhiteSpace(mapping?.Series);
                    if (!hasSeries && string.IsNullOrWhiteSpace(profile.DefaultBookSeriesId))
                    {
                        res.BlockingIssues.Add(new ProfileValidationIssue
                        {
                            Code = "BOOK_SERIES_MISSING",
                            Subject = coreSubject,
                            Message = $"Chưa cấu hình bộ sách cho môn {coreSubject}."
                        });
                    }
                }
            }

            res.Ready = res.BlockingIssues.Count == 0;
            return res;
        }

        public static TeachingProfileV2 MigrateTeachingProfileV1ToV2(
            int? defaultGrade,
            string? defaultBookSeriesId,
            Dictionary<string, SubjectBookMapping>? overrides = null)
        {
            var profile = CreateTeachingProfileV2(new TeachingProfileV2
            {
                Grade = defaultGrade.HasValue && defaultGrade.Value >= 1 && defaultGrade.Value <= 12 ? defaultGrade : null,
                DefaultBookSeriesId = defaultBookSeriesId
            });

            if (!string.IsNullOrWhiteSpace(defaultBookSeriesId))
            {
                foreach (var subj in DefaultBookSubjects)
                {
                    profile.SubjectBooks[subj] = new SubjectBookMapping { Series = defaultBookSeriesId, Volume = profile.TextbookVolume };
                }
            }

            if (overrides != null)
            {
                foreach (var kv in overrides)
                {
                    if (string.IsNullOrWhiteSpace(kv.Key) || kv.Value == null) continue;
                    var val = new SubjectBookMapping { Series = kv.Value.Series, Volume = kv.Value.Volume ?? profile.TextbookVolume };
                    profile.SubjectBooks[kv.Key] = val;

                    if (string.Equals(kv.Key, "Tự nhiên và Xã hội", StringComparison.OrdinalIgnoreCase))
                        profile.SubjectBooks["TNXH"] = val;
                    else if (string.Equals(kv.Key, "TNXH", StringComparison.OrdinalIgnoreCase))
                        profile.SubjectBooks["Tự nhiên và Xã hội"] = val;
                    else if (string.Equals(kv.Key, "Hoạt động trải nghiệm", StringComparison.OrdinalIgnoreCase))
                        profile.SubjectBooks["HĐTN"] = val;
                    else if (string.Equals(kv.Key, "HĐTN", StringComparison.OrdinalIgnoreCase))
                        profile.SubjectBooks["Hoạt động trải nghiệm"] = val;
                }
            }

            return profile;
        }

        public static string? ResolveBookSeriesForSubject(TeachingProfileV2? profile, string? canonicalSubject, string? explicitSeriesId = null)
        {
            if (!string.IsNullOrWhiteSpace(explicitSeriesId)) return explicitSeriesId!.Trim();
            if (profile == null) return null;

            if (!string.IsNullOrWhiteSpace(canonicalSubject))
            {
                if (profile.SubjectBooks.TryGetValue(canonicalSubject!, out var direct) && !string.IsNullOrWhiteSpace(direct?.Series))
                {
                    return direct!.Series!.Trim();
                }

                var norm = TeacherUtils.NormalizeSubjectName(canonicalSubject);
                if (!string.IsNullOrEmpty(norm) && profile.SubjectBooks.TryGetValue(norm, out var mapped) && !string.IsNullOrWhiteSpace(mapped?.Series))
                {
                    return mapped!.Series!.Trim();
                }

                if (!string.IsNullOrEmpty(norm))
                {
                    foreach (var kv in profile.SubjectBooks)
                    {
                        var mappedSeries = kv.Value?.Series;
                        if (!string.IsNullOrWhiteSpace(mappedSeries) &&
                            string.Equals(TeacherUtils.NormalizeSubjectName(kv.Key), norm, StringComparison.OrdinalIgnoreCase))
                        {
                            return mappedSeries!.Trim();
                        }
                    }
                }
            }

            return !string.IsNullOrWhiteSpace(profile.DefaultBookSeriesId) ? profile.DefaultBookSeriesId!.Trim() : null;
        }

        public static SubjectTeachingProfileSpec GetSubjectProfile(string? subjectName)
        {
            var canonical = TeacherUtils.NormalizeSubjectName(subjectName);
            switch (canonical)
            {
                case "Toán":
                    return BuildSpec("Toán", "Tư duy toán học, hình thành khái niệm trực quan, thực hành giải toán.",
                        ("warm_up", "Khởi động", 5), ("explore", "Khám phá - Hình thành kiến thức", 12), ("practice", "Luyện tập - Thực hành", 12), ("apply", "Vận dụng - Củng cố", 6));
                case "Tiếng Việt":
                    return BuildSpec("Tiếng Việt", "Phát triển năng lực đọc hiểu, viết, nói và nghe, bồi dưỡng phẩm chất nhân văn.",
                        ("warm_up", "Khởi động", 5), ("explore", "Khám phá - Đọc hiểu", 13), ("practice", "Luyện tập", 11), ("apply", "Vận dụng", 6));
                case "Tự nhiên và Xã hội":
                    return BuildSpec("Tự nhiên và Xã hội", "Quan sát, thí nghiệm đơn giản, tìm hiểu tự nhiên - xã hội gắn thực tiễn.",
                        ("warm_up", "Khởi động", 4), ("explore", "Khám phá", 14), ("practice", "Thực hành - Thảo luận", 10), ("apply", "Vận dụng", 7));
                case "Đạo đức":
                    return BuildSpec("Đạo đức", "Xử lý tình huống thực tế, hình thành chuẩn mực hành vi và phẩm chất học sinh.",
                        ("warm_up", "Khởi động", 5), ("explore", "Khám phá", 12), ("practice", "Luyện tập", 11), ("apply", "Vận dụng", 7));
                case "Hoạt động trải nghiệm":
                    return BuildSpec("Hoạt động trải nghiệm", "Trải nghiệm tập thể, sinh hoạt chủ đề và phản hồi rèn luyện bản thân.",
                        ("warm_up", "Khởi động", 5), ("explore", "Nhận diện - Khám phá", 10), ("practice", "Thực hành trải nghiệm", 13), ("apply", "Vận dụng - Đánh giá", 7));
                default:
                    return BuildSpec(string.IsNullOrWhiteSpace(canonical) ? "Chung" : canonical, "Phát huy tính tích cực chủ động của học sinh theo CT GDPT 2018.",
                        ("warm_up", "Khởi động", 5), ("explore", "Khám phá", 12), ("practice", "Luyện tập", 12), ("apply", "Vận dụng", 6));
            }
        }

        private static SubjectTeachingProfileSpec BuildSpec(string subject, string focus, params (string Id, string Title, int Mins)[] phases)
        {
            var spec = new SubjectTeachingProfileSpec
            {
                CanonicalSubject = subject,
                DefaultTotalDuration = 35,
                PedagogyFocus = focus
            };
            foreach (var p in phases)
            {
                spec.Phases.Add(new SubjectPhaseSpec { Id = p.Id, Title = p.Title, DefaultDurationMinutes = p.Mins });
            }
            return spec;
        }
    }
}

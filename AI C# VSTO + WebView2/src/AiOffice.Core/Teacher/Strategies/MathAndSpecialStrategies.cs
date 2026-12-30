using System;
using System.Collections.Generic;
using AiOffice.Core.Teacher.Profile;

namespace AiOffice.Core.Teacher.Strategies
{
    /// <summary>
    /// Math Concept Strategy (Toán: Bài mới / Khái niệm).
    /// </summary>
    public sealed class MathConceptStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> CorePhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "khoi_dong",
                Name = "Khởi động",
                SuggestedDuration = 5,
                Description = "Tình huống thực tế hoặc trò chơi toán học dẫn dắt vào vấn đề cần giải quyết của bài mới."
            },
            new StrategyPhase
            {
                PhaseId = "kham_pha",
                Name = "Khám phá (Hình thành kiến thức mới)",
                SuggestedDuration = 15,
                Description = "Thao tác trên đồ dùng trực quan/mô hình; phân tích quy luật/công thức/thuật toán; rút ra nhận xét hoặc quy tắc toán học."
            },
            new StrategyPhase
            {
                PhaseId = "luyen_tap_co_ban",
                Name = "Hoạt động / Luyện tập cơ bản",
                SuggestedDuration = 10,
                Description = "Học sinh làm các bài tập nhận diện và vận dụng trực tiếp kiến thức vừa học (Bài 1, Bài 2 SGK)."
            },
            new StrategyPhase
            {
                PhaseId = "van_dung",
                Name = "Vận dụng và Củng cố",
                SuggestedDuration = 5,
                Description = "Giải bài toán thực tế đơn giản ứng dụng kiến thức vừa học; tổng kết bài và dặn dò."
            }
        };

        public override string Type => "concept";
        public override string Name => "Chiến lược dạy học Tiết Toán Hình thành kiến thức mới";
        public override IReadOnlyList<StrategyPhase> Phases => CorePhases;

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ quy trình 4 bước: Khởi động -> Khám phá hình thành kiến thức -> Luyện tập cơ bản -> Vận dụng.",
                "- Mọi phép tính, con số và công thức toán học phải chính xác tuyệt đối; nêu rõ từng bước tính toán mẫu.",
                "- Mô tả rõ đồ dùng trực quan (que tính, bảng trăm, hình vẽ) dùng trong phần khám phá."
            });
        }
    }

    /// <summary>
    /// Math Practice and Review Strategy (Toán: Luyện tập / Ôn tập).
    /// </summary>
    public sealed class MathPracticeStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> PracticePhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "khoi_dong",
                Name = "Khởi động",
                SuggestedDuration = 4,
                Description = "Ôn lại nhanh quy tắc, bảng tính hoặc công thức trọng tâm qua trò chơi (Ví dụ: Bắn tên, Đố bạn)."
            },
            new StrategyPhase
            {
                PhaseId = "luyen_tap_thuc_hanh",
                Name = "Luyện tập - Thực hành từng bài toán",
                SuggestedDuration = 25,
                Description = "Thực hiện tuần tự các bài tập trong SGK (tính nhẩm/đặt tính, so sánh/tìm thành phần, giải toán có lời văn, bài toán tư duy). Từng bài có chữa bài và lưu ý lỗi sai."
            },
            new StrategyPhase
            {
                PhaseId = "cung_co_van_dung",
                Name = "Củng cố và Vận dụng",
                SuggestedDuration = 6,
                Description = "Khái quát các dạng toán đã luyện tập; giao nhiệm vụ vận dụng thực tế; dặn dò chuẩn bị tiết sau."
            }
        };

        private static readonly IReadOnlyList<StrategyPhase> ReviewPhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "khoi_dong",
                Name = "Khởi động",
                SuggestedDuration = 4,
                Description = "Trò chơi khởi động ôn nhanh kiến thức, bảng tính trọng tâm của chủ đề."
            },
            new StrategyPhase
            {
                PhaseId = "he_thong_kien_thuc",
                Name = "Hệ thống hóa kiến thức cần nhớ",
                SuggestedDuration = 8,
                Description = "Giáo viên cùng học sinh hệ thống lại các quy tắc, công thức và dạng toán trọng tâm đã học."
            },
            new StrategyPhase
            {
                PhaseId = "luyen_tap_tong_hop",
                Name = "Luyện tập tổng hợp các dạng bài",
                SuggestedDuration = 18,
                Description = "Giải quyết chuỗi bài tập ôn tập phân mức độ từ cơ bản đến nâng cao kèm đáp số kiểm chứng."
            },
            new StrategyPhase
            {
                PhaseId = "cung_co_van_dung",
                Name = "Củng cố và Đánh giá",
                SuggestedDuration = 5,
                Description = "Tổng kết các lỗi dễ nhầm khi ôn tập và giao nhiệm vụ luyện thêm ở nhà."
            }
        };

        public override string Type => "practice";
        public override string Name => "Chiến lược dạy học Tiết Toán Luyện tập";
        public override IReadOnlyList<StrategyPhase> Phases => PracticePhases;

        protected override IReadOnlyList<StrategyPhase> GetBasePhasesForLessonType(string? lessonType)
        {
            if (string.Equals(lessonType, "review", StringComparison.OrdinalIgnoreCase))
            {
                return ReviewPhases;
            }
            return PracticePhases;
        }

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            var isReview = string.Equals(context?.Item?.LessonType, "review", StringComparison.OrdinalIgnoreCase);
            return string.Join("\n", new[]
            {
                isReview
                    ? "- Tuân thủ quy trình tiết Ôn tập: Khởi động -> Hệ thống hóa kiến thức -> Luyện tập tổng hợp -> Củng cố."
                    : "- Tuân thủ quy trình 3 bước: Khởi động -> Luyện tập thực hành từng bài tập -> Củng cố vận dụng.",
                "- Phải giải chi tiết từng bài tập trong SGK kèm lời giải, phép tính, đáp số chính xác 100%.",
                "- Phải phân tích phương pháp giải và lưu ý các lỗi sai thường gặp của học sinh cho từng bài tập."
            });
        }
    }

    /// <summary>
    /// Reinforcement Strategy (Tăng cường / Ôn tập phân hóa cho Toán và Tiếng Việt TC).
    /// </summary>
    public sealed class MathReinforcementStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> CorePhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "khoi_dong",
                Name = "Khởi động và Nhắc lại kiến thức",
                SuggestedDuration = 3,
                Description = "Tạo không khí học tập tích cực; nhắc lại các kiến thức trọng tâm đã học trong các tiết trước."
            },
            new StrategyPhase
            {
                PhaseId = "dinh_vi_kho_khan",
                Name = "Hệ thống hóa kiến thức và Định vị lỗi sai",
                SuggestedDuration = 7,
                Description = "Giáo viên nêu các lỗi học sinh hay mắc phải trong tuần; làm mẫu lại dạng bài hay nhầm lẫn."
            },
            new StrategyPhase
            {
                PhaseId = "luyen_tap_phan_hoa",
                Name = "Luyện tập phân hóa (Vừa sức & Nâng cao)",
                SuggestedDuration = 20,
                Description = "Chia nhóm nhiệm vụ: Nhóm cần hỗ trợ làm bài tập cơ bản củng cố kỹ năng; Nhóm khá giỏi làm bài tập phát triển tư duy, ứng dụng thực tế."
            },
            new StrategyPhase
            {
                PhaseId = "tro_choi_cung_co",
                Name = "Trò chơi củng cố và Đánh giá tiến bộ",
                SuggestedDuration = 5,
                Description = "Trò chơi học tập kiểm tra nhanh kết quả; biểu dương tinh thần cố gắng của từng học sinh."
            }
        };

        public override string Type => "reinforcement";
        public override string Name => "Chiến lược dạy học Tiết Tăng cường";
        public override IReadOnlyList<StrategyPhase> Phases => CorePhases;

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            var subj = context?.Item?.CanonicalSubject ?? "Toán";
            return string.Join("\n", new[]
            {
                "- Tuân thủ quy trình 4 bước: Khởi động -> Hệ thống hóa lỗi sai -> Luyện tập phân hóa -> Trò chơi củng cố.",
                "- Phải có 2 tuyến bài tập rõ ràng: Bài tập cơ bản (dành cho HS cần hỗ trợ) và Bài tập nâng cao/mở rộng (dành cho HS khá giỏi).",
                $"- Nội dung tăng cường môn {subj} phải bám sát những bài đã học trước đó trong tuần theo Lesson Blueprint, không lấy kiến thức tuần sau."
            });
        }
    }

    /// <summary>
    /// Science Strategy (Tự nhiên và Xã hội / Khoa học).
    /// </summary>
    public sealed class ScienceStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> CorePhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "khoi_dong",
                Name = "Khởi động",
                SuggestedDuration = 4,
                Description = "Tạo hứng thú, gợi mở vấn đề bài học qua bài hát, câu đố hoặc tình huống đời sống thực tế."
            },
            new StrategyPhase
            {
                PhaseId = "kham_pha",
                Name = "Khám phá (Quan sát và Nhận biết)",
                SuggestedDuration = 12,
                Description = "Học sinh quan sát tranh ảnh, video hoặc vật thật trong SGK; thảo luận nhóm phát hiện đặc điểm, sự vật, hiện tượng."
            },
            new StrategyPhase
            {
                PhaseId = "thuc_hanh_thao_luan",
                Name = "Thực hành và Xử lý tình huống",
                SuggestedDuration = 14,
                Description = "Học sinh đóng vai, xử lý tình huống thực tế, vẽ sơ đồ hoặc hoàn thành phiếu học tập; chia sẻ kết quả trước lớp."
            },
            new StrategyPhase
            {
                PhaseId = "van_dung",
                Name = "Vận dụng vào cuộc sống",
                SuggestedDuration = 5,
                Description = "Liên hệ hành vi thực tế bảo vệ sức khỏe, môi trường hoặc gia đình/nhà trường; cam kết hành động cụ thể."
            }
        };

        public override string Type => "discovery";
        public override string Name => "Chiến lược dạy học Tiết Tự nhiên và Xã hội / Khoa học";
        public override IReadOnlyList<StrategyPhase> Phases => CorePhases;

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ quy trình 4 bước: Khởi động -> Khám phá quan sát -> Thực hành xử lý tình huống -> Vận dụng cuộc sống.",
                "- Phải dựa trên tranh ảnh, thí nghiệm đơn giản và câu hỏi trong SGK.",
                "- Rút ra bài học hành vi cụ thể (an toàn, vệ sinh, giao tiếp, bảo vệ môi trường)."
            });
        }
    }

    /// <summary>
    /// Integrated STEM Strategy (Tích hợp STEM trong môn học).
    /// </summary>
    public sealed class StemIntegrationStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> CorePhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "dat_van_de",
                Name = "Khởi động và Xác định vấn đề thực tiễn",
                SuggestedDuration = 5,
                Description = "Giáo viên nêu tình huống thực tế đời sống; học sinh nhận diện thử thách STEM và tiêu chí sản phẩm cần đạt."
            },
            new StrategyPhase
            {
                PhaseId = "kien_thuc_nen_y_tuong",
                Name = "Nghiên cứu kiến thức nền và Đề xuất giải pháp",
                SuggestedDuration = 15,
                Description = "Vận dụng kiến thức môn học (Toán, Tự nhiên và Xã hội, Công nghệ); thảo luận nhóm phác thảo ý tưởng thiết kế sản phẩm."
            },
            new StrategyPhase
            {
                PhaseId = "lap_ban_ve_ke_hoach",
                Name = "Lập bản thiết kế và Lựa chọn vật liệu",
                SuggestedDuration = 10,
                Description = "Vẽ phác thảo mô hình/sản phẩm; lập danh sách vật liệu tái chế, đồ dùng cần chuẩn bị; phân công nhiệm vụ trong nhóm."
            },
            new StrategyPhase
            {
                PhaseId = "chia_se_phuong_an",
                Name = "Chia sẻ phương án và Chuẩn bị thực hiện",
                SuggestedDuration = 5,
                Description = "Đại diện nhóm trình bày ý tưởng thiết kế; các nhóm góp ý; giáo viên kết luận và dặn dò cho tiết chế tạo tiếp theo."
            }
        };

        public override string Type => "integrated_stem";
        public override string Name => "Chiến lược dạy học Tiết học Tích hợp STEM";
        public override IReadOnlyList<StrategyPhase> Phases => CorePhases;

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ quy trình STEM: Xác định vấn đề -> Nghiên cứu kiến thức nền -> Lập bản thiết kế -> Chia sẻ phương án.",
                "- Phải nêu rõ tiêu chí của sản phẩm STEM (kích thước, tính năng, vật liệu thân thiện).",
                "- Tách biệt rõ phần tiết môn học chính với phần tích hợp STEM (ví dụ TNXH T2 kết hợp STEM T1)."
            });
        }
    }

    /// <summary>
    /// Experiential Activities Strategy (Hoạt động trải nghiệm - HĐTN).
    /// Supports flag_ceremony, class_meeting, and thematic_activity.
    /// </summary>
    public sealed class ActivityHdTnStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> FlagCeremonyPhases = new[]
        {
            new StrategyPhase { PhaseId = "nghi_le", Name = "Nghi lễ chào cờ", SuggestedDuration = 10, Description = "Hát Quốc ca, Đội ca, nghe nhận xét thi đua toàn trường." },
            new StrategyPhase { PhaseId = "sinh_hoat_chu_de", Name = "Sinh hoạt chủ đề dưới cờ", SuggestedDuration = 20, Description = "Xem tiểu phẩm/văn nghệ hoặc nghe báo cáo chuyên đề theo kế hoạch nhà trường." },
            new StrategyPhase { PhaseId = "tong_ket_nhiem_vu", Name = "Tổng kết và Nhận nhiệm vụ tuần mới", SuggestedDuration = 5, Description = "Ghi nhớ các trọng tâm hành động trong tuần." }
        };

        private static readonly IReadOnlyList<StrategyPhase> ClassMeetingPhases = new[]
        {
            new StrategyPhase { PhaseId = "khoi_dong", Name = "Khởi động", SuggestedDuration = 3, Description = "Hát tập thể hoặc trò chơi vui vẻ đầu tiết sinh hoạt." },
            new StrategyPhase { PhaseId = "so_ket_tuan", Name = "Sơ kết hoạt động trong tuần", SuggestedDuration = 15, Description = "Ban cán sự lớp báo cáo tình hình học tập, nề nếp; học sinh đóng góp ý kiến; GVCN nhận xét biểu dương." },
            new StrategyPhase { PhaseId = "ke_hoach_tuan_toi", Name = "Xây dựng kế hoạch tuần tới", SuggestedDuration = 12, Description = "Thảo luận mục tiêu tuần mới; phân công nhiệm vụ cho các tổ/cá nhân." },
            new StrategyPhase { PhaseId = "sinh_hoat_chuyen_de", Name = "Sinh hoạt văn nghệ / Trò chơi gắn kết", SuggestedDuration = 5, Description = "Hoạt động tập thể tạo tinh thần đoàn kết trong lớp." }
        };

        private static readonly IReadOnlyList<StrategyPhase> ThematicPhases = new[]
        {
            new StrategyPhase { PhaseId = "khoi_dong", Name = "Khởi động", SuggestedDuration = 4, Description = "Hoạt động trải nghiệm cảm xúc hoặc trò chơi kết nối chủ đề." },
            new StrategyPhase { PhaseId = "kham_pha", Name = "Khám phá chủ đề trải nghiệm", SuggestedDuration = 12, Description = "Chia sẻ cảm xúc, hành vi qua tranh ảnh, tình huống." },
            new StrategyPhase { PhaseId = "thuc_hanh_trai_nghiem", Name = "Thực hành trải nghiệm", SuggestedDuration = 14, Description = "Thực hiện hành động cụ thể, làm sản phẩm hoặc xử lý tình huống nhóm." },
            new StrategyPhase { PhaseId = "chia_se_cam_nghi", Name = "Chia sẻ cảm nghĩ và Vận dụng", SuggestedDuration = 5, Description = "Bày tỏ cảm nhận, cam kết thực hiện việc tốt trong gia đình và trường lớp." }
        };

        public override string Type => "thematic_activity";
        public override string Name => "Chiến lược dạy học Hoạt động trải nghiệm";
        public override IReadOnlyList<StrategyPhase> Phases => ThematicPhases;

        protected override IReadOnlyList<StrategyPhase> GetBasePhasesForLessonType(string? lessonType)
        {
            if (string.Equals(lessonType, "flag_ceremony", StringComparison.OrdinalIgnoreCase))
            {
                return FlagCeremonyPhases;
            }
            if (string.Equals(lessonType, "class_meeting", StringComparison.OrdinalIgnoreCase))
            {
                return ClassMeetingPhases;
            }
            return ThematicPhases;
        }

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ đặc trưng của Hoạt động trải nghiệm: Trực tiếp tham gia -> Khám phá cảm xúc -> Thực hành hành vi -> Chia sẻ cam kết.",
                "- Tránh biến thành tiết dạy lý thuyết; chú trọng vào cảm xúc, thái độ, kỹ năng sống và hành vi thực tiễn của học sinh."
            });
        }
    }

    /// <summary>
    /// Library Strategy (Tiết Thư viện: Hoạt động đọc sách / Chuẩn bị).
    /// </summary>
    public sealed class LibraryStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> PreparationPhases = new[]
        {
            new StrategyPhase { PhaseId = "khoi_dong", Name = "Khởi động và Giới thiệu không gian thư viện", SuggestedDuration = 5, Description = "Tạo sự hào hứng với thế giới sách; giới thiệu nội quy thư viện." },
            new StrategyPhase { PhaseId = "huong_dan_chon_sach", Name = "Hướng dẫn chọn sách theo mã màu/chủ đề", SuggestedDuration = 15, Description = "Giáo viên hướng dẫn cách tìm sách theo trình độ đọc và sở thích; cách giữ gìn sách cẩn thận." },
            new StrategyPhase { PhaseId = "thuc_hanh_tim_sach", Name = "Thực hành tìm sách và Trưng bày", SuggestedDuration = 10, Description = "Học sinh thực hành chọn sách và sắp xếp sách đúng vị trí trên kệ." },
            new StrategyPhase { PhaseId = "cung_co", Name = "Củng cố và Dặn dò", SuggestedDuration = 5, Description = "Nhắc lại quy ước mượn trả sách; dặn dò cho tiết đọc tuần sau." }
        };

        private static readonly IReadOnlyList<StrategyPhase> ReadingActivityPhases = new[]
        {
            new StrategyPhase { PhaseId = "khoi_dong", Name = "Khởi động và Giới thiệu cuốn sách", SuggestedDuration = 5, Description = "Giới thiệu cuốn sách hay trong tuần qua trang bìa, tựa đề, tranh minh họa." },
            new StrategyPhase { PhaseId = "doc_mau", Name = "Đọc mẫu hoặc Đọc cùng nhau", SuggestedDuration = 10, Description = "Giáo viên đọc diễn cảm đoạn trích hấp dẫn; học sinh lắng nghe và dự đoán diễn biến." },
            new StrategyPhase { PhaseId = "doc_ca_nhan_nhom", Name = "Học sinh đọc cá nhân hoặc theo cặp", SuggestedDuration = 15, Description = "Học sinh say sưa đọc cuốn sách mình đã chọn; giáo viên đến hỗ trợ học sinh đọc chậm." },
            new StrategyPhase { PhaseId = "chia_se_cam_nhan", Name = "Chia sẻ cảm nhận về trang sách", SuggestedDuration = 5, Description = "Học sinh kể lại nhân vật hoặc chi tiết mình thích nhất; vẽ hoặc viết cảm nghĩ ngắn." }
        };

        public override string Type => "library_activity";
        public override string Name => "Chiến lược dạy học Tiết Thư viện";
        public override IReadOnlyList<StrategyPhase> Phases => ReadingActivityPhases;

        protected override IReadOnlyList<StrategyPhase> GetBasePhasesForLessonType(string? lessonType)
        {
            if (string.Equals(lessonType, "library_preparation", StringComparison.OrdinalIgnoreCase))
            {
                return PreparationPhases;
            }
            return ReadingActivityPhases;
        }

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ quy trình tiết thư viện: Giới thiệu -> Đọc tương tác -> Đọc cá nhân/nhóm -> Chia sẻ cảm nhận.",
                "- Xây dựng thói quen đọc sách tích cực, kỹ năng chọn sách và giữ gìn sách cẩn thận."
            });
        }
    }

    /// <summary>
    /// Moral Education Strategy (Đạo đức: Khám phá chuẩn mực / Thực hành hành vi).
    /// </summary>
    public sealed class MoralEducationStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> DiscoveryPhases = new[]
        {
            new StrategyPhase { PhaseId = "khoi_dong", Name = "Khởi động", SuggestedDuration = 5, Description = "Bài hát, kể chuyện ngắn hoặc tình huống đạo đức tạo cảm xúc tích cực." },
            new StrategyPhase { PhaseId = "kham_pha", Name = "Khám phá chuẩn mực hành vi", SuggestedDuration = 12, Description = "Phân tích hành vi nhân vật trong tranh/truyện SGK, nhận diện chuẩn mực hành vi đạo đức." },
            new StrategyPhase { PhaseId = "luyen_tap", Name = "Luyện tập - Xử lý tình huống", SuggestedDuration = 11, Description = "Bày tỏ ý kiến đồng tình/không đồng tình, sắm vai xử lý tình huống đạo đức." },
            new StrategyPhase { PhaseId = "van_dung", Name = "Vận dụng và Cam kết hành động", SuggestedDuration = 7, Description = "Cam kết thực hiện hành vi chuẩn mực trong đời sống thường ngày ở gia đình và trường lớp." }
        };

        private static readonly IReadOnlyList<StrategyPhase> PracticePhases = new[]
        {
            new StrategyPhase { PhaseId = "khoi_dong", Name = "Khởi động", SuggestedDuration = 4, Description = "Ôn lại bài học hành vi đã khám phá qua tình huống ngắn." },
            new StrategyPhase { PhaseId = "luyen_tap_sam_vai", Name = "Thực hành xử lý tình huống và Sắm vai", SuggestedDuration = 16, Description = "Thảo luận nhóm đưa ra phương án ứng xử phù hợp và đóng vai minh họa." },
            new StrategyPhase { PhaseId = "lien_he_ban_than", Name = "Liên hệ và Chia sẻ việc làm tốt", SuggestedDuration = 10, Description = "Học sinh chia sẻ kinh nghiệm thực hiện hành vi tốt và nhận xét lẫn nhau." },
            new StrategyPhase { PhaseId = "van_dung", Name = "Vận dụng và Tự đánh giá", SuggestedDuration = 5, Description = "Lập kế hoạch rèn luyện hành vi đạo đức cá nhân trong tuần." }
        };

        public override string Type => "moral_discovery";
        public override string Name => "Chiến lược dạy học Tiết Đạo đức";
        public override IReadOnlyList<StrategyPhase> Phases => DiscoveryPhases;

        protected override IReadOnlyList<StrategyPhase> GetBasePhasesForLessonType(string? lessonType)
        {
            if (string.Equals(lessonType, "moral_practice", StringComparison.OrdinalIgnoreCase))
            {
                return PracticePhases;
            }
            return DiscoveryPhases;
        }

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ đặc trưng môn Đạo đức: Nhận thức chuẩn mực -> Bày tỏ thái độ -> Sắm vai xử lý tình huống -> Cam kết hành vi.",
                "- Tôn trọng cảm xúc, ý kiến học sinh; gắn tình huống gần gũi gia đình, bạn bè, thầy cô."
            });
        }
    }

    /// <summary>
    /// Technology Education Strategy (Công nghệ: Khám phá / Thực hành).
    /// </summary>
    public sealed class TechnologyEducationStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> CorePhases = new[]
        {
            new StrategyPhase { PhaseId = "khoi_dong", Name = "Khởi động", SuggestedDuration = 5, Description = "Quan sát sản phẩm mẫu hoặc tình huống sử dụng đồ dùng công nghệ quen thuộc." },
            new StrategyPhase { PhaseId = "kham_pha", Name = "Khám phá cấu tạo và Quy trình", SuggestedDuration = 12, Description = "Tìm hiểu bộ phận, vật liệu, công dụng và các bước thực hiện an toàn theo SGK." },
            new StrategyPhase { PhaseId = "thuc_hanh", Name = "Thực hành lắp ghép / chế tạo / sử dụng", SuggestedDuration = 12, Description = "Học sinh thao tác thực hành theo nhóm hoặc cá nhân bảo đảm an toàn dụng cụ." },
            new StrategyPhase { PhaseId = "van_dung", Name = "Trưng bày sản phẩm và Vận dụng", SuggestedDuration = 6, Description = "Giới thiệu sản phẩm, nhận xét theo tiêu chí kỹ thuật và liên hệ sử dụng an toàn ở nhà." }
        };

        public override string Type => "technology_discovery";
        public override string Name => "Chiến lược dạy học Tiết Công nghệ";
        public override IReadOnlyList<StrategyPhase> Phases => CorePhases;

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ quy trình môn Công nghệ: Khởi động -> Khám phá cấu tạo/quy trình -> Thực hành thao tác -> Đánh giá sản phẩm & an toàn.",
                "- Nhấn mạnh quy tắc an toàn khi sử dụng dụng cụ, thiết bị công nghệ phù hợp lứa tuổi tiểu học."
            });
        }
    }

    /// <summary>
    /// Profile-backed fallback strategy for subjects not matched by specialized strategies.
    /// </summary>
    public sealed class GeneralFallbackStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> CorePhases = new[]
        {
            new StrategyPhase { PhaseId = "khoi_dong", Name = "Khởi động", SuggestedDuration = 5, Description = "Kết nối bài học, tạo tâm thế tích cực cho học sinh." },
            new StrategyPhase { PhaseId = "kham_pha", Name = "Khám phá (Hình thành kiến thức mới)", SuggestedDuration = 12, Description = "Nghiên cứu tài liệu SGK, hình thành kiến thức và kỹ năng mới." },
            new StrategyPhase { PhaseId = "luyen_tap", Name = "Luyện tập - Thực hành", SuggestedDuration = 12, Description = "Củng cố kiến thức qua bài tập và thực hành theo nội dung SGK." },
            new StrategyPhase { PhaseId = "van_dung", Name = "Vận dụng", SuggestedDuration = 6, Description = "Liên hệ thực tiễn và mở rộng hiểu biết." }
        };

        public override string Type => "concept";
        public override string Name => "Chiến lược dạy học Tiêu chuẩn GDPT 2018";
        public override IReadOnlyList<StrategyPhase> Phases => CorePhases;

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            var subjSpec = context?.SubjectProfile ?? TeachingProfileService.GetSubjectProfile(context?.Item?.CanonicalSubject);
            return string.Join("\n", new[]
            {
                $"- Bám sát yêu cầu cần đạt môn {subjSpec.CanonicalSubject} theo Chương trình GDPT 2018.",
                $"- Định hướng sư phạm: {subjSpec.PedagogyFocus}",
                "- Cụ thể hóa hành động giáo viên, hành động học sinh, câu hỏi gợi mở và sản phẩm học tập."
            });
        }
    }
}

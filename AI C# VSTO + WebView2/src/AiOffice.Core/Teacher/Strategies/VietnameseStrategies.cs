using System;
using System.Collections.Generic;

namespace AiOffice.Core.Teacher.Strategies
{
    /// <summary>
    /// Reading Strategy (Tiếng Việt: Đọc / Luyện đọc).
    /// </summary>
    public sealed class ReadingStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> CorePhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "khoi_dong",
                Name = "Khởi động",
                SuggestedDuration = 5,
                Description = "Tạo hứng thú, kết nối trải nghiệm thực tế với chủ đề bài đọc qua tranh ảnh, câu đố hoặc bài hát."
            },
            new StrategyPhase
            {
                PhaseId = "kham_pha_luyen_doc",
                Name = "Khám phá và Luyện đọc đúng",
                SuggestedDuration = 12,
                Description = "Giáo viên đọc mẫu diễn cảm; hướng dẫn chia đoạn; luyện phát âm từ khó/dễ lẫn; luyện đọc câu dài/ngắt nghỉ."
            },
            new StrategyPhase
            {
                PhaseId = "tim_hieu_bai",
                Name = "Tìm hiểu bài đọc",
                SuggestedDuration = 10,
                Description = "Tổ chức học sinh trả lời các câu hỏi trong SGK; giải nghĩa từ ngữ; rút ra nội dung chính và ý nghĩa bài đọc."
            },
            new StrategyPhase
            {
                PhaseId = "luyen_doc_lai",
                Name = "Luyện đọc lại và Đọc diễn cảm",
                SuggestedDuration = 5,
                Description = "Hướng dẫn giọng đọc phù hợp với từng đoạn/nhân vật; học sinh luyện đọc theo cặp hoặc nhóm; thi đọc trước lớp."
            },
            new StrategyPhase
            {
                PhaseId = "van_dung",
                Name = "Vận dụng và Củng cố",
                SuggestedDuration = 3,
                Description = "Liên hệ thực tế bản thân; nêu cảm xúc sau bài học; dặn dò chuẩn bị cho tiết học sau."
            }
        };

        private static readonly IReadOnlyList<StrategyPhase> ReadingPracticePhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "khoi_dong",
                Name = "Khởi động",
                SuggestedDuration = 4,
                Description = "Khởi động ngắn ôn lại tên bài đọc và cảm xúc ban đầu của học sinh."
            },
            new StrategyPhase
            {
                PhaseId = "luyen_doc_dung",
                Name = "Luyện đọc đúng từ khó và câu dài",
                SuggestedDuration = 12,
                Description = "Tập trung rèn phát âm chính xác từ khó, cách ngắt nghỉ nhịp thơ/văn cho học sinh đọc chậm."
            },
            new StrategyPhase
            {
                PhaseId = "luyen_doc_dien_cam",
                Name = "Luyện đọc diễn cảm theo nhóm/phân vai",
                SuggestedDuration = 13,
                Description = "Tổ chức đọc nối tiếp, đọc phân vai theo nhóm, kết hợp hỏi nhanh nội dung chính đoạn đọc."
            },
            new StrategyPhase
            {
                PhaseId = "van_dung_cung_co",
                Name = "Vận dụng và Củng cố",
                SuggestedDuration = 6,
                Description = "Thi đọc trước lớp, nhận xét tiến bộ và giao nhiệm vụ luyện đọc thêm ở nhà."
            }
        };

        public override string Type => "reading";
        public override string Name => "Chiến lược dạy học Tiết Đọc";
        public override IReadOnlyList<StrategyPhase> Phases => CorePhases;

        protected override IReadOnlyList<StrategyPhase> GetBasePhasesForLessonType(string? lessonType)
        {
            if (string.Equals(lessonType, "reading_practice", StringComparison.OrdinalIgnoreCase))
            {
                return ReadingPracticePhases;
            }
            return CorePhases;
        }

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ quy trình 5 bước của tiết Đọc: Khởi động -> Khám phá & Luyện đọc đúng -> Tìm hiểu bài -> Luyện đọc lại -> Vận dụng.",
                "- Phải chỉ định rõ đoạn đọc, các từ ngữ khó phát âm, câu dài cần ngắt nghỉ hơi theo ngữ liệu SGK.",
                "- Câu hỏi tìm hiểu bài phải bám sát câu hỏi trong SGK hoặc ngữ liệu đính kèm, không sáng tác câu hỏi tùy tiện.",
                "- Cụ thể hóa lời nói của giáo viên và câu trả lời dự kiến của học sinh; tuyệt đối không dùng câu mơ hồ chung chung."
            });
        }
    }

    /// <summary>
    /// Spelling Listen-Write Strategy (Tiếng Việt: Nghe - viết / Chính tả).
    /// </summary>
    public sealed class SpellingStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> CorePhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "khoi_dong",
                Name = "Khởi động",
                SuggestedDuration = 3,
                Description = "Tạo tâm thế học tập qua trò chơi khởi động hoặc hát/đọc vần ngắn liên quan đến bài viết."
            },
            new StrategyPhase
            {
                PhaseId = "chuan_bi_viet",
                Name = "Chuẩn bị viết (Tìm hiểu đoạn viết)",
                SuggestedDuration = 7,
                Description = "Giáo viên đọc mẫu đoạn viết; học sinh đọc lại; tìm hiểu nội dung đoạn viết, số dòng, cách trình bày thơ hoặc văn xuôi."
            },
            new StrategyPhase
            {
                PhaseId = "luyen_tu_kho",
                Name = "Luyện viết từ khó và phân tích âm vần",
                SuggestedDuration = 5,
                Description = "Học sinh tìm và nêu từ ngữ dễ viết sai (dấu thanh, phụ âm đầu, vần khó); luyện viết vào bảng con hoặc nháp."
            },
            new StrategyPhase
            {
                PhaseId = "nghe_viet",
                Name = "Nghe - viết bài chính tả",
                SuggestedDuration = 12,
                Description = "Giáo viên đọc từng cụm từ/dòng thơ rõ ràng, tốc độ vừa phải; học sinh lắng nghe và viết vào vở; nhắc nhở tư thế ngồi viết."
            },
            new StrategyPhase
            {
                PhaseId = "soat_loi",
                Name = "Soát lỗi và sửa lỗi",
                SuggestedDuration = 4,
                Description = "Giáo viên đọc lại toàn bài cho học sinh soát; học sinh đổi vở chéo nhau hoặc tự soát đối chiếu SGK; thống kê và chữa lỗi phổ biến."
            },
            new StrategyPhase
            {
                PhaseId = "bai_tap_chinh_ta",
                Name = "Bài tập chính tả và Vận dụng",
                SuggestedDuration = 4,
                Description = "Làm bài tập phân biệt chính tả theo SGK (ví dụ phân biệt c/k, ch/tr, s/x, dấu hỏi/ngã); củng cố bài học."
            }
        };

        public override string Type => "spelling_listen_write";
        public override string Name => "Chiến lược dạy học Tiết Chính tả (Nghe - viết)";
        public override IReadOnlyList<StrategyPhase> Phases => CorePhases;

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ quy trình 6 bước chính tả: Khởi động -> Tìm hiểu đoạn viết -> Luyện từ khó -> Nghe - viết -> Soát lỗi -> Bài tập chính tả.",
                "- Phải trích dẫn chính xác đoạn thơ hoặc đoạn văn cần nghe-viết từ SGK.",
                "- Nêu rõ các từ khó cần phân tích cấu tạo âm vần (phụ âm đầu, vần, thanh điệu) và viết bảng con.",
                "- Hướng dẫn quy cách trình bày (lùi ô, chữ đầu dòng viết hoa, dấu câu) và có bài tập chính tả bổ trợ."
            });
        }
    }

    /// <summary>
    /// Vocabulary and Grammar Strategy (Tiếng Việt: Luyện từ và câu).
    /// </summary>
    public sealed class VocabularyGrammarStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> CorePhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "khoi_dong",
                Name = "Khởi động",
                SuggestedDuration = 4,
                Description = "Trò chơi ngôn ngữ hoặc đố vui kết nối vốn từ hiện có của học sinh với chủ điểm bài học."
            },
            new StrategyPhase
            {
                PhaseId = "nhan_dien_ngu_lieu",
                Name = "Khám phá ngữ liệu và Nhận diện hiện tượng",
                SuggestedDuration = 10,
                Description = "Đọc ngữ liệu mẫu trong SGK; phân tích đặc điểm từ ngữ/câu; rút ra ghi nhớ hoặc quy tắc ngữ pháp."
            },
            new StrategyPhase
            {
                PhaseId = "luyen_tap_thuc_hanh",
                Name = "Luyện tập thực hành",
                SuggestedDuration = 16,
                Description = "Giải quyết các bài tập trong SGK (tìm từ, phân loại từ, đặt câu, dùng từ đúng ngữ cảnh) qua làm việc cá nhân, cặp, nhóm."
            },
            new StrategyPhase
            {
                PhaseId = "van_dung_cung_co",
                Name = "Vận dụng và Củng cố",
                SuggestedDuration = 5,
                Description = "Đặt câu với từ vừa học áp dụng vào tình huống giao tiếp thực tế; tổng kết nội dung tiết học."
            }
        };

        public override string Type => "vocabulary_grammar";
        public override string Name => "Chiến lược dạy học Tiết Luyện từ và câu";
        public override IReadOnlyList<StrategyPhase> Phases => CorePhases;

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ quy trình 4 bước: Khởi động -> Khám phá ngữ liệu -> Luyện tập thực hành -> Vận dụng củng cố.",
                "- Liệt kê cụ thể từng bài tập từ SGK kèm đáp án mẫu và hướng dẫn sửa lỗi phổ biến.",
                "- Khuyến khích học sinh đặt câu sáng tạo, vận dụng từ ngữ vào giao tiếp hàng ngày."
            });
        }
    }

    /// <summary>
    /// Writing Strategy (Tiếng Việt: Viết đoạn / Tập làm văn).
    /// </summary>
    public sealed class WritingStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> CorePhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "khoi_dong",
                Name = "Khởi động",
                SuggestedDuration = 3,
                Description = "Khơi gợi cảm xúc, vốn sống của học sinh về chủ đề viết bằng hình ảnh, câu hỏi gợi mở."
            },
            new StrategyPhase
            {
                PhaseId = "phan_tich_yeu_cau",
                Name = "Tìm hiểu yêu cầu và Phân tích mẫu",
                SuggestedDuration = 8,
                Description = "Đọc đề bài và gợi ý trong SGK; phân tích đoạn văn mẫu hoặc các câu hỏi gợi ý; xác định bố cục đoạn văn."
            },
            new StrategyPhase
            {
                PhaseId = "lap_y_viet_nhap",
                Name = "Lập ý và Viết đoạn văn",
                SuggestedDuration = 12,
                Description = "Học sinh lập dàn ý vắn tắt; viết đoạn văn vào vở nháp hoặc phiếu học tập; giáo viên quan sát hỗ trợ học sinh gặp khó khăn."
            },
            new StrategyPhase
            {
                PhaseId = "chia_se_gop_y",
                Name = "Chia sẻ và Góp ý sản phẩm",
                SuggestedDuration = 8,
                Description = "Một số học sinh đọc đoạn văn trước lớp; giáo viên và học sinh nhận xét theo các tiêu chí (đúng chủ đề, câu văn mạch lạc, dùng từ hay)."
            },
            new StrategyPhase
            {
                PhaseId = "chinh_sua_hoan_thien",
                Name = "Chỉnh sửa và Củng cố",
                SuggestedDuration = 4,
                Description = "Học sinh tự sửa chữa lỗi câu, dùng từ, chính tả trong bài của mình; giáo viên dặn dò hoàn thiện bài viết."
            }
        };

        public override string Type => "writing";
        public override string Name => "Chiến lược dạy học Tiết Viết đoạn / Tập làm văn";
        public override IReadOnlyList<StrategyPhase> Phases => CorePhases;

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ quy trình 5 bước: Khởi động -> Phân tích mẫu -> Lập ý & Viết nháp -> Chia sẻ góp ý -> Chỉnh sửa hoàn thiện.",
                "- Cung cấp hệ thống câu hỏi gợi ý chi tiết để học sinh dễ hình thành đoạn văn.",
                "- Nêu rõ tiêu chí nhận xét đánh giá bài viết (nội dung, câu từ, diễn đạt, sáng tạo)."
            });
        }
    }

    /// <summary>
    /// Speaking and Listening Strategy (Tiếng Việt: Nói và nghe).
    /// </summary>
    public sealed class SpeakingListeningStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> CorePhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "khoi_dong",
                Name = "Khởi động",
                SuggestedDuration = 4,
                Description = "Khơi gợi tình huống giao tiếp hoặc tranh ảnh chủ đề dẫn dắt vào hoạt động nói và nghe."
            },
            new StrategyPhase
            {
                PhaseId = "chuan_bi_noi_nghe",
                Name = "Tìm hiểu yêu cầu và Chuẩn bị nội dung nói",
                SuggestedDuration = 10,
                Description = "Xác định đối tượng giao tiếp, nội dung trọng tâm theo gợi ý SGK và tiêu chí lắng nghe tôn trọng bạn."
            },
            new StrategyPhase
            {
                PhaseId = "thuc_hanh_noi_nghe",
                Name = "Thực hành nói và nghe theo cặp/nhóm",
                SuggestedDuration = 15,
                Description = "Học sinh luyện nói theo nhóm đôi và trình bày trước lớp; bạn lắng nghe, đặt câu hỏi phản hồi tích cực."
            },
            new StrategyPhase
            {
                PhaseId = "van_dung",
                Name = "Đánh giá và Vận dụng giao tiếp",
                SuggestedDuration = 6,
                Description = "Nhận xét kỹ năng diễn đạt, cử chỉ, thái độ lắng nghe; vận dụng giao tiếp lịch sự trong gia đình, lớp học."
            }
        };

        public override string Type => "speaking_listening";
        public override string Name => "Chiến lược dạy học Tiết Nói và nghe";
        public override IReadOnlyList<StrategyPhase> Phases => CorePhases;

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ quy trình tiết Nói và nghe: Khởi động -> Chuẩn bị nội dung -> Thực hành nói-nghe tương tác -> Đánh giá vận dụng.",
                "- Nêu rõ mẫu câu giao tiếp, tiêu chí trình bày rõ ràng và cách học sinh lắng nghe, phản hồi bạn."
            });
        }
    }

    /// <summary>
    /// Storytelling Strategy (Tiếng Việt: Kể chuyện).
    /// </summary>
    public sealed class StorytellingStrategy : LessonStrategyBase
    {
        private static readonly IReadOnlyList<StrategyPhase> CorePhases = new[]
        {
            new StrategyPhase
            {
                PhaseId = "khoi_dong",
                Name = "Khởi động",
                SuggestedDuration = 4,
                Description = "Quan sát tranh bìa hoặc nghe câu đố giới thiệu nhân vật câu chuyện."
            },
            new StrategyPhase
            {
                PhaseId = "nghe_ke_mau",
                Name = "Nghe kể mẫu và Tìm hiểu trình tự câu chuyện",
                SuggestedDuration = 10,
                Description = "Giáo viên kể chuyện kết hợp tranh minh họa SGK; học sinh ghi nhớ sự việc chính theo từng tranh."
            },
            new StrategyPhase
            {
                PhaseId = "thuc_hanh_ke_chuyen",
                Name = "Thực hành kể từng đoạn và kể toàn bộ câu chuyện",
                SuggestedDuration = 15,
                Description = "Học sinh kể theo nhóm, phân vai nhân vật; thi kể trước lớp kết hợp ngữ điệu biểu cảm."
            },
            new StrategyPhase
            {
                PhaseId = "y_nghia_van_dung",
                Name = "Rút ra ý nghĩa và Vận dụng",
                SuggestedDuration = 6,
                Description = "Trao đổi bài học rút ra từ câu chuyện; liên hệ hành vi tốt của bản thân."
            }
        };

        public override string Type => "storytelling";
        public override string Name => "Chiến lược dạy học Tiết Kể chuyện";
        public override IReadOnlyList<StrategyPhase> Phases => CorePhases;

        public override string BuildPromptGuidelines(StrategyPromptContext? context = null)
        {
            return string.Join("\n", new[]
            {
                "- Tuân thủ quy trình tiết Kể chuyện: Khởi động -> Nghe kể mẫu & phân tích tranh -> Thực hành kể theo tranh/phân vai -> Rút ra ý nghĩa.",
                "- Chỉ rõ nhân vật, diễn biến từng tranh/đoạn trong SGK và lời thoại gợi ý để học sinh nhập vai sinh động."
            });
        }
    }
}

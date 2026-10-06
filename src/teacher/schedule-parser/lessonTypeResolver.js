"use strict";

/**
 * Normalizes unicode text for robust classification matching.
 */
function clean(str) {
  if (!str || typeof str !== "string") return "";
  return str.normalize("NFC").toLowerCase().trim();
}

/**
 * Resolves detailed lesson type and component type based on pedagogical features.
 * Fully extensible and returns reasoning with confidence score.
 */
function resolveLessonType({
  canonicalSubject = "",
  originalSubject = "",
  lessonTitle = "",
  originalLessonTitle = "",
  lessonPart = "",
  tags = [],
  rawAdjustment = "",
  isSpecialist = false
} = {}) {
  const normSubj = clean(canonicalSubject || originalSubject);
  const normTitle = clean(lessonTitle || originalLessonTitle);
  const normAdj = clean(rawAdjustment);
  const isTC = tags.includes("TC") || /tc|tăng\s*cường/i.test(originalSubject) || /luyện\s*đọc|luyện\s*viết|luyện\s*tập\s*chung/i.test(normTitle);

  // 0. Specialist skip
  if (isSpecialist) {
    return {
      lessonType: "specialist_skip",
      componentType: "specialist",
      confidence: 1.0,
      reason: "Tiết học do giáo viên bộ môn phụ trách",
      evidence: { originalSubject, originalLessonTitle }
    };
  }

  // 1. Hoạt động trải nghiệm (HĐTN)
  if (normSubj === "hđtn" || normSubj.includes("hoạt động trải nghiệm")) {
    if (/dưới\s*cờ|chào\s*cờ/i.test(normTitle)) {
      return {
        lessonType: "flag_ceremony",
        componentType: "ceremony",
        confidence: 0.98,
        reason: "Sinh hoạt dưới cờ đầu tuần",
        evidence: { keyword: "dưới cờ" }
      };
    }
    if (/sinh\s*hoạt\s*lớp|shl/i.test(normTitle)) {
      return {
        lessonType: "class_meeting",
        componentType: "homeroom_review",
        confidence: 0.98,
        reason: "Sinh hoạt lớp cuối tuần",
        evidence: { keyword: "sinh hoạt lớp" }
      };
    }
    if (/hđtcđ|chủ\s*đề|hoạt\s*động\s*giáo\s*dục\s*theo\s*chủ\s*đề/i.test(normTitle)) {
      return {
        lessonType: "thematic_activity",
        componentType: "thematic",
        confidence: 0.95,
        reason: "Hoạt động giáo dục theo chủ đề trải nghiệm",
        evidence: { keyword: "chủ đề" }
      };
    }
    return {
      lessonType: "thematic_activity",
      componentType: "thematic",
      confidence: 0.85,
      reason: "Hoạt động trải nghiệm tổng quát",
      evidence: { normTitle }
    };
  }

  // 2. Thư viện
  if (normSubj === "thư viện" || /thư\s*viện/i.test(normTitle)) {
    if (/chuẩn\s*bị/i.test(normTitle)) {
      return {
        lessonType: "library_preparation",
        componentType: "library_prep",
        confidence: 0.98,
        reason: "Tiết chuẩn bị hoặc công tác thư viện",
        evidence: { keyword: "chuẩn bị thư viện" }
      };
    }
    return {
      lessonType: "library_activity",
      componentType: "reading_session",
      confidence: 0.95,
      reason: "Tiết đọc sách thư viện",
      evidence: { keyword: "thư viện" }
    };
  }

  // 3. Tiếng Việt
  if (normSubj === "tiếng việt" || normSubj === "t.việt") {
    // 3a. Nghe - viết / Chính tả
    if (/nghe\s*[-–—:]?\s*viết|chính\s*tả/i.test(normTitle) || /nghe\s*[-–—:]?\s*viết/i.test(originalLessonTitle)) {
      return {
        lessonType: "spelling_listen_write",
        componentType: "orthography",
        confidence: 0.98,
        reason: "Tiết chính tả: nghe - viết",
        evidence: { keyword: "nghe-viết" }
      };
    }

    // 3b. Luyện từ và câu / Từ ngữ / Câu
    if (/từ\s*ngữ|luyện\s*từ|câu\s*giới\s*thiệu|dấu\s*câu|từ\s*chỉ\s*sự\s*vật|từ\s*chỉ\s*hoạt\s*động/i.test(normTitle) || (lessonPart === "T3" && !normTitle.includes("đọc"))) {
      return {
        lessonType: "vocabulary_grammar",
        componentType: "language_skills",
        confidence: 0.95,
        reason: "Luyện từ và câu / ngữ pháp và từ vựng",
        evidence: { keyword: "từ ngữ / câu" }
      };
    }

    // 3c. Luyện viết / Viết tin nhắn / Viết đoạn văn
    if (/lt\s*:\s*viết|viết\s*tin\s*nhắn|viết\s*đoạn|luyện\s*viết|tập\s*làm\s*văn/i.test(normTitle) || lessonPart === "T4") {
      return {
        lessonType: "writing",
        componentType: "composition",
        confidence: 0.95,
        reason: "Luyện tập viết / luyện viết đoạn văn hoặc tin nhắn",
        evidence: { keyword: "viết" }
      };
    }

    // 3d. Tiếng Việt Tăng Cường: Luyện đọc
    if (isTC) {
      if (/luyện\s*đọc/i.test(normTitle)) {
        return {
          lessonType: "reading_practice",
          componentType: "reinforcement_reading",
          confidence: 0.95,
          reason: "Tiết tăng cường: Luyện đọc củng cố bài đọc chính khóa",
          evidence: { tag: "TC", keyword: "luyện đọc" }
        };
      }
      return {
        lessonType: "reinforcement",
        componentType: "reinforcement_vietnamese",
        confidence: 0.90,
        reason: "Tiết tăng cường môn Tiếng Việt",
        evidence: { tag: "TC" }
      };
    }

    // 3e. Tiết đọc chính khóa (T1, T2 hoặc bài đọc)
    if (lessonPart === "T1" || lessonPart === "T2" || !lessonPart) {
      return {
        lessonType: "reading",
        componentType: "reading_comprehension",
        confidence: 0.92,
        reason: "Tiết đọc hiểu văn bản Tiếng Việt chính khóa",
        evidence: { lessonPart: lessonPart || "T1/T2" }
      };
    }

    return {
      lessonType: "reading",
      componentType: "reading_general",
      confidence: 0.85,
      reason: "Tiết Tiếng Việt tổng quát",
      evidence: {}
    };
  }

  // 4. Toán
  if (normSubj === "toán") {
    if (isTC || /luyện\s*tập\s*chung/i.test(normTitle)) {
      return {
        lessonType: "reinforcement",
        componentType: "reinforcement_math",
        confidence: 0.95,
        reason: "Tiết tăng cường môn Toán: Luyện tập củng cố kiến thức",
        evidence: { tag: "TC", title: normTitle }
      };
    }
    if (/ôn\s*tập|luyện\s*tập/i.test(normTitle)) {
      return {
        lessonType: "practice",
        componentType: "exercise_practice",
        confidence: 0.95,
        reason: "Tiết luyện tập / ôn tập toán học",
        evidence: { keyword: "ôn tập / luyện tập" }
      };
    }
    // Concept / New lesson
    return {
      lessonType: "concept",
      componentType: "new_concept",
      confidence: 0.90,
      reason: "Tiết học khái niệm hoặc bài toán mới",
      evidence: { normTitle }
    };
  }

  // 5. Tự nhiên và Xã hội (TNXH)
  if (normSubj === "tnxh" || normSubj.includes("tự nhiên và xã hội")) {
    if (/stem/i.test(normAdj) || /stem/i.test(normTitle)) {
      return {
        lessonType: "integrated_stem",
        componentType: "stem_project",
        confidence: 0.98,
        reason: "Tiết Tự nhiên và Xã hội tích hợp bài học STEM",
        evidence: { adjustment: rawAdjustment }
      };
    }
    if (lessonPart === "T2" || /thực\s*hành|vận\s*dụng/i.test(normTitle)) {
      return {
        lessonType: "practice",
        componentType: "science_practice",
        confidence: 0.90,
        reason: "Tiết thực hành và vận dụng môn TNXH",
        evidence: { lessonPart }
      };
    }
    return {
      lessonType: "discovery",
      componentType: "science_discovery",
      confidence: 0.92,
      reason: "Tiết khám phá kiến thức TNXH",
      evidence: { normTitle }
    };
  }

  // 6. Đạo đức
  if (normSubj === "đạo đức") {
    if (lessonPart === "T2" || /luyện\s*tập|thực\s*hành/i.test(normTitle)) {
      return {
        lessonType: "moral_practice",
        componentType: "practice_application",
        confidence: 0.90,
        reason: "Tiết thực hành và rèn luyện đạo đức",
        evidence: { lessonPart }
      };
    }
    return {
      lessonType: "moral_discovery",
      componentType: "concept_discovery",
      confidence: 0.90,
      reason: "Tiết khám phá chuẩn mực hành vi đạo đức",
      evidence: { normTitle }
    };
  }

  // 7. Công nghệ
  if (normSubj === "công nghệ") {
    if (lessonPart === "T2" || /luyện\s*tập|thực\s*hành/i.test(normTitle)) {
      return {
        lessonType: "technology_practice",
        componentType: "hands_on",
        confidence: 0.90,
        reason: "Tiết thực hành công nghệ",
        evidence: { lessonPart }
      };
    }
    return {
      lessonType: "technology_discovery",
      componentType: "tech_concept",
      confidence: 0.90,
      reason: "Tiết khám phá bài học công nghệ",
      evidence: { normTitle }
    };
  }

  // Fallback
  return {
    lessonType: "concept",
    componentType: "general",
    confidence: 0.70,
    reason: "Loại tiết chuẩn cho môn học",
    evidence: { normSubj }
  };
}

module.exports = {
  resolveLessonType
};

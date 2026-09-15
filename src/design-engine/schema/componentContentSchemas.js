"use strict";

const { z } = require("zod");

// 1. VOCABULARY
const VocabularyContentSchema = z.object({
  items: z.array(
    z.object({
      word: z.string().min(1),
      meaning: z.string().optional().default(""),
      example: z.string().optional().default(""),
      visualQuery: z.string().optional()
    })
  ).min(2).max(6)
});

function normalizeVocabularyContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};
  const rawList = Array.isArray(raw.items)
    ? raw.items
    : (Array.isArray(raw.words) ? raw.words : []);

  let items = rawList.map((item) => {
    if (typeof item === "string") {
      const clean = item.trim();
      return clean ? { word: clean, meaning: "", example: "", visualQuery: clean } : null;
    }
    const word = String(item.word || item.term || item.keyword || "").trim();
    if (!word) return null;
    const meaning = String(item.meaning || item.definition || item.desc || "").trim();
    const example = String(item.example || item.pinyin || item.exampleSentence || "").trim();
    const visualQuery = item.visualQuery || word;
    return { word, meaning, example, visualQuery };
  }).filter(Boolean);

  if (items.length === 0) {
    if (raw.rawText) {
      const lines = String(raw.rawText).split("\n").map(l => l.trim()).filter(Boolean);
      items = lines.map(l => ({ word: l, meaning: "", example: "", visualQuery: l }));
    } else if (raw.word || raw.term || raw.keyword) {
      const word = String(raw.word || raw.term || raw.keyword).trim();
      if (word) {
        items.push({
          word,
          meaning: String(raw.meaning || raw.definition || "").trim(),
          example: String(raw.example || "").trim(),
          visualQuery: word
        });
      }
    }
  }

  return { items: items.slice(0, 6) };
}

// 2. PROCESS_3_STEP
const Process3StepContentSchema = z.object({
  steps: z.array(
    z.object({
      title: z.string().min(1),
      description: z.string().optional().default(""),
      visualQuery: z.string().optional()
    })
  ).length(3)
});

function normalizeProcess3StepContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};

  let steps = [];

  // Check legacy step1Title, step1Desc format
  if (raw.step1Title || raw.step2Title || raw.step3Title) {
    const s1 = raw.step1Title ? String(raw.step1Title).trim() : "";
    const s2 = raw.step2Title ? String(raw.step2Title).trim() : "";
    const s3 = raw.step3Title ? String(raw.step3Title).trim() : "";
    if (s1) steps.push({ title: s1, description: String(raw.step1Desc || raw.step1Description || "").trim(), visualQuery: s1 });
    if (s2) steps.push({ title: s2, description: String(raw.step2Desc || raw.step2Description || "").trim(), visualQuery: s2 });
    if (s3) steps.push({ title: s3, description: String(raw.step3Desc || raw.step3Description || "").trim(), visualQuery: s3 });
  } else if (Array.isArray(raw.steps)) {
    steps = raw.steps.map((s) => {
      if (typeof s === "string") {
        const clean = s.trim();
        return clean ? { title: clean, description: "", visualQuery: clean } : null;
      }
      const title = String(s.title || s.name || "").trim();
      if (!title) return null;
      return {
        title,
        description: String(s.description || s.desc || "").trim(),
        visualQuery: s.visualQuery || title
      };
    }).filter(Boolean);
  }

  return { steps: steps.slice(0, 3) };
}

// 3. QUIZ_4_OPTIONS
const Quiz4OptionsContentSchema = z.object({
  question: z.string().min(1),
  answers: z.array(
    z.object({
      id: z.string().optional(),
      text: z.string().min(1),
      correct: z.boolean().default(false)
    })
  ).length(4),
  explanation: z.string().optional()
}).refine(data => data.answers.some(a => a.correct === true), {
  message: "QUIZ_MISSING_CORRECT_ANSWER: Trắc nghiệm phải có ít nhất một đáp án đúng."
}).refine(data => data.answers.filter(a => a.correct === true).length === 1, {
  message: "QUIZ_MULTIPLE_CORRECT_ANSWERS: Trắc nghiệm đơn lựa chọn chỉ được có đúng một đáp án đúng."
});

function normalizeQuiz4OptionsContent(raw) {
  if (!raw || typeof raw !== "object") return {};
  const question = String(raw.question || raw.prompt || "").trim();
  const explanation = raw.explanation ? String(raw.explanation).trim() : undefined;

  let answers = [];

  if (Array.isArray(raw.answers) && raw.answers.length > 0) {
    answers = raw.answers.map((a, i) => {
      const id = a.id || String.fromCharCode(65 + i);
      if (typeof a === "string") {
        return { id, text: a.trim(), correct: false };
      }
      return {
        id,
        text: String(a.text || a.option || "").trim(),
        correct: Boolean(a.correct)
      };
    });
  } else if (Array.isArray(raw.options)) {
    let correctIdx = -1;
    if (raw.correctAnswerIndex !== undefined && raw.correctAnswerIndex !== null && raw.correctAnswerIndex !== "") {
      correctIdx = Number(raw.correctAnswerIndex);
    } else if (raw.correctIndex !== undefined && raw.correctIndex !== null && raw.correctIndex !== "") {
      correctIdx = Number(raw.correctIndex);
    } else if (typeof raw.correctAnswer === "string" && raw.correctAnswer.trim()) {
      const cLower = raw.correctAnswer.toLowerCase().trim();
      correctIdx = ["a", "b", "c", "d"].indexOf(cLower.charAt(0));
    }

    answers = raw.options.map((opt, i) => ({
      id: String.fromCharCode(65 + i),
      text: String(opt).trim(),
      correct: i === correctIdx
    }));
  }

  return {
    question,
    answers,
    explanation
  };
}

// 4. LETTER_DISCOVERY
const LetterDiscoveryContentSchema = z.object({
  letter: z.string().min(1),
  uppercaseLetter: z.string().optional(),
  keyword: z.string().min(1),
  composition: z.string().optional(),
  pronunciationHint: z.string().optional(),
  visualQuery: z.string().optional()
});

function normalizeLetterDiscoveryContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};
  const letter = String(raw.letter || raw.keyword || "").trim();
  const keyword = String(raw.example || raw.keyword || raw.exampleWord || letter).trim();
  const uppercaseLetter = String(raw.uppercaseLetter || (letter ? letter.toUpperCase() : "")).trim();
  const composition = raw.composition || raw.supportingText || raw.formula;
  const pronunciationHint = raw.pronunciationHint ? String(raw.pronunciationHint).trim() : undefined;
  const visualQuery = raw.visualQuery || keyword;

  return {
    letter,
    uppercaseLetter,
    keyword,
    composition,
    pronunciationHint,
    visualQuery
  };
}

// 5. WORD_BUILD
const WordBuildContentSchema = z.object({
  parts: z.array(z.string().min(1)).min(2).max(4),
  result: z.string().min(1),
  annotation: z.string().optional(),
  visualQuery: z.string().optional()
});

function normalizeWordBuildContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};
  let parts = [];

  if (Array.isArray(raw.parts) && raw.parts.length >= 2) {
    parts = raw.parts.map(p => String(p).trim()).filter(Boolean);
  } else if (raw.initial && raw.rhyme) {
    parts = [String(raw.initial).trim(), String(raw.rhyme).trim()].filter(Boolean);
  }

  const result = String(raw.result || raw.word || (parts.length > 0 ? parts.join("") : "")).trim();
  const annotation = raw.annotation || raw.meaning || raw.exampleSentence || undefined;
  const visualQuery = raw.visualQuery || result;

  return {
    parts,
    result,
    annotation,
    visualQuery
  };
}

// 6. THREE_CARDS
const ThreeCardsContentSchema = z.object({
  cards: z.array(
    z.object({
      title: z.string().min(1),
      desc: z.string().optional().default(""),
      icon: z.string().optional()
    })
  ).min(1).max(4)
});

function normalizeThreeCardsContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};
  let cards = [];

  if (Array.isArray(raw.cards) && raw.cards.length > 0) {
    cards = raw.cards.map((c) => {
      const title = String(c.title || "").trim();
      if (!title) return null;
      return {
        title,
        desc: String(c.desc || c.text || "").trim(),
        icon: c.icon
      };
    }).filter(Boolean);
  } else if (raw.objectives) {
    if (Array.isArray(raw.objectives)) {
      const defaultTitles = ["Kiến thức", "Kỹ năng", "Phẩm chất", "Mục tiêu bổ sung"];
      cards = raw.objectives.map((obj, idx) => ({
        title: defaultTitles[idx] || `Mục tiêu ${idx + 1}`,
        desc: String(obj).trim(),
        icon: idx === 0 ? "book-open" : (idx === 1 ? "check-circle" : "star")
      })).filter(c => c.desc);
    } else if (typeof raw.objectives === "object") {
      const { knowledge, skills, qualities } = raw.objectives;
      if (knowledge) {
        cards.push({
          title: "Kiến thức",
          desc: Array.isArray(knowledge) ? knowledge.join("\n") : String(knowledge),
          icon: "book-open"
        });
      }
      if (skills) {
        cards.push({
          title: "Kỹ năng",
          desc: Array.isArray(skills) ? skills.join("\n") : String(skills),
          icon: "check-circle"
        });
      }
      if (qualities) {
        cards.push({
          title: "Phẩm chất",
          desc: Array.isArray(qualities) ? qualities.join("\n") : String(qualities),
          icon: "star"
        });
      }
    }
  }

  return { cards: cards.slice(0, 4) };
}

// 7. HERO_KEYWORD
const HeroKeywordContentSchema = z.object({
  keyword: z.string().min(1),
  supportingText: z.string().optional().default(""),
  badge: z.string().optional()
});

function normalizeHeroKeywordContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};
  return {
    keyword: String(raw.keyword || raw.title || "Từ khóa trọng tâm").trim(),
    supportingText: String(raw.supportingText || raw.subtitle || raw.desc || "").trim(),
    badge: raw.badge ? String(raw.badge).trim() : undefined
  };
}

// 8. HERO_IMAGE
const HeroImageContentSchema = z.object({
  headline: z.string().optional().default(""),
  caption: z.string().optional().default(""),
  callout: z.string().optional()
});

function normalizeHeroImageContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};
  return {
    headline: String(raw.headline || raw.title || "").trim(),
    caption: String(raw.caption || raw.text || raw.supportingText || "").trim(),
    callout: raw.callout ? String(raw.callout).trim() : undefined
  };
}

// 9. IMAGE_LEFT & IMAGE_RIGHT
const ImageSplitContentSchema = z.object({
  text: z.string().optional().default(""),
  bulletPoints: z.array(z.string()).optional().default([])
});

function normalizeImageSplitContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};
  const text = String(raw.text || raw.body || raw.supportingText || "").trim();
  const bulletPoints = Array.isArray(raw.bulletPoints)
    ? raw.bulletPoints.map(p => String(p).trim())
    : (Array.isArray(raw.items) ? raw.items.map(p => String(p).trim()) : []);

  return { text, bulletPoints };
}

// 10. TWO_COLUMN
const TwoColumnContentSchema = z.object({
  col1Title: z.string().optional().default("Cột 1"),
  col1Text: z.string().optional().default(""),
  col2Title: z.string().optional().default("Cột 2"),
  col2Text: z.string().optional().default("")
});

function normalizeTwoColumnContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};
  return {
    col1Title: String(raw.col1Title || raw.title1 || "Nội dung 1").trim(),
    col1Text: String(raw.col1Text || raw.text1 || "").trim(),
    col2Title: String(raw.col2Title || raw.title2 || "Nội dung 2").trim(),
    col2Text: String(raw.col2Text || raw.text2 || "").trim()
  };
}

// 11. COMPARE
const CompareContentSchema = z.object({
  col1Title: z.string().min(1),
  col1Points: z.array(z.string()).min(1),
  col2Title: z.string().min(1),
  col2Points: z.array(z.string()).min(1)
});

function normalizeCompareContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};
  const col1Title = String(raw.col1Title || raw.title1 || "Đối tượng A").trim();
  const col2Title = String(raw.col2Title || raw.title2 || "Đối tượng B").trim();

  const col1Points = Array.isArray(raw.col1Points) && raw.col1Points.length > 0
    ? raw.col1Points.map(p => String(p).trim())
    : [String(raw.col1Text || "Đặc điểm 1")];

  const col2Points = Array.isArray(raw.col2Points) && raw.col2Points.length > 0
    ? raw.col2Points.map(p => String(p).trim())
    : [String(raw.col2Text || "Đặc điểm 2")];

  return { col1Title, col1Points, col2Title, col2Points };
}

// 12. IMAGE_GRID
const ImageGridContentSchema = z.object({
  items: z.array(
    z.object({
      label: z.string().optional().default(""),
      desc: z.string().optional().default("")
    })
  ).min(2).max(6)
});

function normalizeImageGridContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};
  const rawList = Array.isArray(raw.items) ? raw.items : (Array.isArray(raw.images) ? raw.images : []);
  let items = rawList.map((item, idx) => {
    if (typeof item === "string") return { label: item.trim(), desc: "" };
    return {
      label: String(item.label || item.title || `Hình ${idx + 1}`).trim(),
      desc: String(item.desc || item.caption || "").trim()
    };
  });

  if (items.length < 2) {
    items = [
      { label: "Hình minh họa 1", desc: "Mô tả chi tiết hình 1" },
      { label: "Hình minh họa 2", desc: "Mô tả chi tiết hình 2" }
    ];
  }

  return { items: items.slice(0, 6) };
}

// 13. SUMMARY
const SummaryContentSchema = z.object({
  takeaways: z.array(z.string().min(1)).min(1).max(5)
});

function normalizeSummaryContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};
  let takeaways = [];

  if (Array.isArray(raw.takeaways) && raw.takeaways.length > 0) {
    takeaways = raw.takeaways.map(t => String(t).trim());
  } else if (Array.isArray(raw.points) && raw.points.length > 0) {
    takeaways = raw.points.map(t => String(t).trim());
  } else if (raw.text) {
    takeaways = String(raw.text).split("\n").map(l => l.trim()).filter(Boolean);
  }

  if (takeaways.length === 0) {
    takeaways = [
      "Ghi nhớ các kiến thức trọng tâm của bài học.",
      "Vận dụng kiến thức đã học vào thực tế và bài tập mở rộng."
    ];
  }

  return { takeaways: takeaways.slice(0, 5) };
}

// 14. HOMEWORK
const HomeworkContentSchema = z.object({
  tasks: z.array(
    z.object({
      title: z.string().min(1),
      desc: z.string().optional().default(""),
      deadline: z.string().optional()
    })
  ).min(1).max(4)
});

function normalizeHomeworkContent(raw) {
  if (!raw || typeof raw !== "object") raw = {};
  let tasks = [];

  if (Array.isArray(raw.tasks) && raw.tasks.length > 0) {
    tasks = raw.tasks.map((t, idx) => {
      if (typeof t === "string") return { title: t.trim(), desc: "" };
      return {
        title: String(t.title || `Nhiệm vụ ${idx + 1}`).trim(),
        desc: String(t.desc || t.description || "").trim(),
        deadline: t.deadline ? String(t.deadline).trim() : undefined
      };
    });
  } else if (Array.isArray(raw.items)) {
    tasks = raw.items.map((t, idx) => ({
      title: String(typeof t === "string" ? t : (t.title || `Nhiệm vụ ${idx + 1}`)).trim(),
      desc: String(typeof t === "object" ? (t.desc || "") : "").trim()
    }));
  }

  if (tasks.length === 0) {
    tasks = [
      { title: "Ôn lại bài học", desc: "Đọc lại nội dung bài học trong sách giáo khoa." },
      { title: "Làm bài tập", desc: "Hoàn thành các bài tập trong vở bài tập." }
    ];
  }

  return { tasks: tasks.slice(0, 4) };
}

/**
 * Paginates component content into multiple slide-sized chunks when content exceeds
 * visual limits, preventing silent truncation or dropping of curriculum data.
 */
/**
 * Single source of truth for component visual page capacity
 */
function getComponentPageCapacity(componentId, { grade = 1, variant = "default" } = {}) {
  const comp = String(componentId || "").toUpperCase();
  const gStr = String(grade || "");
  const isEarlyPrimary = /lớp\s*[1-2]|tiểu học/i.test(gStr) || gStr === "1" || gStr === "2" || (Number(gStr) > 0 && Number(gStr) <= 2);
  if (comp === "VOCABULARY") {
    return isEarlyPrimary ? 3 : 4;
  }
  if (comp === "SUMMARY") {
    return 4;
  }
  if (comp === "IMAGE_GRID") {
    return 4;
  }
  return Infinity;
}

/**
 * Paginates component content into multiple slide-sized chunks when content exceeds
 * visual limits, preventing silent truncation or dropping of curriculum data.
 */
function paginateComponentContent(componentId, content = {}, context = {}) {
  const comp = String(componentId || "").toUpperCase();
  const maxItems = getComponentPageCapacity(comp, context);

  if (comp === "VOCABULARY") {
    const items = Array.isArray(content.items) ? content.items : (Array.isArray(content.words) ? content.words : []);
    if (items.length > maxItems) {
      const totalPages = Math.ceil(items.length / maxItems);
      const pages = [];
      let remaining = items.slice();

      for (let p = 0; p < totalPages; p++) {
        const pagesLeft = totalPages - p;
        const take = Math.ceil(remaining.length / pagesLeft);
        pages.push({
          items: remaining.slice(0, take),
          pageIndex: p + 1,
          totalPages
        });
        remaining = remaining.slice(take);
      }
      return pages;
    }
  }

  if (comp === "SUMMARY") {
    const takeaways = Array.isArray(content.takeaways) ? content.takeaways : (Array.isArray(content.points) ? content.points : []);
    if (takeaways.length > maxItems) {
      const totalPages = Math.ceil(takeaways.length / maxItems);
      const pages = [];
      let remaining = takeaways.slice();

      for (let p = 0; p < totalPages; p++) {
        const pagesLeft = totalPages - p;
        const take = Math.ceil(remaining.length / pagesLeft);
        pages.push({
          takeaways: remaining.slice(0, take),
          pageIndex: p + 1,
          totalPages
        });
        remaining = remaining.slice(take);
      }
      return pages;
    }
  }

  if (comp === "IMAGE_GRID") {
    const images = Array.isArray(content.images) ? content.images : [];
    if (images.length > maxItems) {
      const totalPages = Math.ceil(images.length / maxItems);
      const pages = [];
      let remaining = images.slice();

      for (let p = 0; p < totalPages; p++) {
        const pagesLeft = totalPages - p;
        const take = Math.ceil(remaining.length / pagesLeft);
        pages.push({
          images: remaining.slice(0, take),
          pageIndex: p + 1,
          totalPages
        });
        remaining = remaining.slice(take);
      }
      return pages;
    }
  }

  return [content];
}

/**
 * Attempts deterministic repair for common recoverable schema violations in component content.
 * Returns repaired content object if repair was possible, or null if content is irreparable.
 * NEVER invents semantic/educational content (e.g. fake answers, fake cards, fake steps).
 */
function repairComponentContent(componentId, content = {}, error = null) {
  const compId = String(componentId || "").toUpperCase();
  if (!content || typeof content !== "object") return null;
  const c = { ...content };

  if (compId === "QUIZ_4_OPTIONS") {
    if (!c.question && !c.prompt) return null;
    if (Array.isArray(c.options) && c.options.length === 4) {
      let correctIdx = -1;
      if (typeof c.correctAnswerIndex === "number" && c.correctAnswerIndex >= 0 && c.correctAnswerIndex < 4) {
        correctIdx = c.correctAnswerIndex;
      } else if (typeof c.correctIndex === "number" && c.correctIndex >= 0 && c.correctIndex < 4) {
        correctIdx = c.correctIndex;
      } else if (typeof c.correctAnswer === "string" && c.correctAnswer.trim()) {
        correctIdx = ["a", "b", "c", "d"].indexOf(c.correctAnswer.toLowerCase().trim().charAt(0));
      }
      if (correctIdx < 0 || correctIdx > 3) return null;

      const answers = c.options.map((opt, i) => ({
        id: String.fromCharCode(65 + i),
        text: String(opt).trim(),
        correct: i === correctIdx
      }));
      return {
        question: String(c.question || c.prompt).trim(),
        answers,
        explanation: c.explanation
      };
    }
    return null;
  }

  if (compId === "VOCABULARY") {
    let items = Array.isArray(c.items) ? [...c.items] : (Array.isArray(c.words) ? [...c.words] : []);
    if (items.length < 2) return null;
    const repairedItems = items.map((it) => {
      if (typeof it === "string" && it.trim()) return { word: it.trim() };
      if (it && typeof it === "object") {
        const word = String(it.word || it.term || it.keyword || "").trim();
        if (word) return { ...it, word };
      }
      return null;
    }).filter(Boolean);

    if (repairedItems.length < 2) return null;
    return { ...c, items: repairedItems };
  }

  if (compId === "PROCESS_3_STEP") {
    if (c.step1Title && c.step2Title && c.step3Title) {
      return {
        steps: [
          { title: String(c.step1Title).trim(), description: String(c.step1Desc || "").trim() },
          { title: String(c.step2Title).trim(), description: String(c.step2Desc || "").trim() },
          { title: String(c.step3Title).trim(), description: String(c.step3Desc || "").trim() }
        ]
      };
    }
    return null;
  }

  if (compId === "THREE_CARDS") {
    let cards = Array.isArray(c.cards) ? [...c.cards] : [];
    if (cards.length === 0) return null;
    const validCards = cards.map(cd => {
      if (!cd || typeof cd !== "object") return null;
      const title = String(cd.title || cd.name || "").trim();
      if (!title) return null;
      return {
        title,
        desc: String(cd.desc || cd.text || cd.description || "").trim(),
        icon: cd.icon
      };
    }).filter(Boolean);
    if (validCards.length === 0) return null;
    return { ...c, cards: validCards.slice(0, 4) };
  }

  if (compId === "SUMMARY") {
    let takeaways = Array.isArray(c.takeaways) ? [...c.takeaways] : (Array.isArray(c.points) ? [...c.points] : []);
    if (takeaways.length === 0 && typeof c.text === "string" && c.text.trim()) {
      takeaways = c.text.split("\n").map(s => s.replace(/^[-•*]\s*/, "").trim()).filter(Boolean);
    }
    if (takeaways.length === 0) return null;
    c.takeaways = takeaways;
    return c;
  }

  return null;
}

/**
 * Paginates all slides in a DeckIntent using paginateComponentContent,
 * ensuring no Vocabulary or Summary items are dropped when exceeding visual capacity.
 * Renumbers the ENTIRE deck sequentially and guarantees unique slide IDs.
 */
function paginateDeckIntent(deckIntent = {}) {
  if (!deckIntent || !Array.isArray(deckIntent.slides)) return deckIntent;
  const grade = deckIntent.grade || 1;
  const newSlides = [];

  for (let idx = 0; idx < deckIntent.slides.length; idx++) {
    const s = deckIntent.slides[idx];
    const compId = (s.designIntent && s.designIntent.component) || s.component || s.componentId;
    const pages = paginateComponentContent(compId, s.content || {}, { grade });

    if (pages && pages.length > 1) {
      pages.forEach((chunk, pIdx) => {
        const baseId = s.slideId || `slide-${idx + 1}`;
        newSlides.push({
          ...s,
          slideId: `${baseId}-p${pIdx + 1}`,
          title: pIdx === 0 ? s.title : `${s.title} (Phần ${chunk.pageIndex}/${chunk.totalPages})`,
          content: chunk,
          pagination: { pageIndex: chunk.pageIndex, totalPages: chunk.totalPages }
        });
      });
    } else {
      newSlides.push({ ...s });
    }
  }

  // Renumber the ENTIRE deck sequentially so all slide numbers are distinct
  newSlides.forEach((slide, index) => {
    slide.slideNumber = index + 1;
  });

  return {
    ...deckIntent,
    slides: newSlides
  };
}

/**
 * Validates, normalizes, and resolves component & variant for a SlideIntent.
 * Returns { resolvedComponentId, resolvedVariant, normalizedContent, validationStatus, validationErrors, wasRepaired, slideIntent }
 */
function resolveAndValidateSlideIntent(slideIntent, context = {}) {
  if (!slideIntent || typeof slideIntent !== "object") {
    throw new Error("Invalid slideIntent passed to resolveAndValidateSlideIntent");
  }

  const { componentRegistry } = require("../components/registry");
  const { selectComponentVariant } = require("../layout/variantSelector");

  const grade = context.grade || (slideIntent.audience && slideIntent.audience.grade) || 1;
  const subject = context.subject || (slideIntent.audience && slideIntent.audience.subject) || "Bài học";
  const purpose = slideIntent.purpose || "general";
  const suggestedComp = (slideIntent.designIntent && slideIntent.designIntent.component) || slideIntent.component || slideIntent.componentId;

  // 1. Resolve Component
  let comp = null;
  if (suggestedComp && typeof componentRegistry.has === "function" && componentRegistry.has(suggestedComp)) {
    comp = componentRegistry.get(suggestedComp);
  } else {
    comp = componentRegistry.selectComponent({
      purpose,
      grade,
      suggestedComponent: suggestedComp
    });
  }
  const resolvedComponentId = comp.id;

  // 2. Normalize Content
  const rawContent = slideIntent.content || {};
  let normalizedContent = typeof comp.normalizeContent === "function"
    ? comp.normalizeContent(rawContent)
    : rawContent;

  // 3. Zod Validation & Non-destructive repair
  let validationStatus = "VALID";
  let validationErrors = [];
  let wasRepaired = false;

  if (comp.contentSchema) {
    const parseResult = comp.contentSchema.safeParse(normalizedContent);
    if (!parseResult.success) {
      validationErrors = parseResult.error.issues.map(i => `${i.path.join(".")}: ${i.message}`);
      let repaired = null;
      if (typeof comp.repairContent === "function") {
        try {
          repaired = comp.repairContent(normalizedContent, parseResult.error);
        } catch (_) {}
      }
      if (!repaired) {
        repaired = repairComponentContent(comp.id, normalizedContent, parseResult.error);
      }

      if (repaired) {
        const retest = comp.contentSchema.safeParse(repaired);
        if (retest.success) {
          normalizedContent = retest.data;
          validationStatus = "REPAIRED";
          wasRepaired = true;
        } else {
          validationStatus = "INVALID";
        }
      } else {
        validationStatus = "INVALID";
      }
    } else {
      normalizedContent = parseResult.data;
    }
  }

  // 4. Resolve Variant
  const suggestedVariant = slideIntent.designIntent && slideIntent.designIntent.variant;
  const validVariants = comp.variants || [];
  let resolvedVariant = "default";

  if (suggestedVariant && validVariants.includes(suggestedVariant)) {
    resolvedVariant = suggestedVariant;
  } else {
    resolvedVariant = selectComponentVariant({
      componentId: resolvedComponentId,
      content: normalizedContent,
      visuals: slideIntent.visuals || [],
      grade,
      previousVariants: context.previousVariants || [],
      previousComponents: context.previousComponents || []
    });
  }

  const updatedSlideIntent = {
    ...slideIntent,
    content: normalizedContent,
    designIntent: {
      component: resolvedComponentId,
      variant: resolvedVariant
    },
    validation: {
      status: validationStatus,
      errors: validationErrors,
      wasRepaired
    }
  };

  return {
    resolvedComponentId,
    resolvedVariant,
    normalizedContent,
    validationStatus,
    validationErrors,
    wasRepaired,
    slideIntent: updatedSlideIntent
  };
}

module.exports = {
  VocabularyContentSchema,
  normalizeVocabularyContent,
  Process3StepContentSchema,
  normalizeProcess3StepContent,
  Quiz4OptionsContentSchema,
  normalizeQuiz4OptionsContent,
  LetterDiscoveryContentSchema,
  normalizeLetterDiscoveryContent,
  WordBuildContentSchema,
  normalizeWordBuildContent,
  ThreeCardsContentSchema,
  normalizeThreeCardsContent,
  HeroKeywordContentSchema,
  normalizeHeroKeywordContent,
  HeroImageContentSchema,
  normalizeHeroImageContent,
  ImageSplitContentSchema,
  normalizeImageSplitContent,
  TwoColumnContentSchema,
  normalizeTwoColumnContent,
  CompareContentSchema,
  normalizeCompareContent,
  ImageGridContentSchema,
  normalizeImageGridContent,
  SummaryContentSchema,
  normalizeSummaryContent,
  HomeworkContentSchema,
  normalizeHomeworkContent,
  getComponentPageCapacity,
  paginateComponentContent,
  paginateDeckIntent,
  repairComponentContent,
  resolveAndValidateSlideIntent
};

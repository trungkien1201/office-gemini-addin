"use strict";

const { buildStoryboardSystemInstruction, buildStoryboardPrompt, buildRepairPrompt } = require("./designPrompt");
const { extractJsonBlock, sanitizeAndValidateDeckIntent } = require("./designResponseParser");
const { themeRegistry } = require("../theme/themeRegistry");
const { logger } = require("../utils/logger");

class StoryboardService {
  constructor(aiService = null) {
    this.aiService = aiService;
  }

  setAiService(aiService) {
    this.aiService = aiService;
  }

  /**
   * Deterministic fallback generator:
   * Generates a pedagogically sound Slide Deck Intent from Lesson Plan without AI call.
   */
  generateDeterministicStoryboard(lessonPlan, project = {}) {
    const title = project.title || (lessonPlan && lessonPlan.topic) || "Bài giảng";
    const subject = project.subject || (lessonPlan && lessonPlan.subject) || "Tiếng Việt";
    const grade = project.grade || (lessonPlan && lessonPlan.grade) || 1;
    const themeObj = themeRegistry.recommendTheme({ subject, grade });

    const slides = [];

    // Slide 1: Title
    slides.push({
      slideId: "slide-1",
      slideNumber: 1,
      purpose: "title",
      audience: { grade, subject },
      title: title,
      content: {
        keyword: title,
        supportingText: `${subject} - Lớp ${grade}`
      },
      visualIntent: {
        type: "illustration",
        subject: title,
        sourcePriority: ["textbook", "asset_library", "generated"]
      },
      designIntent: {
        component: "HERO_KEYWORD",
        variant: "default"
      },
      emphasis: [title],
      animationIntent: "REVEAL",
      speakerNotes: "Chào mừng các em học sinh đến với bài học hôm nay."
    });

    // Slide 2: Objectives
    const objs = lessonPlan && lessonPlan.objectives;
    if (objs) {
      slides.push({
        slideId: "slide-2",
        slideNumber: 2,
        purpose: "objectives",
        audience: { grade, subject },
        title: "Mục tiêu bài học",
        content: {
          objectives: objs
        },
        visualIntent: { type: "icon", suggestedIcon: "target" },
        designIntent: { component: "THREE_CARDS", variant: "equal_cards" },
        emphasis: ["Kiến thức", "Kỹ năng", "Phẩm chất"],
        animationIntent: "REVEAL",
        speakerNotes: "Sau bài học này, chúng ta cần đạt được các mục tiêu sau."
      });
    }

    // Process Activities
    const activities = (lessonPlan && Array.isArray(lessonPlan.activities)) ? lessonPlan.activities : [];
    let slideNum = slides.length + 1;

    for (const act of activities) {
      const actName = act.name || `Hoạt động ${slideNum}`;
      const isWarmup = /khởi động|trò chơi|hát/i.test(actName);
      const isConcept = /hình thành kiến thức|khám phá/i.test(actName);
      const isPractice = /luyện tập|thực hành/i.test(actName);
      const isApply = /vận dụng|liên hệ/i.test(actName);

      // Check if Vietnamese grade 1 phonics sound
      const titleClean = title.toLowerCase();
      const isPhonicsLesson = /bài\s*\d+.*[a-zđ]|\bâm\b|\bchữ\b/i.test(titleClean);

      if (isConcept && isPhonicsLesson) {
        // Generate LETTER_DISCOVERY slide dynamically from lesson plan content
        const soundMatch = titleClean.match(/([a-zđ]+)\s*[-–]\s*([a-zđ]+)/i) || titleClean.match(/âm\s*([a-zđ]+)/i);
        const sound = soundMatch ? soundMatch[1] : (title.split(/\s+/).pop() || "a");

        const actText = `${act.teacherActivity || ""} ${act.studentActivity || ""}`;
        const wordsFromAct = actText.match(/[a-zà-ỹđ]+/gi) || [];
        const candidateWord = wordsFromAct.find(w => w.toLowerCase().startsWith(sound.toLowerCase()) && w.length > sound.length) || (sound === "n" ? "nơ" : (sound === "nh" ? "nhà" : `${sound}a`));
        const candidateExample = candidateWord.toLowerCase();
        const extractedRhyme = candidateExample.slice(sound.length) || "a";

        slides.push({
          slideId: `slide-${slideNum}`,
          slideNumber: slideNum++,
          purpose: "introduce_letter",
          audience: { grade, subject },
          title: `Làm quen với âm ${sound}`,
          content: {
            keyword: sound,
            example: candidateExample,
            supportingText: `Nhận diện âm và chữ ${sound}`
          },
          visualIntent: {
            type: "illustration",
            subject: `Tranh SGK: ${candidateExample}`,
            sourcePriority: ["textbook", "asset_library", "generated"]
          },
          designIntent: { component: "LETTER_DISCOVERY", variant: "visual_left" },
          emphasis: [sound],
          animationIntent: "BUILD_WORD",
          speakerNotes: `Giáo viên giới thiệu âm ${sound} và chữ ${sound}.`
        });

        // Follow with WORD_BUILD slide
        slides.push({
          slideId: `slide-${slideNum}`,
          slideNumber: slideNum++,
          purpose: "build_word",
          audience: { grade, subject },
          title: "Ghép tiếng và đánh vần",
          content: {
            initial: sound,
            rhyme: extractedRhyme,
            result: candidateExample,
            meaning: `Tiếng ${candidateExample} trong bài học`
          },
          visualIntent: { type: "none" },
          designIntent: { component: "WORD_BUILD", variant: "horizontal_assembly" },
          emphasis: [sound, candidateExample],
          animationIntent: "BUILD_WORD",
          speakerNotes: `Hướng dẫn học sinh ghép âm ${sound} với vần để tạo tiếng mới.`
        });
      } else if (isPractice) {
        // Practice quiz or two column
        slides.push({
          slideId: `slide-${slideNum}`,
          slideNumber: slideNum++,
          purpose: "quiz",
          audience: { grade, subject },
          title: actName,
          content: {
            question: act.teacherActivity || "Em hãy quan sát và chọn đáp án đúng nhất:",
            options: ["Đáp án A", "Đáp án B", "Đáp án C", "Đáp án D"],
            correctAnswerIndex: 0
          },
          visualIntent: { type: "icon", suggestedIcon: "help-circle" },
          designIntent: { component: "QUIZ_4_OPTIONS", variant: "grid_2x2" },
          emphasis: [],
          animationIntent: "QUIZ_REVEAL",
          speakerNotes: "Học sinh thảo luận nhóm và lựa chọn đáp án."
        });
      } else if (isApply) {
        // Summary & Application
        slides.push({
          slideId: `slide-${slideNum}`,
          slideNumber: slideNum++,
          purpose: "summary",
          audience: { grade, subject },
          title: "Vận dụng và củng cố",
          content: {
            takeaways: [
              act.studentActivity || "Ghi nhớ kiến thức trọng tâm đã học.",
              "Vận dụng kiến thức vào thực tế đời sống hàng ngày.",
              "Hoàn thành các bài tập trong vở bài tập."
            ]
          },
          visualIntent: { type: "icon", suggestedIcon: "star" },
          designIntent: { component: "SUMMARY", variant: "bullet_cards" },
          emphasis: [],
          animationIntent: "REVEAL",
          speakerNotes: "Tổng kết bài học và khen ngợi cả lớp."
        });
      } else {
        // General activity: Image Left
        slides.push({
          slideId: `slide-${slideNum}`,
          slideNumber: slideNum++,
          purpose: isWarmup ? "warmup" : "introduce_concept",
          audience: { grade, subject },
          title: actName,
          content: {
            text: `${act.teacherActivity || ""}\n\n${act.studentActivity || ""}`
          },
          visualIntent: {
            type: "illustration",
            subject: actName,
            sourcePriority: ["textbook", "asset_library", "generated"]
          },
          designIntent: { component: "IMAGE_LEFT", variant: "equal_split" },
          emphasis: [],
          animationIntent: "REVEAL",
          speakerNotes: act.teacherActivity || ""
        });
      }
    }

    // Final Slide: Homework
    slides.push({
      slideId: `slide-${slideNum}`,
      slideNumber: slideNum,
      purpose: "homework",
      audience: { grade, subject },
      title: "Dặn dò về nhà",
      content: {
        tasks: [
          { title: "Ôn lại bài", desc: "Đọc lại nội dung bài học trong SGK." },
          { title: "Làm bài tập", desc: "Hoàn thành bài tập trong vở bài tập." },
          { title: "Chuẩn bị bài mới", desc: "Xem trước bài học tiếp theo." }
        ]
      },
      visualIntent: { type: "icon", suggestedIcon: "book-open" },
      designIntent: { component: "HOMEWORK", variant: "task_cards" },
      emphasis: [],
      animationIntent: "REVEAL",
      speakerNotes: "Giáo viên dặn dò nhiệm vụ tự học ở nhà."
    });

    return sanitizeAndValidateDeckIntent({
      deckId: project.id || "deck-1",
      topic: title,
      subject,
      grade,
      theme: themeObj.id,
      slides
    }, project);
  }

  /**
   * Main entry point: Calls AI with retry and fallback
   */
  async generateStoryboard(lessonPlan, project = {}, options = {}) {
    if (!this.aiService) {
      logger.info("storyboard.ai.skipped", { reason: "No AI service injected, using deterministic fallback" });
      return this.generateDeterministicStoryboard(lessonPlan, project);
    }

    const systemInstruction = buildStoryboardSystemInstruction();
    const prompt = buildStoryboardPrompt(lessonPlan, project);

    let rawResponse = "";
    try {
      logger.info("storyboard.ai.calling", { projectId: project.id });
      rawResponse = await this.aiService.callAi(prompt, systemInstruction, options);
      const parsed = extractJsonBlock(rawResponse);
      const validated = sanitizeAndValidateDeckIntent(parsed, project);
      logger.info("storyboard.ai.completed", { slideCount: validated.slides.length });
      return validated;
    } catch (firstErr) {
      logger.warn("storyboard.ai.first_attempt_failed", { error: firstErr.message });

      // Retry Attempt 1: Repair Prompt
      try {
        const repairPrompt = buildRepairPrompt(rawResponse, firstErr.message);
        logger.info("storyboard.ai.retrying_repair", { projectId: project.id });
        const repairedRaw = await this.aiService.callAi(repairPrompt, systemInstruction, options);
        const parsedRepaired = extractJsonBlock(repairedRaw);
        const validatedRepaired = sanitizeAndValidateDeckIntent(parsedRepaired, project);
        logger.info("storyboard.ai.repair_succeeded", { slideCount: validatedRepaired.slides.length });
        return validatedRepaired;
      } catch (repairErr) {
        logger.error("storyboard.ai.repair_failed_using_fallback", { error: repairErr.message });
        // Fallback to deterministic generator: DECK NEVER CRASHES
        return this.generateDeterministicStoryboard(lessonPlan, project);
      }
    }
  }
}

const defaultStoryboardService = new StoryboardService();

module.exports = {
  StoryboardService,
  storyboardService: defaultStoryboardService
};

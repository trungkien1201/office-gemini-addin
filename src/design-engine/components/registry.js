"use strict";

const { BaseComponent } = require("./baseComponent");
const { HeroKeywordComponent } = require("./heroKeyword");
const { HeroImageComponent } = require("./heroImage");
const { ImageLeftComponent } = require("./imageLeft");
const { ImageRightComponent } = require("./imageRight");
const { TwoColumnComponent } = require("./twoColumn");
const { LetterDiscoveryComponent } = require("./letterDiscovery");
const { WordBuildComponent } = require("./wordBuild");
const { Quiz4OptionsComponent } = require("./quiz4Options");
const { VocabularyComponent } = require("./vocabulary");
const { CompareComponent } = require("./compare");
const { Process3StepComponent } = require("./process3Step");
const { ThreeCardsComponent } = require("./threeCards");
const { ImageGridComponent } = require("./imageGrid");
const { SummaryComponent } = require("./summary");
const { HomeworkComponent } = require("./homework");

class ComponentRegistry {
  constructor() {
    this.components = new Map();
    this.registerDefaultComponents();
  }

  registerDefaultComponents() {
    this.register(new HeroKeywordComponent());
    this.register(new HeroImageComponent());
    this.register(new ImageLeftComponent());
    this.register(new ImageRightComponent());
    this.register(new TwoColumnComponent());
    this.register(new LetterDiscoveryComponent());
    this.register(new WordBuildComponent());
    this.register(new Quiz4OptionsComponent());
    this.register(new VocabularyComponent());
    this.register(new CompareComponent());
    this.register(new Process3StepComponent());
    this.register(new ThreeCardsComponent());
    this.register(new ImageGridComponent());
    this.register(new SummaryComponent());
    this.register(new HomeworkComponent());
  }

  register(componentInstance) {
    if (!(componentInstance instanceof BaseComponent)) {
      throw new Error("Registered component must be an instance of BaseComponent");
    }
    const id = componentInstance.id.toUpperCase();
    this.components.set(id, componentInstance);
    const compactKey = id.replace(/_/g, "");
    this.components.set(compactKey, componentInstance);
    if (id === "QUIZ_4_OPTIONS") {
      this.components.set("QUIZ_4OPTIONS", componentInstance);
      this.components.set("QUIZ", componentInstance);
    }
    if (id === "PROCESS_3_STEP") {
      this.components.set("PROCESS_3STEP", componentInstance);
      this.components.set("PROCESS", componentInstance);
    }
    if (id === "THREE_CARDS") {
      this.components.set("3_CARDS", componentInstance);
      this.components.set("3CARDS", componentInstance);
    }
    return componentInstance;
  }

  has(componentId) {
    if (!componentId) return false;
    const key = String(componentId).toUpperCase().replace(/[-\s]/g, "_");
    const compactKey = key.replace(/_/g, "");
    return this.components.has(key) || this.components.has(compactKey);
  }

  get(componentId) {
    if (!componentId) return this.getFallback();
    const key = String(componentId).toUpperCase().replace(/[-\s]/g, "_");
    const compactKey = key.replace(/_/g, "");
    return this.components.get(key) || this.components.get(compactKey) || this.getFallback();
  }

  getComponent(componentId) {
    return this.get(componentId);
  }

  getComponentSchema(componentId) {
    const comp = this.get(componentId);
    return comp ? comp.contentSchema : null;
  }

  getAvailableComponents() {
    return this.list();
  }

  normalizeComponentContent(componentId, content) {
    const comp = this.get(componentId);
    if (!comp) return content;
    if (typeof comp.normalizeContent === "function") {
      return comp.normalizeContent(content);
    }
    return content;
  }

  validateComponentContent(componentId, content) {
    const comp = this.get(componentId);
    if (!comp || !comp.contentSchema) {
      return { valid: true, data: content, errors: [] };
    }

    // Step 1: Direct validation
    const directRes = comp.contentSchema.safeParse(content);
    if (directRes.success) {
      return { valid: true, data: directRes.data, errors: [] };
    }

    // Step 2: Normalize known legacy fields
    const normalized = this.normalizeComponentContent(componentId, content);
    const normRes = comp.contentSchema.safeParse(normalized);
    if (normRes.success) {
      return { valid: true, data: normRes.data, errors: [], normalized: true };
    }

    // Step 3: Deterministic repair mapper merging defaultContent
    const repaired = {
      ...(comp.defaultContent || {}),
      ...(typeof normalized === "object" ? normalized : {})
    };
    const repairRes = comp.contentSchema.safeParse(repaired);
    if (repairRes.success) {
      return { valid: true, data: repairRes.data, errors: normRes.error.errors, repaired: true };
    }

    // Safe fallback without losing factual content
    return {
      valid: false,
      data: normalized,
      errors: normRes.error.errors
    };
  }

  getComponentPromptDefinition() {
    const defs = [];
    for (const comp of this.list()) {
      let schemaHint = "Freeform content object";
      if (comp.id === "VOCABULARY") {
        schemaHint = "{\n  items: [{ word: string, meaning?: string, example?: string, visualQuery?: string }]\n}";
      } else if (comp.id === "PROCESS_3_STEP") {
        schemaHint = "{\n  steps: [{ title: string, description?: string, visualQuery?: string }] (exactly 3 steps)\n}";
      } else if (comp.id === "QUIZ_4_OPTIONS") {
        schemaHint = "{\n  question: string,\n  answers: [{ id?: string, text: string, correct: boolean }] (exactly 4 options),\n  explanation?: string\n}";
      } else if (comp.id === "LETTER_DISCOVERY") {
        schemaHint = "{\n  letter: string, keyword: string, composition?: string, uppercaseLetter?: string\n}";
      } else if (comp.id === "WORD_BUILD") {
        schemaHint = "{\n  parts: string[] (2-4 parts), result: string, annotation?: string\n}";
      } else if (comp.id === "THREE_CARDS") {
        schemaHint = "{\n  cards: [{ title: string, desc?: string, icon?: string }] (1-4 cards)\n}";
      } else if (comp.id === "HERO_KEYWORD") {
        schemaHint = "{\n  keyword: string, supportingText?: string, badge?: string\n}";
      } else if (comp.id === "HERO_IMAGE") {
        schemaHint = "{\n  headline?: string, caption?: string, callout?: string\n}";
      } else if (comp.id === "IMAGE_LEFT" || comp.id === "IMAGE_RIGHT") {
        schemaHint = "{\n  text?: string, bulletPoints?: string[]\n}";
      } else if (comp.id === "TWO_COLUMN") {
        schemaHint = "{\n  col1Title?: string, col1Text?: string, col2Title?: string, col2Text?: string\n}";
      } else if (comp.id === "COMPARE") {
        schemaHint = "{\n  col1Title: string, col1Points: string[], col2Title: string, col2Points: string[]\n}";
      } else if (comp.id === "IMAGE_GRID") {
        schemaHint = "{\n  items: [{ label?: string, desc?: string }]\n}";
      } else if (comp.id === "SUMMARY") {
        schemaHint = "{\n  takeaways: string[] (1-5 items)\n}";
      } else if (comp.id === "HOMEWORK") {
        schemaHint = "{\n  tasks: [{ title: string, desc?: string, deadline?: string }]\n}";
      }

      defs.push(`COMPONENT: ${comp.id}
Mô tả: ${comp.description}
Mục đích hỗ trợ: ${comp.supportedPurposes.join(", ")}
Các biến thể (variants): ${comp.variants.join(", ")}
Content Input Schema:
${schemaHint}`);
    }
    return defs.join("\n\n");
  }

  list() {
    return Array.from(new Set(this.components.values()));
  }

  getFallback() {
    return (
      this.components.get("TWO_COLUMN") ||
      this.components.get("HERO_KEYWORD") ||
      Array.from(this.components.values())[0]
    );
  }

  /**
   * Hybrid component selection (Section IX)
   * 1. Deterministic rules based on purpose and audience
   * 2. AI preference if compatible
   * 3. Fallback
   */
  selectComponent({ purpose, grade, suggestedComponent, contentType } = {}) {
    const p = String(purpose || "").toLowerCase();

    // 1. Strict deterministic overrides for educational intents
    if (p === "introduce_letter" || p === "letter_discovery") {
      if (this.has("LETTER_DISCOVERY")) return this.get("LETTER_DISCOVERY");
    }
    if (p === "build_word" || p === "word_build" || p === "ghep_van") {
      if (this.has("WORD_BUILD")) return this.get("WORD_BUILD");
    }
    if (p === "quiz" || p === "question" || p === "cau_hoi") {
      if (this.has("QUIZ_4_OPTIONS")) return this.get("QUIZ_4_OPTIONS");
    }
    if (p === "compare" || p === "so_sanh") {
      if (this.has("COMPARE")) return this.get("COMPARE");
    }
    if (p === "process" || p === "cac_buoc" || p === "quy_trinh") {
      if (this.has("PROCESS_3_STEP")) return this.get("PROCESS_3_STEP");
    }
    if (p === "vocabulary" || p === "tu_vung") {
      if (this.has("VOCABULARY")) return this.get("VOCABULARY");
    }
    if (p === "summary" || p === "tong_ket") {
      if (this.has("SUMMARY")) return this.get("SUMMARY");
    }
    if (p === "homework" || p === "bai_tap_ve_nha") {
      if (this.has("HOMEWORK")) return this.get("HOMEWORK");
    }

    // 2. AI preference validation
    if (suggestedComponent && this.has(suggestedComponent)) {
      const comp = this.get(suggestedComponent);
      // Check if compatible with grade if specified
      if (comp.supportedGrades.includes("all") || !grade || comp.supportedGrades.includes(String(grade))) {
        return comp;
      }
    }

    // 3. Purpose heuristics
    if (p === "title" || p === "intro") {
      return this.has("HERO_KEYWORD") ? this.get("HERO_KEYWORD") : this.getFallback();
    }
    if (p === "objectives" || p === "muc_tieu") {
      return this.has("THREE_CARDS") ? this.get("THREE_CARDS") : this.getFallback();
    }
    if (p === "warmup" || p === "khoi_dong") {
      return this.has("IMAGE_LEFT") ? this.get("IMAGE_LEFT") : this.getFallback();
    }

    return this.getFallback();
  }
}

const defaultComponentRegistry = new ComponentRegistry();

module.exports = {
  ComponentRegistry,
  componentRegistry: defaultComponentRegistry
};

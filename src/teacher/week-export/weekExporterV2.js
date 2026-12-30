"use strict";

const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const JSZip = require("jszip");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, AlignmentType, HeadingLevel, BorderStyle, Tab, TabStopType
} = require("docx");

const { isPathInside, slugifyVietnamese, escapeHtml, normalizeLessonContentText } = require("../utils");
const { getTeacherDatabase } = require("../db");
const { getTeacherStorage } = require("../storage");
const { editDocumentXml } = require("../word-renderer/ooxmlDocumentEditor");
const { validateRenderedDocx, sha256 } = require("../word-renderer/wordRenderQa");
const { analyzeWordTemplate } = require("../word-template");
const { matchesSpecialistSubject } = require("../schedule-parser/scheduleItemV2");

const WEEK_EXPORT_V2_VERSION = "2.0.0";

const DAY_ORDER_MAP = Object.freeze({
  "Thứ Hai": "ThuHai",
  "Thứ Ba": "ThuBa",
  "Thứ Tư": "ThuTu",
  "Thứ Năm": "ThuNam",
  "Thứ Sáu": "ThuSau",
  "Thứ Bảy": "ThuBay",
  "Chủ Nhật": "ChuNhat"
});

function getDaySlug(dayStr) {
  if (!dayStr) return "Ngay";
  for (const [key, slug] of Object.entries(DAY_ORDER_MAP)) {
    if (dayStr.toLowerCase().includes(key.toLowerCase())) return slug;
  }
  const clean = slugifyVietnamese(String(dayStr)).replace(/[^a-zA-Z0-9]/g, "");
  return clean || "Ngay";
}

/**
 * Creates lightweight DOCX for specialist/skipped subjects (Âm nhạc, Tiếng Anh, Tin học, GDTC, Thư viện...)
 * Output matches teacher's format:
 * TIẾT [x]:                    [TÊN MÔN]
 *                     ([Người dạy] soạn giảng)
 */
async function createSpecialistHeaderDocxBuffer(params = {}) {
  const { item = {}, profile = {} } = params;
  const rawSubject = item.original_subject || item.originalSubject || item.subject || "";
  const canonicalSubj = item.canonical_subject || item.canonicalSubject || rawSubject || "Môn học";
  const schedulePeriod = item.schedule_period || item.schedulePeriod || 1;
  const specialistTeachers = (profile && profile.specialistTeachers) || {};

  // Resolve teacher name
  let teacherName = specialistTeachers[canonicalSubj] || specialistTeachers[rawSubject] || "";
  if (!teacherName) {
    const matchedKey = Object.keys(specialistTeachers).find(k =>
      matchesSpecialistSubject(k, canonicalSubj) || matchesSpecialistSubject(k, rawSubject)
    );
    if (matchedKey) teacherName = specialistTeachers[matchedKey];
  }
  if (!teacherName) {
    const rawTitle = item.lesson_title || item.lessonTitle || "";
    const rawAdj = item.adjustment || item.rawAdjustment || "";
    const m = (rawTitle + " " + rawAdj).match(/(?:ĐC|đc|Cô|Thầy|GV|Đ\/c)\s+([A-ZÀ-Ỹa-zà-ỹ\s]+?)(?:\s+(?:dạy|soạn|giảng)|$|\))/i);
    if (m) teacherName = `ĐC ${m[1].trim()}`;
    else teacherName = "ĐC GVBM";
  }
  if (!teacherName.startsWith("ĐC ") && !teacherName.startsWith("Cô ") && !teacherName.startsWith("Thầy ")) {
    teacherName = `ĐC ${teacherName}`;
  }

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: {
            font: "Times New Roman",
            size: 28 // 14pt
          }
        }
      }
    },
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { top: 1134, right: 1134, bottom: 1134, left: 1417 }
        }
      },
      children: [
        new Paragraph({
          tabStops: [{ type: TabStopType.CENTER, position: 4700 }],
          spacing: { before: 140, after: 60 },
          children: [
            new TextRun({
              text: `TIẾT ${schedulePeriod}:`,
              bold: true,
              font: "Times New Roman",
              size: 28 // 14pt
            }),
            new TextRun({ children: [new Tab()] }),
            new TextRun({
              text: canonicalSubj.toUpperCase(),
              bold: true,
              font: "Times New Roman",
              size: 28 // 14pt
            })
          ]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 120 },
          children: [
            new TextRun({
              text: `(${teacherName} soạn giảng)`,
              font: "Times New Roman",
              size: 28 // 14pt
            })
          ]
        })
      ]
    }]
  });

  return Packer.toBuffer(doc);
}

/**
 * Normalizes a value via normalizeLessonContentText and splits it into non-empty lines.
 */
function toNormalizedLines(value) {
  const normalized = normalizeLessonContentText(value == null ? "" : String(value));
  return normalized ? normalized.split("\n").filter(Boolean) : [];
}

/**
 * Extracts text from either a plain string or an object with description/name.
 */
function extractEntryText(entry) {
  if (entry && typeof entry === "object") {
    return entry.description || entry.name || "";
  }
  return entry == null ? "" : String(entry);
}

/**
 * Appends one Paragraph per line using the supplied Paragraph options builder.
 */
function appendSplitParagraphs(target, lines, buildOptions) {
  lines.forEach((line, idx) => {
    target.push(new Paragraph(buildOptions(line, idx, lines.length)));
  });
}

/**
 * Appends normalized bullet entries, placing the prefix on the first line of each entry.
 */
function appendBulletParagraphs(target, entries, prefix = "• ", spacing = { after: 40 }) {
  entries.forEach(entry => {
    const lines = toNormalizedLines(entry);
    appendSplitParagraphs(target, lines, (line, idx) => ({
      text: idx === 0 ? `${prefix}${line}` : line,
      spacing
    }));
  });
}

/**
 * Creates high-fidelity programmatic DOCX for LessonPlanV2 when no template is uploaded.
 */
function createBuiltinLessonPlanDocxV2(plan = {}, scheduleItem = {}, profile = {}) {
  const identity = plan.identity || {};
  const rawLessonTitle = (identity.lessonTitle && String(identity.lessonTitle).trim()) ||
    (scheduleItem.lesson_title && String(scheduleItem.lesson_title).trim()) ||
    (scheduleItem.lessonTitle && String(scheduleItem.lessonTitle).trim()) ||
    "Kế hoạch bài dạy";
  const lessonTitle = normalizeLessonContentText(rawLessonTitle).replace(/\n+/g, " ") || "Kế hoạch bài dạy";
  const subject = String(identity.subject || scheduleItem.canonical_subject || scheduleItem.canonicalSubject || scheduleItem.subject || "").trim();
  const grade = String(identity.grade || (profile && profile.grade) || "3").trim();
  const duration = identity.totalDurationMinutes || 35;
  const lessonPart = String(identity.lessonPart || scheduleItem.lesson_part || scheduleItem.lessonPart || "").trim();
  const dayOfWeek = identity.dayOfWeek || scheduleItem.day_of_week || scheduleItem.dayOfWeek || "";
  const teachingDate = identity.teachingDate || scheduleItem.teaching_date || scheduleItem.teachingDate || "";
  const schedulePeriod = identity.schedulePeriod || scheduleItem.schedule_period || scheduleItem.schedulePeriod || "";
  const groundingMode = (plan.metadata && plan.metadata.groundingMode) || "";

  // Schedule metadata line (Thứ / Ngày / Tiết)
  const scheduleMetaParts = [];
  if (dayOfWeek) scheduleMetaParts.push(String(dayOfWeek).trim());
  if (teachingDate) scheduleMetaParts.push(`Ngày: ${String(teachingDate).trim()}`);
  if (schedulePeriod) scheduleMetaParts.push(`Tiết: ${String(schedulePeriod).trim()}`);

  // Competencies and Qualities
  const reqLines = [];
  const comps = (plan.requirements && Array.isArray(plan.requirements.competencies)) ? plan.requirements.competencies : [];
  const specific = comps
    .filter(c => c && (c.category === "specific" || !c.category))
    .map(extractEntryText)
    .filter(t => toNormalizedLines(t).length > 0);
  const general = comps
    .filter(c => c && c.category === "general")
    .map(extractEntryText)
    .filter(t => toNormalizedLines(t).length > 0);
  const qualities = ((plan.requirements && Array.isArray(plan.requirements.qualities)) ? plan.requirements.qualities : [])
    .map(extractEntryText)
    .filter(t => toNormalizedLines(t).length > 0);

  reqLines.push(new Paragraph({ text: "1. Về năng lực:", bold: true, spacing: { before: 120, after: 60 } }));
  if (specific.length > 0) {
    reqLines.push(new Paragraph({ text: "a) Năng lực đặc thù:", italics: true, spacing: { after: 40 } }));
    appendBulletParagraphs(reqLines, specific);
  }
  if (general.length > 0) {
    reqLines.push(new Paragraph({ text: "b) Năng lực chung:", italics: true, spacing: { after: 40 } }));
    appendBulletParagraphs(reqLines, general);
  }
  if (qualities.length > 0) {
    reqLines.push(new Paragraph({ text: "2. Về phẩm chất:", bold: true, spacing: { before: 120, after: 60 } }));
    appendBulletParagraphs(reqLines, qualities);
  }

  // Materials
  const matLines = [];
  const mats = plan.materials || {};
  const teacherMats = (Array.isArray(mats.teacher) ? mats.teacher : [])
    .map(extractEntryText)
    .filter(t => toNormalizedLines(t).length > 0);
  const studentMats = (Array.isArray(mats.students) ? mats.students : [])
    .map(extractEntryText)
    .filter(t => toNormalizedLines(t).length > 0);
  if (teacherMats.length > 0) {
    matLines.push(new Paragraph({ text: "1. Giáo viên:", bold: true, spacing: { after: 40 } }));
    appendBulletParagraphs(matLines, teacherMats);
  }
  if (studentMats.length > 0) {
    matLines.push(new Paragraph({ text: "2. Học sinh:", bold: true, spacing: { before: 80, after: 40 } }));
    appendBulletParagraphs(matLines, studentMats);
  }

  // Activities Table - Remove all duration/minutes
  const tableRows = [
    new TableRow({
      tableHeader: true,
      children: [
        new TableCell({
          width: { size: 30, type: WidthType.PERCENTAGE },
          shading: { fill: "F1F5F9" },
          children: [new Paragraph({ text: "Hoạt động", bold: true, alignment: AlignmentType.CENTER })]
        }),
        new TableCell({
          width: { size: 40, type: WidthType.PERCENTAGE },
          shading: { fill: "F1F5F9" },
          children: [new Paragraph({ text: "Hoạt động của Giáo viên", bold: true, alignment: AlignmentType.CENTER })]
        }),
        new TableCell({
          width: { size: 30, type: WidthType.PERCENTAGE },
          shading: { fill: "F1F5F9" },
          children: [new Paragraph({ text: "Hoạt động của Học sinh", bold: true, alignment: AlignmentType.CENTER })]
        })
      ]
    })
  ];

  const activities = Array.isArray(plan.activities) ? plan.activities : [];
  activities.forEach((act, idx) => {
    const actNumber = act.activityNumber || idx + 1;
    const rawActName = (act.name && String(act.name).trim()) ||
      (act.title && String(act.title).trim()) ||
      `Hoạt động ${actNumber}`;
    // Bỏ thời gian phút khỏi tên hoạt động
    const strippedActName = rawActName
      .replace(/\s*\(\s*(?:khoảng\s*)?\d+(?:[–\-]\d+)?\s*phút\s*\)/gi, "")
      .replace(/\s*-\s*\d+\s*phút/gi, "");
    const actName = normalizeLessonContentText(strippedActName).replace(/\n+/g, " ") || `Hoạt động ${actNumber}`;

    const actTeacher = normalizeLessonContentText(String(act.teacherActions || act.teacherActivity || ""));
    const actStudent = normalizeLessonContentText(String(act.studentActions || act.studentActivity || ""));
    const actDiff = normalizeLessonContentText(String(act.differentiationActions || act.differentiation || ""));
    const actExpectedProducts = normalizeLessonContentText(String(act.expectedProducts || ""));
    const actAssessment = normalizeLessonContentText(String(act.assessment || ""));
    const actQuestions = Array.isArray(act.questions)
      ? act.questions.map(q => normalizeLessonContentText(q == null ? "" : String(q))).filter(Boolean)
      : [];

    const leftCol = [
      new Paragraph({ text: `${actNumber}. ${actName}`, bold: true, spacing: { after: 40 } })
    ];
    if (actExpectedProducts) {
      appendSplitParagraphs(leftCol, actExpectedProducts.split("\n").filter(Boolean), (line, lineIdx) => ({
        text: lineIdx === 0 ? `Sản phẩm: ${line}` : line,
        italics: true,
        color: "0284C7",
        spacing: { after: 40 }
      }));
    }

    const midCol = [];
    const teacherLines = actTeacher ? actTeacher.split("\n").filter(Boolean) : [];
    if (teacherLines.length > 0) {
      appendSplitParagraphs(midCol, teacherLines, (line, lineIdx, len) => ({
        text: line,
        spacing: { after: lineIdx === len - 1 ? 60 : 40 }
      }));
    } else {
      midCol.push(new Paragraph({ text: "", spacing: { after: 60 } }));
    }
    if (actQuestions.length > 0) {
      midCol.push(new Paragraph({ text: "Câu hỏi gợi mở:", bold: true, spacing: { before: 40, after: 20 } }));
      appendBulletParagraphs(midCol, actQuestions, "– ", { after: 20 });
    }
    if (actDiff) {
      appendSplitParagraphs(midCol, actDiff.split("\n").filter(Boolean), (line, lineIdx, len) => ({
        text: `${lineIdx === 0 ? "[Phân hóa: " : ""}${line}${lineIdx === len - 1 ? "]" : ""}`,
        italics: true,
        color: "16A34A",
        spacing: lineIdx === 0 ? { before: 40 } : { after: 20 }
      }));
    }

    const rightCol = [];
    const studentLines = actStudent ? actStudent.split("\n").filter(Boolean) : [];
    if (studentLines.length > 0) {
      appendSplitParagraphs(rightCol, studentLines, (line, lineIdx, len) => ({
        text: line,
        spacing: { after: lineIdx === len - 1 ? 60 : 40 }
      }));
    } else {
      rightCol.push(new Paragraph({ text: "", spacing: { after: 60 } }));
    }
    if (actAssessment) {
      appendSplitParagraphs(rightCol, actAssessment.split("\n").filter(Boolean), (line, lineIdx, len) => ({
        text: `${lineIdx === 0 ? "[Đánh giá: " : ""}${line}${lineIdx === len - 1 ? "]" : ""}`,
        italics: true,
        color: "D97706",
        spacing: lineIdx === 0 ? { before: 40 } : { after: 20 }
      }));
    }

    tableRows.push(new TableRow({
      children: [
        new TableCell({ width: { size: 30, type: WidthType.PERCENTAGE }, children: leftCol }),
        new TableCell({ width: { size: 40, type: WidthType.PERCENTAGE }, children: midCol }),
        new TableCell({ width: { size: 30, type: WidthType.PERCENTAGE }, children: rightCol })
      ]
    }));
  });

  const upperSubject = subject.toUpperCase();
  const upperLessonTitle = lessonTitle.toUpperCase();

  const headerParagraphs = [
    new Paragraph({
      text: "KẾ HOẠCH BÀI DẠY",
      bold: true,
      alignment: AlignmentType.CENTER,
      heading: HeadingLevel.HEADING_1,
      spacing: { after: 120 }
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({ text: `Môn: ${upperSubject}`, bold: true }),
        new TextRun({ text: " - Lớp: " + grade, bold: true })
      ],
      spacing: { after: 60 }
    })
  ];

  if (scheduleMetaParts.length > 0) {
    headerParagraphs.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({ text: scheduleMetaParts.join(" • "), italics: true, color: "475569" })
      ],
      spacing: { after: 80 }
    }));
  }

  headerParagraphs.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [
      new TextRun({ text: `Tên bài: ${upperLessonTitle}`, bold: true, size: 28 }),
      ...(lessonPart ? [new TextRun({ text: ` (${lessonPart})`, bold: true, size: 28 })] : [])
    ],
    spacing: { after: groundingMode === "curriculum_ai" ? 80 : 200 }
  }));

  if (groundingMode === "curriculum_ai") {
    headerParagraphs.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({
          text: "Ghi chú: Tiết học được biên soạn theo chuẩn Chương trình GDPT 2018 (chưa đối chiếu tệp SGK PDF).",
          italics: true,
          size: 24,
          color: "64748B"
        })
      ],
      spacing: { after: 160 }
    }));
  }

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: {
            font: "Times New Roman",
            size: 28 // Cỡ chữ 14 toàn bộ
          }
        }
      }
    },
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
        }
      },
      children: [
        ...headerParagraphs,

        new Paragraph({ text: "I. YÊU CẦU CẦN ĐẠT", bold: true, heading: HeadingLevel.HEADING_2, spacing: { before: 140, after: 80 } }),
        ...reqLines,

        new Paragraph({ text: "II. ĐỒ DÙNG DẠY HỌC", bold: true, heading: HeadingLevel.HEADING_2, spacing: { before: 140, after: 80 } }),
        ...matLines,

        new Paragraph({ text: "III. CÁC HOẠT ĐỘNG DẠY HỌC", bold: true, heading: HeadingLevel.HEADING_2, spacing: { before: 140, after: 120 } }),
        new Table({
          rows: tableRows,
          width: { size: 100, type: WidthType.PERCENTAGE }
        }),

        new Paragraph({ text: "IV. ĐIỀU CHỈNH SAU BÀI DẠY:", bold: true, heading: HeadingLevel.HEADING_2, spacing: { before: 180, after: 80 } }),
        new Paragraph({ text: ".".repeat(95), spacing: { after: 60 } }),
        new Paragraph({ text: ".".repeat(95), spacing: { after: 120 } })
      ]
    }]
  });

  return Packer.toBuffer(doc);
}

/**
 * Builds a single week_run_item into a Word DOCX Buffer strictly in RAM
 * (NO disk writes, NO DB status/artifact mutation).
 */
async function renderWeekRunItemDocxBuffer(params = {}) {
  const { item, run, profile = {}, db = getTeacherDatabase(), storage = getTeacherStorage(), options = {} } = params;
  if (!item || !item.id) {
    throw new Error("Thiếu thông tin item để dựng file Word.");
  }

  const planId = item.generated_plan_id || item.generatedPlanId;
  const glp = planId ? db.getGeneratedLessonPlan(planId) : null;
  const rawSub = item.original_subject || item.originalSubject || item.subject || "";
  const canonicalSub = item.canonical_subject || item.canonicalSubject || rawSub || "";
  const specTeachers = (profile && profile.specialistTeachers) || {};
  const isSpecialistByProfile = Object.keys(specTeachers).some(k =>
    matchesSpecialistSubject(k, canonicalSub) || matchesSpecialistSubject(k, rawSub)
  );

  const isSpecialist = Boolean(
    item.status === "skipped_specialist" ||
    item.is_specialist ||
    item.isSpecialist ||
    item.teacher_type === "specialist" ||
    item.teacherType === "specialist" ||
    isSpecialistByProfile ||
    (profile && profile.subjectOwnership && (
      profile.subjectOwnership[canonicalSub] === "specialist" ||
      profile.subjectOwnership[rawSub] === "specialist"
    ))
  );

  // If item is a specialist subject or has no AI plan, generate standard specialist header DOCX
  if (isSpecialist || !glp || !glp.plan) {
    const rawSub = item.original_subject || item.originalSubject || item.subject || "";
    const canonicalSub = item.canonical_subject || item.canonicalSubject || rawSub || "MonHoc";
    const schedulePeriod = item.schedule_period || item.schedulePeriod || 1;
    const renderId = crypto.randomUUID().slice(0, 8);
    const cleanSub = slugifyVietnamese(canonicalSub).replace(/[^a-zA-Z0-9]/g, "");
    const filename = `Tiet_${String(schedulePeriod).padStart(2, "0")}_${cleanSub}_ChuyenMon_${renderId}.docx`;
    const specialistBuf = await createSpecialistHeaderDocxBuffer({ item, profile });
    return {
      buffer: specialistBuf,
      filename,
      usedTemplate: "Specialist Header"
    };
  }

  const plan = glp.plan;
  const grade = (plan.identity && plan.identity.grade) || (profile && profile.grade) || "3";
  const rawSubject = item.original_subject || item.originalSubject || item.subject || "";
  const canonicalSubj = item.canonical_subject || item.canonicalSubject || (plan.identity && plan.identity.subject) || "Môn học";
  const { isReinforcementSubject } = require("../utils");
  const subject = (rawSubject && isReinforcementSubject(rawSubject)) ? rawSubject : (canonicalSubj || rawSubject);
  const lessonTitle = item.lesson_title || item.lessonTitle || (plan.identity && plan.identity.lessonTitle) || "bai";
  const lessonPart = item.lesson_part || item.lessonPart || "";
  const schedulePeriod = item.schedule_period || item.schedulePeriod || 1;
  const teachingDate = item.teaching_date || item.teachingDate || "";
  const dayOfWeek = item.day_of_week || item.dayOfWeek || "";
  const weekNumber = (run && (run.week_number || run.weekNumber)) || options.weekNumber || 1;

  let renderedBuf = null;
  let usedTemplate = null;

  // 1. Try finding template in DB
  const template = db.getSubjectTemplateBySubject ? db.getSubjectTemplateBySubject(subject, grade) : null;

  if (template && template.docx_path && fs.existsSync(template.docx_path)) {
    try {
      const origBuf = fs.readFileSync(template.docx_path);
      let analysis = template.analyzed;
      if (!analysis && template.analysis_json) {
        try { analysis = JSON.parse(template.analysis_json); } catch (_) {}
      }
      if (!analysis) {
        analysis = await analyzeWordTemplate(origBuf);
      }

      const zip = await JSZip.loadAsync(origBuf);
      const docXmlEntry = zip.file("word/document.xml");
      if (docXmlEntry) {
        const origDocXml = await docXmlEntry.async("string");
        const scheduleItem = {
          id: item.schedule_item_id || item.scheduleItemId || item.id,
          week_number: weekNumber,
          period_number: schedulePeriod,
          date: teachingDate,
          day_of_week: dayOfWeek,
          subject,
          lesson_title: lessonTitle,
          lesson_part: lessonPart,
          lesson_number: item.lesson_number || item.lessonNumber || null
        };

        const updatedDocXml = editDocumentXml(origDocXml, {
          plan,
          scheduleItem,
          analysis,
          options: {
            semester: profile.semester || "1",
            weekNumber,
            periodNumber: schedulePeriod,
            date: teachingDate
          }
        });

        zip.file("word/document.xml", updatedDocXml);
        renderedBuf = await zip.generateAsync({
          type: "nodebuffer",
          compression: "DEFLATE",
          compressionOptions: { level: 6 }
        });
        usedTemplate = template.name || path.basename(template.docx_path);
      }
    } catch (_) {
      renderedBuf = null;
    }
  }

  // 2. Programmatic fallback generator if no template or template render failed
  if (!renderedBuf) {
    const scheduleItem = {
      lesson_title: lessonTitle,
      canonical_subject: subject,
      lesson_part: lessonPart,
      schedule_period: schedulePeriod,
      teaching_date: teachingDate,
      day_of_week: dayOfWeek
    };
    renderedBuf = await createBuiltinLessonPlanDocxV2(plan, scheduleItem, profile);
    usedTemplate = "Builtin High-Fidelity Generator";
  }

  const renderId = crypto.randomUUID().slice(0, 8);
  const cleanSub = slugifyVietnamese(subject).replace(/[^a-zA-Z0-9]/g, "");
  const cleanTitle = slugifyVietnamese(lessonTitle || "bai").slice(0, 25).replace(/[^a-zA-Z0-9-]/g, "");
  const partStr = lessonPart ? `_${slugifyVietnamese(lessonPart).replace(/[^a-zA-Z0-9]/g, "")}` : "";
  const filename = `Tiet_${String(schedulePeriod).padStart(2, "0")}_${cleanSub}_${cleanTitle}${partStr}_${renderId}.docx`;

  return {
    buffer: renderedBuf,
    filename,
    usedTemplate
  };
}

/**
 * Renders a single week_run_item into a Word DOCX artifact on disk and updates DB.
 * Prefers subject template if available; falls back to high-fidelity builtin generator.
 */
async function renderWeekRunItemDocx(params = {}) {
  const { item, run, profile = {}, db = getTeacherDatabase(), storage = getTeacherStorage(), options = {} } = params;
  const { buffer: renderedBuf, filename, usedTemplate } = await renderWeekRunItemDocxBuffer({
    item,
    run,
    profile,
    db,
    storage,
    options
  });

  // Atomically write file to storage
  const finalDir = storage.paths.lessonPlans;
  const tempPath = path.join(storage.paths.temp, `${crypto.randomUUID()}.tmp`);
  fs.writeFileSync(tempPath, renderedBuf);
  try {
    const fd = fs.openSync(tempPath, "r+");
    fs.fsyncSync(fd);
    fs.closeSync(fd);
  } catch (_) {}

  const finalPath = path.join(finalDir, filename);
  fs.renameSync(tempPath, finalPath);

  // Update DB
  db.updateWeekRunItem(item.id, {
    status: "rendered",
    docxArtifactId: filename
  });

  return {
    filename,
    docxArtifactPath: finalPath,
    buffer: renderedBuf,
    usedTemplate
  };
}

/**
 * Builds weekly schedule summary document (Tong_hop_tuan_XX.docx).
 */
async function buildWeekSummaryDocx(params = {}) {
  const { run = {}, items = [], profile = {} } = params;
  const weekNumber = run.week_number || 1;
  const schoolName = profile.school || "Trường Tiểu học";
  const teacherName = profile.teacher || "Giáo viên";
  const className = profile.className || "3A";
  const grade = profile.grade || "3";
  const schoolYear = profile.schoolYear || "2026-2027";

  const rows = [
    new TableRow({
      tableHeader: true,
      children: [
        new TableCell({ width: { size: 6, type: WidthType.PERCENTAGE }, shading: { fill: "E2E8F0" }, children: [new Paragraph({ text: "STT", bold: true, alignment: AlignmentType.CENTER })] }),
        new TableCell({ width: { size: 10, type: WidthType.PERCENTAGE }, shading: { fill: "E2E8F0" }, children: [new Paragraph({ text: "Thứ", bold: true, alignment: AlignmentType.CENTER })] }),
        new TableCell({ width: { size: 8, type: WidthType.PERCENTAGE }, shading: { fill: "E2E8F0" }, children: [new Paragraph({ text: "Tiết", bold: true, alignment: AlignmentType.CENTER })] }),
        new TableCell({ width: { size: 16, type: WidthType.PERCENTAGE }, shading: { fill: "E2E8F0" }, children: [new Paragraph({ text: "Môn học", bold: true, alignment: AlignmentType.CENTER })] }),
        new TableCell({ width: { size: 30, type: WidthType.PERCENTAGE }, shading: { fill: "E2E8F0" }, children: [new Paragraph({ text: "Tên bài dạy", bold: true, alignment: AlignmentType.CENTER })] }),
        new TableCell({ width: { size: 12, type: WidthType.PERCENTAGE }, shading: { fill: "E2E8F0" }, children: [new Paragraph({ text: "Phân môn / Tiết", bold: true, alignment: AlignmentType.CENTER })] }),
        new TableCell({ width: { size: 18, type: WidthType.PERCENTAGE }, shading: { fill: "E2E8F0" }, children: [new Paragraph({ text: "Trạng thái", bold: true, alignment: AlignmentType.CENTER })] })
      ]
    })
  ];

  items.forEach((it, idx) => {
    let statusText = "Đã tạo giáo án";
    let statusColor = "16A34A";
    if (it.status === "skipped_specialist") {
      statusText = "Bỏ qua (GVBM)";
      statusColor = "64748B";
    } else if (it.status === "waiting_for_input" || it.blocked_reason) {
      statusText = "Chờ bổ sung";
      statusColor = "DC2626";
    }

    rows.push(new TableRow({
      children: [
        new TableCell({ width: { size: 6, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: String(idx + 1), alignment: AlignmentType.CENTER })] }),
        new TableCell({ width: { size: 10, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: it.day_of_week || "" })] }),
        new TableCell({ width: { size: 8, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: String(it.schedule_period || ""), alignment: AlignmentType.CENTER })] }),
        new TableCell({ width: { size: 16, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: it.canonical_subject || it.original_subject || "", bold: true })] }),
        new TableCell({ width: { size: 30, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: it.lesson_title || "" })] }),
        new TableCell({ width: { size: 12, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: it.lesson_part || "-" })] }),
        new TableCell({ width: { size: 18, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: statusText, color: statusColor, bold: true })] })
      ]
    }));
  });

  const doc = new Document({
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
        }
      },
      children: [
        new Paragraph({
          text: `BẢNG TỔNG HỢP KẾ HOẠCH DẠY HỌC TUẦN ${weekNumber}`,
          bold: true,
          alignment: AlignmentType.CENTER,
          heading: HeadingLevel.HEADING_1,
          spacing: { after: 120 }
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: `${schoolName}  |  Lớp: ${className} (Khối ${grade})  |  Năm học: ${schoolYear}`, italics: true })
          ],
          spacing: { after: 60 }
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: `Giáo viên chủ nhiệm / phụ trách: ${teacherName}`, bold: true })
          ],
          spacing: { after: 200 }
        }),
        new Table({
          rows,
          width: { size: 100, type: WidthType.PERCENTAGE }
        })
      ]
    }]
  });

  return Packer.toBuffer(doc);
}

/**
 * Builds HTML pedagogical QA and inspection report (Bao_cao_kiem_tra.html).
 */
function buildInspectionReportHtml(params = {}) {
  const { run = {}, items = [], profile = {}, manifest = {}, db = null } = params;
  const weekNumber = escapeHtml(run.week_number || run.weekNumber || 1);
  const schoolName = escapeHtml(profile.school || "Trường Tiểu học");
  const teacherName = escapeHtml(profile.teacher || "Giáo viên");
  const className = escapeHtml(profile.className || "3A");
  const grade = escapeHtml(profile.grade || "3");

  const total = items.length;
  const ready = items.filter(it => it.status === "rendered" || it.status === "qa_passed").length;
  const skipped = items.filter(it => it.status === "skipped_specialist").length;
  const blocked = total - ready - skipped;

  const itemRows = items.map((it, idx) => {
    const isSkipped = it.status === "skipped_specialist";
    const isFailed = it.status === "failed";
    const isReview = it.status === "needs_review";
    const isReady = it.status === "rendered" || it.status === "qa_passed";

    let statusBadge;
    if (isSkipped) {
      statusBadge = '<span style="color:#64748b;font-weight:600;">Bỏ qua (GVBM)</span>';
    } else if (isReady) {
      statusBadge = '<span style="color:#16a34a;font-weight:600;">✓ Đạt kiểm tra</span>';
    } else if (isReview) {
      statusBadge = '<span style="color:#d97706;font-weight:600;">⚠ Cần rà soát</span>';
    } else if (isFailed) {
      statusBadge = '<span style="color:#dc2626;font-weight:600;">✗ Lỗi soạn</span>';
    } else {
      statusBadge = '<span style="color:#dc2626;font-weight:600;">Chờ xử lý</span>';
    }

    const rawBlockedReason = it.blocked_reason || it.blockedReason || "";
    let checkDetailsText = "";

    if (isSkipped) {
      checkDetailsText = rawBlockedReason || "Giáo viên bộ môn giảng dạy theo phân công";
    } else if (isFailed) {
      checkDetailsText = rawBlockedReason || "Gặp lỗi trong quá trình soạn giáo án";
    } else if (!isReady && !isReview) {
      checkDetailsText = rawBlockedReason || "Chờ bổ sung dữ liệu hoặc quyết định xử lý";
    } else {
      const detailParts = [];
      let glp = null;
      const planId = it.generated_plan_id || it.generatedPlanId;
      if (db && typeof db.getGeneratedLessonPlan === "function" && planId) {
        try { glp = db.getGeneratedLessonPlan(planId); } catch (_) {}
      }

      const plan = glp && glp.plan ? glp.plan : null;
      const qaSummary = plan && plan.metadata ? plan.metadata.qaSummary : null;
      const duration = plan && plan.identity && plan.identity.totalDurationMinutes
        ? `${plan.identity.totalDurationMinutes}p`
        : null;
      if (duration) detailParts.push(`Thời lượng: ${duration}`);

      const groundingMode = plan && plan.metadata ? plan.metadata.groundingMode : null;
      const bundle = it.sourceBundle || null;
      if (groundingMode === "textbook") {
        detailParts.push("Nguồn: Đối chiếu SGK");
      } else if (groundingMode === "curriculum_ai" || (bundle && bundle.supplementalPolicy === "curriculum_ai_fallback")) {
        detailParts.push("Nguồn: CT GDPT 2018 (AI bổ sung)");
      } else if (bundle && Array.isArray(bundle.references) && bundle.references.length > 0) {
        detailParts.push(`Nguồn: ${bundle.references.map(r => r.title || r.type).slice(0, 2).join(", ")}`);
      }

      if (qaSummary) {
        const qaFlags = [];
        if (qaSummary.durationVerified) qaFlags.push("Khớp thời lượng");
        if (qaSummary.genericPhrasesClean) qaFlags.push("Không sáo rỗng");
        if (qaSummary.mathVerified) qaFlags.push("Toán học chuẩn");
        if (qaSummary.differentiationVerified) qaFlags.push("Có phân hóa");
        if (qaFlags.length > 0) detailParts.push(qaFlags.join(", "));
      }

      if (glp && Array.isArray(glp.qaWarnings) && glp.qaWarnings.length > 0) {
        detailParts.push(`Cảnh báo QA: ${glp.qaWarnings.length}`);
      }
      if (it.status === "rendered") {
        detailParts.push("Đã dựng DOCX");
      } else if (it.status === "qa_passed") {
        detailParts.push("Đã qua QA sư phạm");
      }
      if (rawBlockedReason) {
        detailParts.push(`Ghi chú: ${rawBlockedReason}`);
      }

      checkDetailsText = detailParts.length > 0
        ? detailParts.join(" | ")
        : (it.lesson_type || it.lessonType ? `Loại tiết: ${it.lesson_type || it.lessonType}` : "Đã hoàn tất kiểm định V2");
    }

    const safeDay = escapeHtml(it.day_of_week || it.dayOfWeek || "");
    const safePeriod = escapeHtml(it.schedule_period || it.schedulePeriod || "");
    const safeSubject = escapeHtml(it.canonical_subject || it.canonicalSubject || it.original_subject || it.originalSubject || "");
    const safeTitle = escapeHtml(it.lesson_title || it.lessonTitle || "");
    const safeDetails = escapeHtml(checkDetailsText);

    return `
      <tr style="border-bottom: 1px solid #e2e8f0;">
        <td style="padding: 8px; text-align: center;">${idx + 1}</td>
        <td style="padding: 8px;">${safeDay}</td>
        <td style="padding: 8px; text-align: center;">${safePeriod}</td>
        <td style="padding: 8px; font-weight: 600;">${safeSubject}</td>
        <td style="padding: 8px;">${safeTitle}</td>
        <td style="padding: 8px;">${statusBadge}</td>
        <td style="padding: 8px; font-size: 12px; color: #475569;">${safeDetails}</td>
      </tr>
    `;
  }).join("");

  return `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8">
  <title>Báo Cáo Kiểm Tra Giáo Án Tuần ${weekNumber}</title>
  <style>
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif; margin: 24px; color: #1e293b; background: #f8fafc; }
    .card { background: white; border-radius: 8px; box-shadow: 0 1px 3px rgba(0,0,0,0.1); padding: 24px; margin-bottom: 20px; }
    h1 { margin-top: 0; color: #0f172a; font-size: 20px; }
    h2 { color: #334155; font-size: 16px; border-bottom: 2px solid #e2e8f0; padding-bottom: 6px; }
    .kpi-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin: 16px 0; }
    .kpi-box { padding: 12px; border-radius: 6px; text-align: center; }
    .kpi-val { font-size: 24px; font-weight: 700; }
    table { width: 100%; border-collapse: collapse; margin-top: 12px; font-size: 13px; }
    th { background: #f1f5f9; padding: 10px 8px; text-align: left; font-weight: 600; color: #475569; }
  </style>
</head>
<body>
  <div class="card">
    <h1>BÁO CÁO KIỂM TRA CHẤT LƯỢNG GIÁO ÁN TUẦN ${weekNumber}</h1>
    <p style="color: #64748b; font-size: 14px; margin: 0;">${schoolName} - Lớp ${className} (Khối ${grade}) | Giáo viên: ${teacherName}</p>
    
    <div class="kpi-grid">
      <div class="kpi-box" style="background: #e0f2fe; color: #0369a1;">
        <div>Tổng số tiết lịch</div>
        <div class="kpi-val">${total}</div>
      </div>
      <div class="kpi-box" style="background: #dcfce7; color: #15803d;">
        <div>Đã tạo giáo án</div>
        <div class="kpi-val">${ready}</div>
      </div>
      <div class="kpi-box" style="background: #f1f5f9; color: #475569;">
        <div>Bỏ qua (GVBM)</div>
        <div class="kpi-val">${skipped}</div>
      </div>
      <div class="kpi-box" style="background: ${blocked > 0 ? '#fee2e2' : '#f8fafc'}; color: ${blocked > 0 ? '#b91c1c' : '#94a3b8'};">
        <div>Chờ bổ sung</div>
        <div class="kpi-val">${blocked}</div>
      </div>
    </div>
  </div>

  <div class="card">
    <h2>1. Danh sách kiểm tra chất lượng từng tiết học</h2>
    <table>
      <thead>
        <tr>
          <th style="width: 40px; text-align: center;">STT</th>
          <th style="width: 80px;">Thứ</th>
          <th style="width: 50px; text-align: center;">Tiết</th>
          <th style="width: 140px;">Môn học</th>
          <th>Tên bài</th>
          <th style="width: 140px;">Trạng thái</th>
          <th>Chi tiết kiểm định</th>
        </tr>
      </thead>
      <tbody>
        ${itemRows}
      </tbody>
    </table>
  </div>
</body>
</html>`;
}

/**
 * Packages the week run into a ZIP package.
 */
async function packageWeekRunZip(params = {}) {
  const { runId, db = getTeacherDatabase(), storage = getTeacherStorage(), options = {} } = params;
  if (!runId) {
    throw new Error("Thiếu runId để đóng gói ZIP tuần.");
  }

  const run = db.getWeekRun(runId);
  if (!run) {
    throw new Error(`Không tìm thấy phiên soạn tuần: ${runId}`);
  }

  const items = db.getWeekRunItems(runId);
  const profile = run.profile || (run.profile_snapshot_json ? JSON.parse(run.profile_snapshot_json) : db.getTeachingProfileV2());

  // 1. Ensure all generated items have DOCX rendered
  for (const it of items) {
    if (it.generated_plan_id && it.status !== "rendered" && it.status !== "skipped_specialist") {
      await renderWeekRunItemDocx({ item: it, run, profile, db, storage, options });
    }
  }

  // Refresh items from DB
  const refreshedItems = db.getWeekRunItems(runId);
  const readyItems = refreshedItems.filter(it => it.status === "rendered" || it.status === "qa_passed");
  const skippedItems = refreshedItems.filter(it => it.status === "skipped_specialist");
  const blockedItems = refreshedItems.filter(it => it.status !== "rendered" && it.status !== "qa_passed" && it.status !== "skipped_specialist");

  const isPartial = blockedItems.length > 0;
  if (!options.allowPartial && isPartial) {
    const err = new Error(`Kế hoạch tuần còn ${blockedItems.length} tiết chưa sẵn sàng. Cần bật allowPartial=true để xuất gói một phần.`);
    err.code = "WEEK_EXPORT_BLOCKED";
    err.blockedItems = blockedItems;
    throw err;
  }

  const weekNumStr = String(run.week_number || 1).padStart(2, "0");
  const folderName = `Giao_an_Tuan_${weekNumStr}`;
  const zip = new JSZip();

  const manifestFiles = [];

  // 2. Add rendered DOCX plans
  for (const it of readyItems) {
    const docxName = it.docx_artifact_id;
    const docxPath = path.join(storage.paths.lessonPlans, docxName);
    if (fs.existsSync(docxPath)) {
      const buf = fs.readFileSync(docxPath);
      const daySlug = getDaySlug(it.day_of_week);
      const entryName = `${folderName}/${daySlug}/${docxName}`;
      zip.file(entryName, buf);
      manifestFiles.push({
        scheduleItemId: it.schedule_item_id || it.id,
        subject: it.canonical_subject,
        lessonTitle: it.lesson_title,
        dayOfWeek: it.day_of_week,
        period: it.schedule_period,
        zipEntry: entryName,
        sha256: sha256(buf),
        sizeBytes: buf.length
      });
    }
  }

  // 3. Add Tong_hop_tuan_XX.docx
  const summaryBuf = await buildWeekSummaryDocx({ run, items: refreshedItems, profile });
  const summaryEntry = `${folderName}/Tong_hop_tuan_${weekNumStr}.docx`;
  zip.file(summaryEntry, summaryBuf);

  // 4. Build manifest
  const manifest = {
    version: WEEK_EXPORT_V2_VERSION,
    runId,
    weekNumber: run.week_number || 1,
    schoolYear: profile.schoolYear || "2026-2027",
    scope: isPartial ? "partial" : "complete",
    stats: {
      total: refreshedItems.length,
      ready: readyItems.length,
      skippedSpecialist: skippedItems.length,
      blocked: blockedItems.length
    },
    skippedItems: skippedItems.map(it => ({
      scheduleItemId: it.schedule_item_id || it.id,
      subject: it.canonical_subject,
      lessonTitle: it.lesson_title,
      reason: it.blocked_reason || "GVBM dạy"
    })),
    blockedItems: blockedItems.map(it => ({
      scheduleItemId: it.schedule_item_id || it.id,
      subject: it.canonical_subject,
      lessonTitle: it.lesson_title,
      status: it.status,
      blockedReason: it.blocked_reason
    })),
    files: manifestFiles,
    generatedAt: new Date().toISOString()
  };

  // 5. Add Bao_cao_kiem_tra.html
  const reportHtml = buildInspectionReportHtml({ run, items: refreshedItems, profile, manifest, db });
  const reportEntry = `${folderName}/Bao_cao_kiem_tra.html`;
  zip.file(reportEntry, reportHtml);

  // 6. Add manifest.json
  zip.file("manifest.json", JSON.stringify(manifest, null, 2));

  // 7. Generate ZIP buffer
  const zipBuffer = await zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 }
  });

  const zipSha = sha256(zipBuffer);
  const dateStr = run.start_date || new Date().toISOString().slice(0, 10);
  const zipSuffix = isPartial ? "_MOT_PHAN" : "";
  const zipFilename = `Giao_an_Tuan_${weekNumStr}_${dateStr}${zipSuffix}.zip`;

  // 8. Atomic file write
  const tempPath = path.join(storage.paths.temp, `${crypto.randomUUID()}.tmp`);
  fs.writeFileSync(tempPath, zipBuffer);
  try {
    const fd = fs.openSync(tempPath, "r+");
    fs.fsyncSync(fd);
    fs.closeSync(fd);
  } catch (_) {}

  const finalZipPath = path.join(storage.paths.weekExports, zipFilename);
  fs.renameSync(tempPath, finalZipPath);

  // 9. Update week_run diagnostics
  const currentRun = db.getWeekRun(runId);
  const existingDiag = currentRun.diagnostics || {};
  existingDiag.export = {
    zipArtifactPath: finalZipPath,
    zipFilename,
    zipSha256: zipSha,
    isPartial,
    readyCount: readyItems.length,
    skippedCount: skippedItems.length,
    blockedCount: blockedItems.length,
    exportedAt: new Date().toISOString()
  };

  db.updateWeekRun(runId, {
    diagnostics: existingDiag
  });

  return {
    success: true,
    zipArtifactPath: finalZipPath,
    zipFilename,
    zipSha256: zipSha,
    manifest,
    isPartial,
    readyCount: readyItems.length,
    skippedCount: skippedItems.length,
    blockedCount: blockedItems.length
  };
}

module.exports = {
  WEEK_EXPORT_V2_VERSION,
  createSpecialistHeaderDocxBuffer,
  createBuiltinLessonPlanDocxV2,
  renderWeekRunItemDocxBuffer,
  renderWeekRunItemDocx,
  buildWeekSummaryDocx,
  buildInspectionReportHtml,
  packageWeekRunZip
};

"use strict";

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, AlignmentType, HeadingLevel, BorderStyle
} = require("docx");
const Docxtemplater = require("docxtemplater");
const PizZip = require("pizzip");
const fs = require("fs");
const path = require("path");
const { getTeacherStorage } = require("./storage");
const { getTeacherDatabase } = require("./db");

function createBuiltinLessonPlanDocx(planData) {
  const objectivesKnowledge = (planData.objectives && Array.isArray(planData.objectives.knowledge))
    ? planData.objectives.knowledge.map(k => new Paragraph({ text: `• ${k}`, spacing: { after: 100 } }))
    : [new Paragraph({ text: "• Nắm vững kiến thức trọng tâm của bài học." })];

  const objectivesSkills = (planData.objectives && Array.isArray(planData.objectives.skills))
    ? planData.objectives.skills.map(s => new Paragraph({ text: `• ${s}`, spacing: { after: 100 } }))
    : [new Paragraph({ text: "• Rèn luyện kỹ năng thực hành và tư duy." })];

  const objectivesQualities = (planData.objectives && Array.isArray(planData.objectives.qualities))
    ? planData.objectives.qualities.map(q => new Paragraph({ text: `• ${q}`, spacing: { after: 100 } }))
    : [new Paragraph({ text: "• Chăm chỉ, trách nhiệm trong học tập." })];

  // Activity rows
  const activityRows = [
    new TableRow({
      tableHeader: true,
      children: [
        new TableCell({
          width: { size: 25, type: WidthType.PERCENTAGE },
          shading: { fill: "E2E8F0" },
          children: [new Paragraph({ text: "Tiến trình hoạt động", bold: true, alignment: AlignmentType.CENTER })]
        }),
        new TableCell({
          width: { size: 40, type: WidthType.PERCENTAGE },
          shading: { fill: "E2E8F0" },
          children: [new Paragraph({ text: "Hoạt động của Giáo viên", bold: true, alignment: AlignmentType.CENTER })]
        }),
        new TableCell({
          width: { size: 35, type: WidthType.PERCENTAGE },
          shading: { fill: "E2E8F0" },
          children: [new Paragraph({ text: "Hoạt động của Học sinh", bold: true, alignment: AlignmentType.CENTER })]
        })
      ]
    })
  ];

  if (Array.isArray(planData.activities)) {
    planData.activities.forEach(act => {
      const qAndA = (Array.isArray(act.questions) && act.questions.length > 0)
        ? [
            new Paragraph({ text: "Câu hỏi gợi ý:", bold: true, spacing: { before: 120, after: 60 } }),
            ...act.questions.map((q, idx) => new Paragraph({ text: `- ${q}` })),
            ...(Array.isArray(act.answers) && act.answers.length > 0
              ? [new Paragraph({ text: `(Gợi ý: ${act.answers.join("; ")})`, italics: true, color: "475569" })]
              : [])
          ]
        : [];

      const supplementTag = act.isAiSupplemented
        ? [new Paragraph({ text: "[AI đề xuất bổ sung]", italics: true, color: "2563EB", spacing: { before: 80 } })]
        : [];

      const refs = (Array.isArray(act.sourceReferences) && act.sourceReferences.length > 0)
        ? [new Paragraph({ text: `Nguồn SGK: ${act.sourceReferences.map(r => `Trang ${r.pageNumber}`).join(", ")}`, italics: true, color: "059669", spacing: { before: 80 } })]
        : [];

      activityRows.push(new TableRow({
        children: [
          new TableCell({
            width: { size: 25, type: WidthType.PERCENTAGE },
            children: [
              new Paragraph({ text: act.name, bold: true }),
              new Paragraph({ text: `Thời lượng: ${act.durationMinutes} phút`, italics: true, color: "64748B" }),
              ...supplementTag,
              ...refs
            ]
          }),
          new TableCell({
            width: { size: 40, type: WidthType.PERCENTAGE },
            children: [
              new Paragraph({ text: act.teacherActivity || "" }),
              ...qAndA
            ]
          }),
          new TableCell({
            width: { size: 35, type: WidthType.PERCENTAGE },
            children: [
              new Paragraph({ text: act.studentActivity || "" }),
              ...(act.assessment ? [new Paragraph({ text: `Đánh giá: ${act.assessment}`, italics: true, color: "475569", spacing: { before: 100 } })] : [])
            ]
          })
        ]
      }));
    });
  }

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: "Times New Roman", size: 24 } // 12pt
        }
      }
    },
    sections: [{
      properties: {
        page: {
          margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
        }
      },
      children: [
        new Paragraph({
          text: "KẾ HOẠCH BÀI DẠY (GIÁO ÁN)",
          heading: HeadingLevel.TITLE,
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 }
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 300 },
          children: [
            new TextRun({ text: "Tên bài học: ", bold: true }),
            new TextRun({ text: planData.topic || "Bài học mới", bold: true, color: "1E3A8A" })
          ]
        }),
        new Paragraph({
          spacing: { after: 200 },
          children: [
            new TextRun({ text: "Môn học: ", bold: true }),
            new TextRun(`${planData.subject || "Toán học"}    |    `),
            new TextRun({ text: "Cấp/Lớp: ", bold: true }),
            new TextRun(`${planData.grade || "Tiểu học"}    |    `),
            new TextRun({ text: "Thời lượng: ", bold: true }),
            new TextRun(`${planData.totalDuration || 35} phút`)
          ]
        }),
        new Paragraph({
          text: "I. MỤC TIÊU BÀI HỌC",
          heading: HeadingLevel.HEADING_1,
          spacing: { before: 240, after: 120 }
        }),
        new Paragraph({ text: "1. Về kiến thức:", bold: true, spacing: { after: 60 } }),
        ...objectivesKnowledge,
        new Paragraph({ text: "2. Về kỹ năng và năng lực:", bold: true, spacing: { before: 120, after: 60 } }),
        ...objectivesSkills,
        new Paragraph({ text: "3. Về phẩm chất:", bold: true, spacing: { before: 120, after: 60 } }),
        ...objectivesQualities,
        new Paragraph({
          text: "II. TIẾN TRÌNH DẠY HỌC VÀ CÁC HOẠT ĐỘNG",
          heading: HeadingLevel.HEADING_1,
          spacing: { before: 240, after: 140 }
        }),
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: activityRows
        }),
        new Paragraph({
          text: "III. HƯỚNG DẪN VỀ NHÀ VÀ BÀI TẬP VẬN DỤNG",
          heading: HeadingLevel.HEADING_1,
          spacing: { before: 240, after: 120 }
        }),
        ...(Array.isArray(planData.followUpTasks) && planData.followUpTasks.length > 0
          ? planData.followUpTasks.map(t => new Paragraph({ text: `• ${t}`, spacing: { after: 80 } }))
          : [new Paragraph({ text: "• Ôn tập lại nội dung bài học và chuẩn bị bài tiếp theo." })])
      ]
    }]
  });

  return Packer.toBuffer(doc);
}

function fillCustomDocxTemplate(templateBuffer, planData) {
  const zip = new PizZip(templateBuffer);
  const templater = new Docxtemplater(zip, { paragraphLoop: true, linebreaks: true });

  const activities = (planData.activities || []).map(a => ({
    ten: a.name,
    thoi_luong: `${a.durationMinutes} phút`,
    hoat_dong_gv: a.teacherActivity,
    hoat_dong_hs: a.studentActivity,
    cau_hoi: (a.questions || []).join("\n"),
    dap_an: (a.answers || []).join("\n"),
    danh_gia: a.assessment || ""
  }));

  templater.render({
    ten_bai: planData.topic || "",
    mon: planData.subject || "",
    lop: planData.grade || "",
    thoi_luong: `${planData.totalDuration || 35} phút`,
    muc_tieu_kien_thuc: ((planData.objectives && planData.objectives.knowledge) || []).join("\n• "),
    muc_tieu_ky_nang: ((planData.objectives && planData.objectives.skills) || []).join("\n• "),
    muc_tieu_pham_chat: ((planData.objectives && planData.objectives.qualities) || []).join("\n• "),
    hoat_dong: activities,
    nhiem_vu_ve_nha: (planData.followUpTasks || []).join("\n• ")
  });

  return templater.getZip().generate({ type: "nodebuffer" });
}

function parseDocxTemplate(buffer) {
  if (!buffer || !Buffer.isBuffer(buffer)) {
    throw new Error("Dữ liệu tệp không hợp lệ.");
  }
  let zip;
  try {
    zip = new PizZip(buffer);
  } catch (err) {
    throw new Error("Không thể mở tệp Word (.docx). Vui lòng đảm bảo tệp không bị hỏng hoặc có mật khẩu.");
  }

  const docXmlFile = zip.file("word/document.xml");
  if (!docXmlFile) {
    throw new Error("Tệp không phải là tài liệu Word (.docx) hợp lệ (thiếu word/document.xml).");
  }
  const xml = docXmlFile.asText();

  // Extract paragraphs
  const paragraphs = [];
  const pRegex = /<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/g;
  let pMatch;
  while ((pMatch = pRegex.exec(xml)) !== null) {
    const pContent = pMatch[1];
    const tRegex = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g;
    let tMatch;
    let pText = "";
    while ((tMatch = tRegex.exec(pContent)) !== null) {
      pText += tMatch[1];
    }
    const clean = pText.trim();
    if (clean) {
      paragraphs.push(clean);
    }
  }

  // Extract table rows if present
  const tableRows = [];
  const trRegex = /<w:tr(?:\s[^>]*)?>([\s\S]*?)<\/w:tr>/g;
  let trMatch;
  while ((trMatch = trRegex.exec(xml)) !== null) {
    const trContent = trMatch[1];
    const tcRegex = /<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/g;
    let tcMatch;
    const cells = [];
    while ((tcMatch = tcRegex.exec(trContent)) !== null) {
      const tcContent = tcMatch[1];
      const tRegex = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g;
      let tMatch;
      let cellText = "";
      while ((tMatch = tRegex.exec(tcContent)) !== null) {
        cellText += tMatch[1];
      }
      cells.push(cellText.trim());
    }
    if (cells.some(c => c.length > 0)) {
      tableRows.push(cells);
    }
  }

  // Detect any template tags e.g. {ten_bai}, {#hoat_dong}
  const tagRegex = /\{([a-zA-Z0-9_#^\/]+)\}/g;
  const detectedTags = [];
  let tagMatch;
  while ((tagMatch = tagRegex.exec(xml)) !== null) {
    const tag = tagMatch[1];
    if (!detectedTags.includes(tag)) {
      detectedTags.push(tag);
    }
  }

  const fullText = paragraphs.join("\n");
  const isDocxtemplaterReady = detectedTags.some(t => t.includes("ten_bai") || t.includes("hoat_dong") || t.includes("muc_tieu"));

  return {
    paragraphCount: paragraphs.length,
    tableRowCount: tableRows.length,
    detectedTags,
    paragraphs: paragraphs.slice(0, 100),
    tableHeaders: tableRows.length > 0 ? tableRows[0] : [],
    fullTextSample: fullText.slice(0, 5000),
    isDocxtemplaterReady
  };
}

async function createSampleTemplateDocx() {
  const doc = new Document({
    sections: [{
      properties: {},
      children: [
        new Paragraph({
          text: "KẾ HOẠCH BÀI DẠY: {ten_bai}",
          heading: HeadingLevel.HEADING_1,
          alignment: AlignmentType.CENTER
        }),
        new Paragraph({
          text: "Môn: {mon}  |  Lớp: {lop}  |  Thời lượng: {thoi_luong}",
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 }
        }),
        new Paragraph({
          text: "I. MỤC TIÊU BÀI HỌC",
          heading: HeadingLevel.HEADING_2
        }),
        new Paragraph({ text: "1. Về kiến thức: {muc_tieu_kien_thuc}" }),
        new Paragraph({ text: "2. Về kỹ năng: {muc_tieu_ky_nang}" }),
        new Paragraph({ text: "3. Về phẩm chất: {muc_tieu_pham_chat}", spacing: { after: 200 } }),
        new Paragraph({
          text: "II. TIẾN TRÌNH DẠY HỌC",
          heading: HeadingLevel.HEADING_2
        }),
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [
            new TableRow({
              children: [
                new TableCell({ width: { size: 25, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: "Hoạt động", bold: true })] }),
                new TableCell({ width: { size: 40, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: "Hoạt động của Giáo viên", bold: true })] }),
                new TableCell({ width: { size: 35, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: "Hoạt động của Học sinh", bold: true })] })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({ width: { size: 25, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: "{#hoat_dong}{ten}\nThời lượng: {thoi_luong}" })] }),
                new TableCell({ width: { size: 40, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: "{hoat_dong_gv}\nCâu hỏi: {cau_hoi}" })] }),
                new TableCell({ width: { size: 35, type: WidthType.PERCENTAGE }, children: [new Paragraph({ text: "{hoat_dong_hs}\nĐánh giá: {danh_gia}{/hoat_dong}" })] })
              ]
            })
          ]
        }),
        new Paragraph({ text: "III. HƯỚNG DẪN VỀ NHÀ", heading: HeadingLevel.HEADING_2, spacing: { before: 200 } }),
        new Paragraph({ text: "{nhiem_vu_ve_nha}" })
      ]
    }]
  });
  return Packer.toBuffer(doc);
}

async function exportLessonPlanDocx(projectId, options = {}) {
  const db = options.db || getTeacherDatabase();
  const storage = options.storage || getTeacherStorage();

  const plan = db.getLessonPlan(projectId);
  if (!plan || !plan.content) {
    throw new Error("Không có dữ liệu giáo án để xuất Word.");
  }

  let templatePath = options.templatePath;
  if (!templatePath) {
    const project = db.getProject(projectId);
    if (project && project.template_id && !project.template_id.startsWith("builtin-")) {
      const tpl = db.getTemplate(project.template_id);
      if (tpl && tpl.file_path && fs.existsSync(tpl.file_path)) {
        templatePath = tpl.file_path;
      }
    }
  }

  let buffer;
  if (templatePath && fs.existsSync(templatePath)) {
    try {
      const tplBuf = fs.readFileSync(templatePath);
      buffer = fillCustomDocxTemplate(tplBuf, plan.content);
    } catch (_) {
      buffer = await createBuiltinLessonPlanDocx(plan.content);
    }
  } else {
    buffer = await createBuiltinLessonPlanDocx(plan.content);
  }

  const filename = `Giao_an_${Date.now()}.docx`;
  const targetPath = storage.getArtifactPath(projectId, filename);
  fs.writeFileSync(targetPath, buffer);

  const artifactId = db.addArtifact(projectId, options.jobId || "", "docx", filename, targetPath, plan.revision);
  return {
    artifactId,
    filename,
    localPath: targetPath,
    downloadUrl: `/api/teacher/artifacts/${artifactId}`
  };
}

module.exports = {
  createBuiltinLessonPlanDocx,
  fillCustomDocxTemplate,
  exportLessonPlanDocx,
  parseDocxTemplate,
  createSampleTemplateDocx
};

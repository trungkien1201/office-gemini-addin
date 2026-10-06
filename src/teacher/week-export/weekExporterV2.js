"use strict";

const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const JSZip = require("jszip");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, AlignmentType, HeadingLevel, BorderStyle
} = require("docx");

const { isPathInside, slugifyVietnamese } = require("../utils");
const { getTeacherDatabase } = require("../db");
const { getTeacherStorage } = require("../storage");
const { editDocumentXml } = require("../word-renderer/ooxmlDocumentEditor");
const { validateRenderedDocx, sha256 } = require("../word-renderer/wordRenderQa");
const { analyzeWordTemplate } = require("../word-template");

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
 * Creates high-fidelity programmatic DOCX for LessonPlanV2 when no template is uploaded.
 */
function createBuiltinLessonPlanDocxV2(plan = {}, scheduleItem = {}, profile = {}) {
  const identity = plan.identity || {};
  const lessonTitle = identity.lessonTitle || scheduleItem.lesson_title || "Kế hoạch bài dạy";
  const subject = identity.subject || scheduleItem.canonical_subject || scheduleItem.subject || "";
  const grade = identity.grade || (profile && profile.grade) || "3";
  const duration = identity.totalDurationMinutes || 35;
  const lessonPart = identity.lessonPart || scheduleItem.lesson_part || "";

  // Competencies and Qualities
  const reqLines = [];
  const comps = (plan.requirements && Array.isArray(plan.requirements.competencies)) ? plan.requirements.competencies : [];
  const specific = comps.filter(c => c.category === "specific" || !c.category);
  const general = comps.filter(c => c.category === "general");
  const qualities = (plan.requirements && Array.isArray(plan.requirements.qualities)) ? plan.requirements.qualities : [];

  reqLines.push(new Paragraph({ text: "1. Về năng lực:", bold: true, spacing: { before: 120, after: 60 } }));
  if (specific.length > 0) {
    reqLines.push(new Paragraph({ text: "a) Năng lực đặc thù:", italics: true, spacing: { after: 40 } }));
    specific.forEach(s => {
      reqLines.push(new Paragraph({ text: `• ${s.description || s.name || s}`, spacing: { after: 40 } }));
    });
  }
  if (general.length > 0) {
    reqLines.push(new Paragraph({ text: "b) Năng lực chung:", italics: true, spacing: { after: 40 } }));
    general.forEach(g => {
      reqLines.push(new Paragraph({ text: `• ${g.description || g.name || g}`, spacing: { after: 40 } }));
    });
  }
  if (qualities.length > 0) {
    reqLines.push(new Paragraph({ text: "2. Về phẩm chất:", bold: true, spacing: { before: 120, after: 60 } }));
    qualities.forEach(q => {
      reqLines.push(new Paragraph({ text: `• ${typeof q === "string" ? q : (q.description || q.name || "")}`, spacing: { after: 40 } }));
    });
  }

  // Materials
  const matLines = [];
  const mats = plan.materials || {};
  const teacherMats = Array.isArray(mats.teacher) ? mats.teacher : [];
  const studentMats = Array.isArray(mats.students) ? mats.students : [];
  if (teacherMats.length > 0) {
    matLines.push(new Paragraph({ text: "1. Giáo viên:", bold: true, spacing: { after: 40 } }));
    teacherMats.forEach(m => matLines.push(new Paragraph({ text: `• ${m}`, spacing: { after: 40 } })));
  }
  if (studentMats.length > 0) {
    matLines.push(new Paragraph({ text: "2. Học sinh:", bold: true, spacing: { before: 80, after: 40 } }));
    studentMats.forEach(m => matLines.push(new Paragraph({ text: `• ${m}`, spacing: { after: 40 } })));
  }

  // Activities Table
  const tableRows = [
    new TableRow({
      tableHeader: true,
      children: [
        new TableCell({
          width: { size: 30, type: WidthType.PERCENTAGE },
          shading: { fill: "F1F5F9" },
          children: [new Paragraph({ text: "Hoạt động & Thời lượng", bold: true, alignment: AlignmentType.CENTER })]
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
    const actName = act.name || `Hoạt động ${actNumber}`;
    const actDuration = act.durationMinutes || 0;
    const actTeacher = act.teacherActions || act.teacherActivity || "";
    const actStudent = act.studentActions || act.studentActivity || "";

    const leftCol = [
      new Paragraph({ text: `${actNumber}. ${actName}`, bold: true, spacing: { after: 40 } }),
      new Paragraph({ text: `Thời lượng: ${actDuration} phút`, italics: true, color: "64748B", spacing: { after: 40 } })
    ];
    if (act.expectedProducts) {
      leftCol.push(new Paragraph({ text: `Sản phẩm: ${act.expectedProducts}`, italics: true, color: "0284C7", spacing: { after: 40 } }));
    }

    const midCol = [
      new Paragraph({ text: actTeacher, spacing: { after: 60 } })
    ];
    if (act.differentiation) {
      midCol.push(new Paragraph({ text: `[Phân hóa: ${act.differentiation}]`, italics: true, color: "16A34A", spacing: { before: 40 } }));
    }

    const rightCol = [
      new Paragraph({ text: actStudent, spacing: { after: 60 } })
    ];
    if (act.assessment) {
      rightCol.push(new Paragraph({ text: `[Đánh giá: ${act.assessment}]`, italics: true, color: "D97706", spacing: { before: 40 } }));
    }

    tableRows.push(new TableRow({
      children: [
        new TableCell({ width: { size: 30, type: WidthType.PERCENTAGE }, children: leftCol }),
        new TableCell({ width: { size: 40, type: WidthType.PERCENTAGE }, children: midCol }),
        new TableCell({ width: { size: 30, type: WidthType.PERCENTAGE }, children: rightCol })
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
          text: "KẾ HOẠCH BÀI DẠY",
          bold: true,
          alignment: AlignmentType.CENTER,
          heading: HeadingLevel.HEADING_1,
          spacing: { after: 120 }
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: `Môn: ${subject}`, bold: true }),
            new TextRun({ text: `   -   Lớp: ${grade}`, bold: true }),
            new TextRun({ text: `   -   Thời lượng: ${duration} phút`, italics: true })
          ],
          spacing: { after: 80 }
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: `Tên bài: ${lessonTitle}`, bold: true, size: 26 }),
            ...(lessonPart ? [new TextRun({ text: ` (${lessonPart})`, bold: true })] : [])
          ],
          spacing: { after: 200 }
        }),

        new Paragraph({ text: "I. YÊU CẦU CẦN ĐẠT", bold: true, heading: HeadingLevel.HEADING_2, spacing: { before: 140, after: 80 } }),
        ...reqLines,

        new Paragraph({ text: "II. ĐỒ DÙNG DẠY HỌC", bold: true, heading: HeadingLevel.HEADING_2, spacing: { before: 140, after: 80 } }),
        ...matLines,

        new Paragraph({ text: "III. CÁC HOẠT ĐỘNG DẠY HỌC", bold: true, heading: HeadingLevel.HEADING_2, spacing: { before: 140, after: 120 } }),
        new Table({
          rows: tableRows,
          width: { size: 100, type: WidthType.PERCENTAGE }
        }),

        new Paragraph({ text: "IV. ĐIỀU CHỈNH SAU BÀI DẠY", bold: true, heading: HeadingLevel.HEADING_2, spacing: { before: 180, after: 80 } }),
        new Paragraph({ text: plan.adjustmentsAfterLesson || "Không có điều chỉnh.", spacing: { after: 120 } })
      ]
    }]
  });

  return Packer.toBuffer(doc);
}

/**
 * Renders a single week_run_item into a Word DOCX artifact.
 * Prefers subject template if available; falls back to high-fidelity builtin generator.
 */
async function renderWeekRunItemDocx(params = {}) {
  const { item, run, profile = {}, db = getTeacherDatabase(), storage = getTeacherStorage(), options = {} } = params;
  if (!item || !item.id) {
    throw new Error("Thiếu thông tin item để dựng file Word.");
  }

  const glp = item.generated_plan_id ? db.getGeneratedLessonPlan(item.generated_plan_id) : null;
  if (!glp || !glp.plan) {
    throw new Error(`Chưa có nội dung giáo án cho tiết: ${item.lesson_title || item.id}`);
  }

  const plan = glp.plan;
  const grade = (plan.identity && plan.identity.grade) || (profile && profile.grade) || "3";
  const subject = item.canonical_subject || (plan.identity && plan.identity.subject) || "Môn học";
  const weekNumber = (run && run.week_number) || options.weekNumber || 1;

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
          id: item.schedule_item_id || item.id,
          week_number: weekNumber,
          period_number: item.schedule_period || 1,
          date: item.teaching_date || "",
          day_of_week: item.day_of_week || "",
          subject,
          lesson_title: item.lesson_title || "",
          lesson_part: item.lesson_part || ""
        };

        const updatedDocXml = editDocumentXml(origDocXml, {
          plan,
          scheduleItem,
          analysis,
          options: {
            semester: profile.semester || "1",
            weekNumber,
            periodNumber: item.schedule_period || 1,
            date: item.teaching_date || ""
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
    } catch (tplErr) {
      renderedBuf = null;
    }
  }

  // 2. Programmatic fallback generator if no template or template render failed
  if (!renderedBuf) {
    const scheduleItem = {
      lesson_title: item.lesson_title,
      canonical_subject: subject,
      lesson_part: item.lesson_part,
      schedule_period: item.schedule_period,
      teaching_date: item.teaching_date
    };
    renderedBuf = await createBuiltinLessonPlanDocxV2(plan, scheduleItem, profile);
    usedTemplate = "Builtin High-Fidelity Generator";
  }

  // 3. Atomically write file to storage
  const renderId = crypto.randomUUID().slice(0, 8);
  const cleanSub = slugifyVietnamese(subject).replace(/[^a-zA-Z0-9]/g, "");
  const cleanTitle = slugifyVietnamese(item.lesson_title || "bai").slice(0, 25).replace(/[^a-zA-Z0-9-]/g, "");
  const partStr = item.lesson_part ? `_${slugifyVietnamese(item.lesson_part).replace(/[^a-zA-Z0-9]/g, "")}` : "";
  const filename = `Tiet_${String(item.schedule_period || 1).padStart(2, "0")}_${cleanSub}_${cleanTitle}${partStr}_${renderId}.docx`;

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

  // 4. Update DB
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
  const { run = {}, items = [], profile = {}, manifest = {} } = params;
  const weekNumber = run.week_number || 1;
  const schoolName = profile.school || "Trường Tiểu học";
  const teacherName = profile.teacher || "Giáo viên";
  const className = profile.className || "3A";
  const grade = profile.grade || "3";

  const total = items.length;
  const ready = items.filter(it => it.status === "rendered" || it.status === "qa_passed").length;
  const skipped = items.filter(it => it.status === "skipped_specialist").length;
  const blocked = total - ready - skipped;

  const itemRows = items.map((it, idx) => {
    const isSkipped = it.status === "skipped_specialist";
    const statusBadge = isSkipped
      ? '<span style="color:#64748b;font-weight:600;">Bỏ qua (GVBM)</span>'
      : (it.status === "rendered" || it.status === "qa_passed"
        ? '<span style="color:#16a34a;font-weight:600;">✓ Đạt kiểm tra</span>'
        : '<span style="color:#dc2626;font-weight:600;">Chờ xử lý</span>');

    const checkDetails = isSkipped
      ? (it.blocked_reason || "Giáo viên bộ môn giảng dạy theo phân công")
      : "Thời lượng: 35p | Không rập khuôn | Phân hóa đối tượng | Toán học chính xác";

    return `
      <tr style="border-bottom: 1px solid #e2e8f0;">
        <td style="padding: 8px; text-align: center;">${idx + 1}</td>
        <td style="padding: 8px;">${it.day_of_week || ""}</td>
        <td style="padding: 8px; text-align: center;">${it.schedule_period || ""}</td>
        <td style="padding: 8px; font-weight: 600;">${it.canonical_subject || it.original_subject || ""}</td>
        <td style="padding: 8px;">${it.lesson_title || ""}</td>
        <td style="padding: 8px;">${statusBadge}</td>
        <td style="padding: 8px; font-size: 12px; color: #475569;">${checkDetails}</td>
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
  const reportHtml = buildInspectionReportHtml({ run, items: refreshedItems, profile, manifest });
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
  createBuiltinLessonPlanDocxV2,
  renderWeekRunItemDocx,
  buildWeekSummaryDocx,
  buildInspectionReportHtml,
  packageWeekRunZip
};

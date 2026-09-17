"use strict";

/**
 * Validates the template analysis result and outputs fatal errors and warnings.
 * Section 25 Template QA invariants.
 */
function validateTemplateAnalysis(analysis) {
  const fatalErrors = [];
  const warnings = [];

  if (!analysis) {
    return {
      isValid: false,
      fatalErrors: [{ code: "INVALID_DOCX", message: "Kết quả phân tích mẫu không tồn tại." }],
      warnings: [],
      needsReview: true
    };
  }

  // Fatal checks
  if (analysis.fatalErrors && Array.isArray(analysis.fatalErrors) && analysis.fatalErrors.length > 0) {
    fatalErrors.push(...analysis.fatalErrors);
  }

  const paragraphs = analysis.paragraphs || [];
  const tables = analysis.tables || [];
  if (paragraphs.length === 0 && tables.length === 0) {
    fatalErrors.push({
      code: "NO_USABLE_STRUCTURE",
      message: "Tệp Word không chứa đoạn văn bản hoặc bảng biểu hợp lệ để phân tích."
    });
  }

  const mappings = analysis.mappings || {};
  const scoredTables = analysis.scoredTables || [];

  // Warnings
  if (!mappings.activityTable || mappings.activityTable.tableIndex === null || mappings.activityTable.tableIndex === undefined) {
    warnings.push({
      code: "ACTIVITY_TABLE_NOT_FOUND",
      message: "Không tìm thấy bảng tiến trình/hoạt động dạy học (cần GV/HS) trong mẫu Word."
    });
  } else {
    if (mappings.activityTable.teacherColumn === null || mappings.activityTable.studentColumn === null || (mappings.activityTable.confidence !== undefined && mappings.activityTable.confidence < 0.70)) {
      warnings.push({
        code: "ACTIVITY_COLUMNS_AMBIGUOUS",
        message: "Không xác định rõ ràng cột Giáo viên và Học sinh trong bảng hoạt động (độ tin cậy < 70%). Cần giáo viên đối soát."
      });
    }
  }

  if (scoredTables.filter(t => t.score >= 50 && !t.isSignature).length > 1) {
    warnings.push({
      code: "MULTIPLE_ACTIVITY_TABLE_CANDIDATES",
      message: "Mẫu chứa nhiều hơn một bảng có cấu trúc giống bảng hoạt động. Vui lòng xác nhận bảng chính xác."
    });
  }

  if (!mappings.lessonTitle || (mappings.lessonTitle.confidence !== undefined && mappings.lessonTitle.confidence < 0.70)) {
    warnings.push({
      code: "LESSON_TITLE_MAPPING_LOW_CONFIDENCE",
      message: "Vị trí tên bài học chưa được nhận diện tự động với độ tin cậy cao."
    });
  }

  if (!mappings.requirementsSection) {
    warnings.push({
      code: "REQUIREMENTS_SECTION_NOT_FOUND",
      message: "Không tìm thấy tiêu đề mục 'I. Yêu cầu cần đạt / Mục tiêu' trong mẫu Word."
    });
  }

  if (!mappings.materialsSection) {
    warnings.push({
      code: "MATERIALS_SECTION_NOT_FOUND",
      message: "Không tìm thấy tiêu đề mục 'II. Đồ dùng dạy học / Chuẩn bị' trong mẫu Word."
    });
  }

  if (!mappings.adjustmentsSection) {
    warnings.push({
      code: "ADJUSTMENTS_SECTION_NOT_FOUND",
      message: "Không tìm thấy tiêu đề mục 'IV. Điều chỉnh sau bài dạy / Rút kinh nghiệm' trong mẫu Word."
    });
  }

  const isValid = fatalErrors.length === 0;
  const needsReview = warnings.length > 0 || !mappings.activityTable || (mappings.activityTable && mappings.activityTable.confidence < 0.90);

  return {
    isValid,
    fatalErrors,
    warnings,
    needsReview
  };
}

module.exports = {
  validateTemplateAnalysis
};

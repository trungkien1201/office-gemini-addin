"use strict";

const WEEK_WORD_EXPORT_VERSION = "1.0.0";

const ITEM_STATES = Object.freeze({
  SKIPPED_SPECIALIST: "SKIPPED_SPECIALIST",
  UNRESOLVED_LESSON: "UNRESOLVED_LESSON",
  PLAN_MISSING: "PLAN_MISSING",
  PLAN_STALE: "PLAN_STALE",
  PLAN_QA_REVIEW_REQUIRED: "PLAN_QA_REVIEW_REQUIRED",
  PLAN_QA_INVALID: "PLAN_QA_INVALID",
  TEMPLATE_MISSING: "TEMPLATE_MISSING",
  TEMPLATE_STALE: "TEMPLATE_STALE",
  TEMPLATE_MAPPING_REVIEW_REQUIRED: "TEMPLATE_MAPPING_REVIEW_REQUIRED",
  WORD_MISSING: "WORD_MISSING",
  WORD_STALE: "WORD_STALE",
  GRADE_NOT_CONFIGURED: "GRADE_NOT_CONFIGURED",
  READY: "READY"
});

const ITEM_STATUS_LABELS = Object.freeze({
  SKIPPED_SPECIALIST: "GVBM, không soạn",
  UNRESOLVED_LESSON: "Chưa đối chiếu SGK",
  PLAN_MISSING: "Chưa có giáo án",
  PLAN_STALE: "Nội dung giáo án đã cũ",
  PLAN_QA_REVIEW_REQUIRED: "Cần duyệt giáo án",
  PLAN_QA_INVALID: "Giáo án không đạt chất lượng",
  TEMPLATE_MISSING: "Chưa có mẫu Word",
  TEMPLATE_STALE: "Mẫu Word đã thay đổi",
  TEMPLATE_MAPPING_REVIEW_REQUIRED: "Cần kiểm tra mapping mẫu Word",
  WORD_MISSING: "Chưa xuất file Word",
  WORD_STALE: "File Word cần tạo lại",
  GRADE_NOT_CONFIGURED: "Khối lớp chưa được cấu hình",
  READY: "Sẵn sàng"
});

function getVietnameseDayOrder(dayOfWeek) {
  if (!dayOfWeek) return 99;
  const s = String(dayOfWeek).toLowerCase().trim();
  if (s.includes("hai") || s.includes("2")) return 2;
  if (s.includes("ba") || s.includes("3")) return 3;
  if (s.includes("tư") || s.includes("tu") || s.includes("4")) return 4;
  if (s.includes("năm") || s.includes("nam") || s.includes("5")) return 5;
  if (s.includes("sáu") || s.includes("sau") || s.includes("6")) return 6;
  if (s.includes("bảy") || s.includes("bay") || s.includes("7")) return 7;
  if (s.includes("nhật") || s.includes("nhat") || s === "cn") return 8;
  const num = parseInt(s, 10);
  if (!isNaN(num) && num >= 2 && num <= 8) return num;
  return 99;
}

module.exports = {
  WEEK_WORD_EXPORT_VERSION,
  ITEM_STATES,
  ITEM_STATUS_LABELS,
  getVietnameseDayOrder
};

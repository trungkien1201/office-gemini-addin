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

const { slugifyVietnamese } = require("../utils");

function getVietnameseDayOrder(dayOfWeek) {
  if (!dayOfWeek) return 99;
  const raw = String(dayOfWeek).trim();
  const singleNum = parseInt(raw, 10);
  if (!isNaN(singleNum) && String(singleNum) === raw && singleNum >= 2 && singleNum <= 8) {
    return singleNum;
  }

  const norm = slugifyVietnamese(raw).toLowerCase().replace(/[^a-z0-9]/g, " ").trim();
  if (!norm) return 99;

  const tokens = norm.split(/\s+/).filter(Boolean);

  if (tokens.includes("bay") || tokens.includes("7") || tokens.includes("t7")) return 7;
  if (tokens.includes("cn") || tokens.includes("nhat") || tokens.includes("8")) return 8;
  if (tokens.includes("hai") || tokens.includes("2") || tokens.includes("t2")) return 2;
  if (tokens.includes("ba") || tokens.includes("3") || tokens.includes("t3")) return 3;
  if (tokens.includes("tu") || tokens.includes("4") || tokens.includes("t4")) return 4;
  if (tokens.includes("nam") || tokens.includes("5") || tokens.includes("t5")) return 5;
  if (tokens.includes("sau") || tokens.includes("6") || tokens.includes("t6")) return 6;

  return 99;
}

module.exports = {
  WEEK_WORD_EXPORT_VERSION,
  ITEM_STATES,
  ITEM_STATUS_LABELS,
  getVietnameseDayOrder
};

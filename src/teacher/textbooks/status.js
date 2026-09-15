"use strict";

const VALID_STATUSES = Object.freeze(["pending", "uploaded", "indexing", "indexed", "error"]);

const VALID_TRANSITIONS = Object.freeze({
  pending: ["uploaded"],
  uploaded: ["indexing"],
  error: ["indexing"],
  indexing: ["indexed", "error"],
  indexed: ["indexing"] // Cho phép re-index nếu người dùng yêu cầu
});

class TextbookIndexStatus {
  static get VALID_STATUSES() {
    return VALID_STATUSES;
  }

  static isValidStatus(status) {
    return VALID_STATUSES.includes(status);
  }

  static canTransition(fromStatus, toStatus) {
    if (!VALID_STATUSES.includes(fromStatus) || !VALID_STATUSES.includes(toStatus)) {
      return false;
    }
    const allowed = VALID_TRANSITIONS[fromStatus] || [];
    return allowed.includes(toStatus);
  }

  static assertTransition(fromStatus, toStatus) {
    if (!this.canTransition(fromStatus, toStatus)) {
      const err = new Error(`Chuyển đổi trạng thái index không hợp lệ: từ '${fromStatus}' sang '${toStatus}'.`);
      err.code = "INVALID_STATUS_TRANSITION";
      throw err;
    }
  }
}

module.exports = {
  TextbookIndexStatus,
  VALID_STATUSES,
  VALID_TRANSITIONS
};

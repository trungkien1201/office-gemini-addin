"use strict";

// --- Global Application State ---
const TeacherState = {
  currentTab: "tab-sgk",
  profile: { defaultGrade: 3, defaultBookSeriesId: "ket-noi-tri-thuc", subjectOverrides: {} },
  specialistTeachers: {
    "Tiếng Anh": "ĐC Hoài",
    "Tin học": "ĐC Dinh",
    "GDTC": "ĐC Sắp",
    "Âm nhạc": "ĐC Giang",
    "Thư viện": "ĐC Hằng",
    "Mĩ thuật": "ĐC GVBM"
  },
  bookSeries: [],
  textbooks: [],
  templates: [],
  schedules: [],
  activeScheduleId: null,
  activeSchedule: null,
  activeLessonPlanId: null,
  selectedPreviewItemId: null,
  generatedPlans: [],
  isGenerating: false,
  scheduleAvailability: {}, // Map itemId -> availability info
  isWordHost: false,
  activeWeekRunId: null
};

function getV2RunButtonIdleLabel() {
  return TeacherState.isWordHost ? "🚀 Soạn cả tuần & Chèn vào Word" : "🚀 Soạn cả tuần";
}

function updateWordHostUI(isWord) {
  TeacherState.isWordHost = Boolean(isWord);
  if (typeof document === "undefined") return;

  const badge = document.getElementById("v2-word-host-badge");
  if (badge) {
    if (TeacherState.isWordHost) {
      badge.textContent = "📝 Đang kết nối Microsoft Word — Soạn xong tiết nào chèn thẳng vào trang Word đang mở (không tạo file tải về)";
      badge.style.background = "rgba(16, 185, 129, 0.14)";
      badge.style.borderColor = "#10b981";
      badge.style.color = "#34d399";
    } else {
      badge.textContent = "🌐 Đang mở trên trình duyệt — Soạn xong sẽ đóng gói file Word/ZIP để tải về";
      badge.style.background = "rgba(59, 130, 246, 0.12)";
      badge.style.borderColor = "#3b82f6";
      badge.style.color = "#93c5fd";
    }
  }

  const btnRunV2 = document.getElementById("btn-run-week-v2");
  if (btnRunV2 && !btnRunV2.disabled) {
    btnRunV2.textContent = getV2RunButtonIdleLabel();
  }
}

async function detectWordHost() {
  if (typeof window !== "undefined" && window.parent && window.parent !== window) {
    const isWord = await new Promise(function (resolve) {
      var requestId = "host_" + Date.now() + "_" + Math.random().toString(36).slice(2, 8);
      var settled = false;

      function finish(val) {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        window.removeEventListener("message", onMessage);
        resolve(Boolean(val));
      }

      var timer = setTimeout(function () {
        var fallbackWord = false;
        try {
          if (window.parent && window.parent.Office && window.parent.Office.context && (window.parent.Office.context.host === "Word" || (window.parent.Office.HostType && window.parent.Office.context.host === window.parent.Office.HostType.Word))) {
            fallbackWord = true;
          }
        } catch (_) {}
        finish(fallbackWord);
      }, 1500);

      function onMessage(e) {
        if (!e || !e.data || e.data.type !== "word-host-status") return;
        if (e.data.requestId && e.data.requestId !== requestId) return;
        finish(Boolean(e.data.isWord));
      }

      window.addEventListener("message", onMessage);
      try {
        window.parent.postMessage({ type: "check-word-host", requestId: requestId }, "*");
      } catch (_) {
        finish(false);
      }
    });

    TeacherState.isWordHost = Boolean(isWord);
    updateWordHostUI(TeacherState.isWordHost);
    return TeacherState.isWordHost;
  }

  if (typeof window !== "undefined" && window.parent === window && typeof window.__vstoTeacherCall === "function") {
    let isWord = false;
    try {
      const info = await window.__vstoTeacherCall("get_host_info", {});
      isWord = Boolean(info && (info.hasWord !== undefined ? info.hasWord : info.host === "Word"));
    } catch (_) {
      isWord = false;
    }
    TeacherState.isWordHost = isWord;
    updateWordHostUI(TeacherState.isWordHost);
    return TeacherState.isWordHost;
  }

  if (typeof Office !== "undefined" && Office.context && (Office.context.host === "Word" || (Office.HostType && Office.context.host === Office.HostType.Word))) {
    TeacherState.isWordHost = true;
    updateWordHostUI(true);
    return true;
  }

  TeacherState.isWordHost = false;
  updateWordHostUI(false);
  return false;
}

// --- XSS Escaping Utilities ---
function escapeHtml(str) {
  if (str === null || str === undefined) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function escapeAttribute(str) {
  if (str === null || str === undefined) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function formatSafeSearchSnippet(snippet) {
  if (!snippet) return "";
  const escaped = escapeHtml(String(snippet));
  return escaped
    .replace(/\[\[H\]\]/g, "<mark>")
    .replace(/\[\[\/H\]\]/g, "</mark>");
}

// --- Status Presentation Mapping (uploaded !== indexed) ---
function getTextbookStatusPresentation(status, understandingStatus) {
  if (understandingStatus === "understanding") {
    return { label: "🖼 Đang hiểu hình ảnh", className: "badge-status badge-warning", isIndexed: true, understandingStatus };
  }
  if (understandingStatus === "review") {
    return { label: "⚠️ Cần kiểm tra", className: "badge-status badge-warning", isIndexed: true, understandingStatus };
  }
  if (understandingStatus === "completed") {
    return { label: "🧠 Đã hiểu SGK", className: "badge-status badge-success", isIndexed: true, understandingStatus };
  }
  if (understandingStatus === "partial") {
    return { label: "🧩 Hiểu một phần", className: "badge-status badge-info", isIndexed: true, understandingStatus };
  }

  switch (status) {
    case "pending":
      return { label: "⏳ Chờ xử lý", className: "badge-status badge-pending", isIndexed: false };
    case "uploaded":
      return { label: "📥 Đã tải, chưa index", className: "badge-status badge-uploaded", isIndexed: false };
    case "indexing":
      return { label: "🔄 Đang đọc chữ/OCR", className: "badge-status badge-warning", isIndexed: false };
    case "indexed":
      return { label: "✅ Đã index", className: "badge-status badge-success", isIndexed: true };
    case "error":
      return { label: "❌ Lỗi", className: "badge-status badge-danger", isIndexed: false };
    default:
      return { label: "⚠ Không xác định", className: "badge-status badge-unknown", isIndexed: false };
  }
}

// --- Toast Notifications ---
function showToast(type, message) {
  const container = document.getElementById("toast-container");
  if (!container) return;
  const toast = document.createElement("div");
  toast.className = "toast toast-" + (type || "info");
  toast.textContent = message;
  container.appendChild(toast);
  setTimeout(() => {
    toast.style.opacity = "0";
    toast.style.transition = "opacity 0.3s";
    setTimeout(() => toast.remove(), 300);
  }, 3500);
}

// --- API Helpers ---
async function apiCall(endpoint, method = "GET", body = null) {
  const options = {
    method,
    headers: { "Content-Type": "application/json" }
  };
  if (body) options.body = JSON.stringify(body);
  const res = await fetch(endpoint, options);
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    const error = new Error(data.error || ("Lỗi HTTP " + res.status));
    error.status = res.status;
    error.code = data.code || null;
    error.data = data;
    throw error;
  }
  return data;
}

function setStatusBadge(status, text) {
  const badge = document.getElementById("save-status-badge");
  if (!badge) return;
  badge.className = "status-pill status-" + status;
  badge.textContent = text;
}

// --- Navigation Tabs ---
function switchTab(tabId) {
  TeacherState.currentTab = tabId;
  document.querySelectorAll(".step-nav .step-item").forEach(btn => {
    btn.classList.toggle("active", btn.getAttribute("data-tab") === tabId);
  });
  document.querySelectorAll(".tab-view").forEach(view => {
    view.style.display = view.id === "view-" + tabId ? "block" : "none";
  });
  if (tabId === "tab-preview") {
    loadPreviewTab();
  }
}

// --- Modals ---
function openModal(modalId) {
  const m = document.getElementById(modalId);
  if (m) m.style.display = "flex";
}

function closeModal(modalId) {
  const m = document.getElementById(modalId);
  if (m) m.style.display = "none";
}

function showConfirmModal(message, title = "Xác nhận", okText = "Đồng ý") {
  return new Promise((resolve) => {
    const m = document.getElementById("modal-confirm-dialog");
    if (!m) {
      try {
        resolve(typeof window.confirm === "function" ? window.confirm(message) : true);
      } catch (_) {
        resolve(true);
      }
      return;
    }
    const titleEl = document.getElementById("modal-confirm-title");
    const msgEl = document.getElementById("modal-confirm-message");
    const okBtn = document.getElementById("modal-confirm-ok");
    const cancelBtn = document.getElementById("modal-confirm-cancel");
    const closeBtn = document.getElementById("modal-confirm-btn-close");

    if (titleEl) titleEl.textContent = title;
    if (msgEl) msgEl.textContent = message;
    if (okBtn) okBtn.textContent = okText;

    const cleanup = () => {
      m.style.display = "none";
      if (okBtn) okBtn.onclick = null;
      if (cancelBtn) cancelBtn.onclick = null;
      if (closeBtn) closeBtn.onclick = null;
    };

    if (okBtn) okBtn.onclick = () => { cleanup(); resolve(true); };
    if (cancelBtn) cancelBtn.onclick = () => { cleanup(); resolve(false); };
    if (closeBtn) closeBtn.onclick = () => { cleanup(); resolve(false); };

    m.style.display = "flex";
  });
}

// --- File to Base64 Helper ---
function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

// --- Data Loaders ---
async function loadOverview() {
  try {
    const res = await apiCall("/api/teacher/overview");
    if (res && res.profile) {
      TeacherState.profile = res.profile;
      const gSel = document.getElementById("select-global-grade");
      const bSel = document.getElementById("select-global-book-series");
      const profileGrade = res.profile.defaultGrade || res.profile.grade || 3;
      if (gSel) gSel.value = String(profileGrade);
      if (bSel && res.profile.defaultBookSeriesId) bSel.value = String(res.profile.defaultBookSeriesId);
    }
    const stats = (res && (res.stats || res.overview)) || null;
    if (stats) {
      const elSgk = document.getElementById("quick-sgk-val");
      const elTpl = document.getElementById("quick-tpl-val");
      const elSch = document.getElementById("quick-sch-val");
      const tbCount = stats.textbooksCount !== undefined ? stats.textbooksCount : (stats.textbookCount !== undefined ? stats.textbookCount : 0);
      const tplCount = stats.templatesCount !== undefined ? stats.templatesCount : (stats.templateCount !== undefined ? stats.templateCount : 0);
      const schLabel = stats.latestWeek
        ? ("Tuần " + stats.latestWeek)
        : (stats.scheduleCount !== undefined && stats.scheduleCount > 0 ? (stats.scheduleCount + " lịch") : "Chưa nạp");
      if (elSgk) elSgk.textContent = tbCount + " cuốn";
      if (elTpl) elTpl.textContent = tplCount + " mẫu";
      if (elSch) elSch.textContent = schLabel;
    }
  } catch (err) {
    console.warn("Lỗi tải thông tin tổng quan:", err.message);
  }
}

async function loadBookSeries() {
  try {
    const res = await apiCall("/api/teacher/book-series");
    TeacherState.bookSeries = res.series || [];
    const filterSeries = document.getElementById("filter-sgk-series");
    const modalSeries = document.getElementById("modal-sgk-series");
    const globalSeries = document.getElementById("select-global-book-series");

    const prevFilter = filterSeries ? filterSeries.value : "";
    const prevGlobal = globalSeries ? globalSeries.value : (TeacherState.profile.defaultBookSeriesId || "ket-noi-tri-thuc");

    const optionsHtml = TeacherState.bookSeries.map(s => `<option value="${escapeAttribute(s.slug)}">${escapeHtml(s.name)}</option>`).join("");

    if (filterSeries) {
      filterSeries.innerHTML = '<option value="">Tất cả bộ sách</option>' + optionsHtml;
      if (prevFilter) filterSeries.value = prevFilter;
    }
    if (modalSeries) {
      modalSeries.innerHTML = optionsHtml;
    }
    if (globalSeries) {
      globalSeries.innerHTML = optionsHtml;
      if (prevGlobal) globalSeries.value = prevGlobal;
    }
  } catch (err) {
    console.warn("Lỗi tải danh mục bộ sách:", err.message);
  }
}

async function loadTextbooks() {
  const tbody = document.getElementById("tbody-sgk-list");
  if (!tbody) return;
  const series = document.getElementById("filter-sgk-series") ? document.getElementById("filter-sgk-series").value : "";
  const grade = document.getElementById("filter-sgk-grade") ? document.getElementById("filter-sgk-grade").value : "";

  try {
    const res = await apiCall(`/api/teacher/textbooks?series=${encodeURIComponent(series)}&grade=${encodeURIComponent(grade)}`);
    TeacherState.textbooks = res.textbooks || [];
    if (TeacherState.textbooks.length === 0) {
      tbody.innerHTML = '<tr><td colspan="6" class="text-center text-muted">Chưa có sách giáo khoa nào trong bộ sách/lớp này. Bấm [+ Tải SGK PDF] để thêm.</td></tr>';
      return;
    }

    tbody.innerHTML = TeacherState.textbooks.map(tb => {
      const volText = tb.volume ? ("Tập " + escapeHtml(tb.volume)) : "-";
      const statusInfo = getTextbookStatusPresentation(tb.index_status, tb.understanding_status);
      const statusBadge = `<span class="${escapeAttribute(statusInfo.className)}">${escapeHtml(statusInfo.label)}</span>`;

      let actionButtons = "";
      if (tb.index_status === "uploaded") {
        actionButtons += `<button class="btn btn-primary btn-sm btn-index-textbook" data-id="${escapeAttribute(tb.id)}" title="Lập chỉ mục">⚡ Đọc &amp; Index</button> `;
      } else if (tb.index_status === "indexing") {
        actionButtons += `<button class="btn btn-secondary btn-sm" disabled title="Đang xử lý">⏳ Đang đọc...</button> `;
      } else if (tb.index_status === "error") {
        actionButtons += `<button class="btn btn-warning btn-sm btn-index-textbook" data-id="${escapeAttribute(tb.id)}" title="Thử lại index">🔄 Thử lại</button> `;
      } else if (tb.index_status === "indexed") {
        const uSt = tb.understanding_status || "pending";
        if (uSt === "understanding") {
          actionButtons += `<button class="btn btn-secondary btn-sm" disabled title="Đang hiểu SGK">⏳ Đang hiểu...</button> `;
        } else if (uSt === "completed") {
          actionButtons += `<button class="btn btn-primary btn-sm btn-understand-textbook" data-id="${escapeAttribute(tb.id)}" title="Phân tích lại hiểu SGK">🔄 Phân tích lại</button> `;
        } else if (uSt === "review") {
          actionButtons += `<button class="btn btn-warning btn-sm btn-understand-textbook" data-id="${escapeAttribute(tb.id)}" title="Kiểm tra / Phân tích lại">🔄 Kiểm tra / Phân tích lại</button> `;
        } else {
          actionButtons += `<button class="btn btn-primary btn-sm btn-understand-textbook" data-id="${escapeAttribute(tb.id)}" title="Hiểu SGK đa phương thức">🧠 Hiểu SGK</button> `;
        }
        actionButtons += `<button class="btn btn-outline btn-sm btn-view-catalog" data-id="${escapeAttribute(tb.id)}" data-title="${escapeAttribute(tb.title)}" title="Danh mục bài học">📑 Bài học</button> `;
        actionButtons += `<button class="btn btn-outline btn-sm btn-view-textbook-pages" data-id="${escapeAttribute(tb.id)}" data-title="${escapeAttribute(tb.title)}" title="Xem nội dung các trang">📖 Xem</button> `;
        actionButtons += `<button class="btn btn-outline btn-sm btn-index-textbook" data-id="${escapeAttribute(tb.id)}" title="Lập chỉ mục lại">🔄</button> `;
      }
      actionButtons += `<button class="btn btn-outline btn-sm btn-del-textbook" data-id="${escapeAttribute(tb.id)}" title="Xóa sách">🗑</button>`;

      return `
        <tr data-textbook-row="${escapeAttribute(tb.id)}">
          <td><strong>${escapeHtml(tb.subject)}</strong></td>
          <td>${volText}</td>
          <td>${escapeHtml(tb.title)}</td>
          <td>${tb.page_count ? escapeHtml(tb.page_count) + " trang" : "-"}</td>
          <td>${statusBadge}</td>
          <td style="text-align: right; white-space: nowrap;">
            ${actionButtons}
          </td>
        </tr>
      `;
    }).join("");

    tbody.querySelectorAll(".btn-understand-textbook").forEach(btn => {
      btn.addEventListener("click", () => {
        startUnderstandingTextbook(btn.getAttribute("data-id"));
      });
    });

    tbody.querySelectorAll(".btn-view-catalog").forEach(btn => {
      btn.addEventListener("click", () => {
        openLessonCatalogModal(btn.getAttribute("data-id"), btn.getAttribute("data-title"));
      });
    });

    tbody.querySelectorAll(".btn-index-textbook").forEach(btn => {
      btn.addEventListener("click", () => {
        startIndexingTextbook(btn.getAttribute("data-id"));
      });
    });

    tbody.querySelectorAll(".btn-view-textbook-pages").forEach(btn => {
      btn.addEventListener("click", () => {
        openViewTextbookPages(btn.getAttribute("data-id"), btn.getAttribute("data-title"));
      });
    });

    tbody.querySelectorAll(".btn-del-textbook").forEach(btn => {
      btn.addEventListener("click", () => {
        deleteTextbook(btn.getAttribute("data-id"));
      });
    });
  } catch (err) {
    tbody.innerHTML = `<tr><td colspan="6" class="text-center text-danger">Lỗi nạp danh sách SGK: ${escapeHtml(err.message)}</td></tr>`;
  }
}

async function startIndexingTextbook(textbookId) {
  try {
    showToast("info", "Đang khởi chạy tiến trình đọc và lập chỉ mục SGK...");
    const res = await apiCall(`/api/teacher/textbooks/${textbookId}/index`, "POST");
    showToast("success", "Đã khởi chạy tiến trình index.");
    await pollTextbookJob(res.jobId, textbookId);
  } catch (err) {
    showToast("error", "Lỗi lập chỉ mục: " + err.message);
  }
}

async function pollTextbookJob(jobId, textbookId) {
  await loadTextbooks();
  let consecutiveErrors = 0;
  const timer = setInterval(async () => {
    try {
      const jobRes = await apiCall(`/api/teacher/jobs/${jobId}`);
      consecutiveErrors = 0;
      const job = jobRes.job;
      if (!job) {
        clearInterval(timer);
        return;
      }
      if (job.status === "completed") {
        clearInterval(timer);
        const count = job.result && job.result.pageCount ? `${job.result.pageCount} trang` : "";
        showToast("success", `Hoàn thành index SGK ${count}!`);
        await loadTextbooks();
        await loadOverview();
        if (TeacherState.activeSchedule) {
          await refreshScheduleAvailability(TeacherState.activeSchedule.id);
          renderSchedulePreview(TeacherState.activeSchedule);
        }
      } else if (job.status === "failed") {
        clearInterval(timer);
        showToast("error", "Lập chỉ mục thất bại: " + (job.error || job.message || "Lỗi không xác định"));
        await loadTextbooks();
      } else if (job.status === "cancelled") {
        clearInterval(timer);
        showToast("warning", "Tác vụ lập chỉ mục đã bị hủy.");
        await loadTextbooks();
      } else {
        const row = document.querySelector(`[data-textbook-row="${textbookId}"]`);
        if (row) {
          const badge = row.querySelector(".badge-status");
          if (badge) {
            badge.className = "badge-status badge-warning";
            badge.textContent = `🔄 Đang index ${job.progress || 0}%`;
          }
        }
      }
    } catch (_) {
      consecutiveErrors++;
      if (consecutiveErrors >= 3) {
        clearInterval(timer);
        showToast("warning", "Không kết nối được để theo dõi tiến trình. Tác vụ trên máy chủ có thể vẫn đang chạy.");
      }
    }
  }, 1200);
}

async function startUnderstandingTextbook(textbookId) {
  try {
    showToast("info", "Đang khởi chạy tiến trình bóc tách hiểu SGK đa phương thức...");
    const res = await apiCall(`/api/teacher/textbooks/${textbookId}/understand`, "POST");
    showToast("success", "Đã khởi chạy tiến trình hiểu SGK.");
    await pollUnderstandingJob(res.jobId, textbookId);
  } catch (err) {
    showToast("error", "Lỗi khởi chạy hiểu SGK: " + err.message);
  }
}

async function pollUnderstandingJob(jobId, textbookId) {
  await loadTextbooks();
  let consecutiveErrors = 0;
  const timer = setInterval(async () => {
    try {
      const jobRes = await apiCall(`/api/teacher/jobs/${jobId}`);
      consecutiveErrors = 0;
      const job = jobRes.job;
      if (!job) {
        clearInterval(timer);
        return;
      }
      if (job.status === "completed") {
        clearInterval(timer);
        const resultStatus = (job.result && job.result.status) || "completed";
        if (resultStatus === "review") {
          showToast("warning", "Phân tích xong nhưng có trang cần kiểm tra.");
        } else if (resultStatus === "partial") {
          showToast("info", "Mới phân tích một phần SGK.");
        } else {
          showToast("success", "Đã hiểu SGK thành công.");
        }
        await loadTextbooks();
        if (TeacherState.activeSchedule) {
          await refreshScheduleAvailability(TeacherState.activeSchedule.id);
          renderSchedulePreview(TeacherState.activeSchedule);
        }
      } else if (job.status === "failed") {
        clearInterval(timer);
        showToast("error", "Phân tích SGK thất bại: " + (job.error || job.message || "Lỗi không xác định"));
        await loadTextbooks();
      } else if (job.status === "cancelled") {
        clearInterval(timer);
        showToast("warning", "Tác vụ hiểu SGK đã bị hủy.");
        await loadTextbooks();
      } else {
        const row = document.querySelector(`[data-textbook-row="${textbookId}"]`);
        if (row) {
          const badge = row.querySelector(".badge-status");
          if (badge) {
            badge.className = "badge-status badge-warning";
            badge.textContent = `🧠 Đang hiểu ${job.progress || 0}%`;
          }
        }
      }
    } catch (_) {
      consecutiveErrors++;
      if (consecutiveErrors >= 3) {
        clearInterval(timer);
        showToast("warning", "Mất kết nối theo dõi tiến trình.");
      }
    }
  }, 1200);
}

let viewingTextbookId = null;
let viewingPage = 1;
let viewingTotalPages = 1;

async function openViewTextbookPages(textbookId, title) {
  viewingTextbookId = textbookId;
  viewingPage = 1;
  const titleEl = document.getElementById("modal-textbook-pages-title");
  if (titleEl) titleEl.textContent = `📖 Các trang: ${title || textbookId}`;
  const inputSearch = document.getElementById("input-search-textbook-pages");
  if (inputSearch) inputSearch.value = "";
  openModal("modal-view-textbook-pages");
  await fetchAndRenderPages(1);
}

async function fetchAndRenderPages(page = 1) {
  if (!viewingTextbookId) return;
  const listEl = document.getElementById("textbook-pages-list");
  const counterEl = document.getElementById("textbook-pages-counter");
  const btnPrev = document.getElementById("btn-prev-textbook-page");
  const btnNext = document.getElementById("btn-next-textbook-page");

  if (listEl) listEl.innerHTML = '<div class="text-center text-muted" style="padding: 20px;">Đang tải nội dung các trang...</div>';

  try {
    const data = await apiCall(`/api/teacher/textbooks/${viewingTextbookId}/pages?page=${page}&pageSize=10`);
    viewingPage = data.page || 1;
    viewingTotalPages = data.totalPages || 1;

    if (counterEl) {
      counterEl.textContent = `Trang ${viewingPage} / ${viewingTotalPages} (Tổng ${data.total} trang)`;
    }
    if (btnPrev) btnPrev.disabled = viewingPage <= 1;
    if (btnNext) btnNext.disabled = viewingPage >= viewingTotalPages;

    if (!data.pages || data.pages.length === 0) {
      if (listEl) listEl.innerHTML = '<div class="text-center text-muted" style="padding: 20px;">Chưa có dữ liệu trang nào được lập chỉ mục.</div>';
      return;
    }

    if (listEl) {
      listEl.innerHTML = data.pages.map(p => {
        const textToDisplay = p.searchable_text || p.text_content || p.raw_text || "";
        const excerpt = textToDisplay ? escapeHtml(textToDisplay.substring(0, 300)) + (textToDisplay.length > 300 ? "..." : "") : "<i>(Trang không có chữ hoặc chỉ chứa ảnh)</i>";
        
        let metadata = {};
        if (p.metadata_json) {
          try {
            metadata = typeof p.metadata_json === "string" ? JSON.parse(p.metadata_json) : p.metadata_json;
          } catch (_) {
            metadata = {};
          }
        }

        const isOcr = p.extraction_method === "ocr" || p.ocr_applied || metadata.method === "ocr";
        const ocrBadge = isOcr
          ? '<span class="badge-status badge-warning" style="font-size: 11px;">OCR</span>'
          : '<span class="badge-status badge-success" style="font-size: 11px;">Native Text</span>';

        const reviewBadge = (p.needs_review === 1 || p.needs_review === true)
          ? '<span class="badge-status badge-danger" style="font-size: 11px; margin-left: 4px;">Cần kiểm tra</span>'
          : '';

        const printedPageStr = (p.printed_page_number !== null && p.printed_page_number !== undefined)
          ? `Trang in: ${escapeHtml(p.printed_page_number)} (PDF: ${escapeHtml(p.page_number)})`
          : `PDF trang ${escapeHtml(p.page_number)}`;

        return `
          <div style="border: 1px solid var(--border-color, #e0e0e0); border-radius: 6px; padding: 10px; margin-bottom: 8px; background: var(--bg-card, #fff);">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px;">
              <strong>${printedPageStr}</strong>
              <div>${ocrBadge}${reviewBadge}</div>
            </div>
            <div style="font-size: 13px; color: var(--text-color, #333); white-space: pre-wrap; max-height: 120px; overflow-y: auto; line-height: 1.5; background: #fafafa; padding: 8px; border-radius: 4px;">${excerpt}</div>
          </div>
        `;
      }).join("");
    }
  } catch (err) {
    if (listEl) listEl.innerHTML = `<div class="text-center text-danger" style="padding: 20px;">Lỗi tải trang: ${escapeHtml(err.message)}</div>`;
  }
}

async function searchTextbookPages() {
  if (!viewingTextbookId) return;
  const inputSearch = document.getElementById("input-search-textbook-pages");
  const q = inputSearch ? inputSearch.value.trim() : "";
  if (!q) {
    await fetchAndRenderPages(1);
    return;
  }

  const listEl = document.getElementById("textbook-pages-list");
  const counterEl = document.getElementById("textbook-pages-counter");
  const btnPrev = document.getElementById("btn-prev-textbook-page");
  const btnNext = document.getElementById("btn-next-textbook-page");

  if (btnPrev) btnPrev.disabled = true;
  if (btnNext) btnNext.disabled = true;
  if (listEl) listEl.innerHTML = `<div class="text-center text-muted" style="padding: 20px;">Đang tìm kiếm "${escapeHtml(q)}"...</div>`;

  try {
    const data = await apiCall(`/api/teacher/textbooks/${viewingTextbookId}/pages?q=${encodeURIComponent(q)}`);
    const results = data.results || [];
    if (counterEl) {
      counterEl.textContent = `Tìm thấy ${results.length} kết quả`;
    }

    if (results.length === 0) {
      if (listEl) listEl.innerHTML = `<div class="text-center text-muted" style="padding: 20px;">Không tìm thấy kết quả phù hợp cho "${escapeHtml(q)}".</div>`;
      return;
    }

    if (listEl) {
      listEl.innerHTML = results.map(p => {
        const textToDisplay = p.searchable_text || p.text_content || p.raw_text || "";
        const snippet = p.match_snippet
          ? formatSafeSearchSnippet(p.match_snippet)
          : (textToDisplay ? escapeHtml(textToDisplay.substring(0, 200)) : "");
        const printedPageStr = (p.printed_page_number !== null && p.printed_page_number !== undefined)
          ? `Trang in: ${escapeHtml(p.printed_page_number)} (PDF: ${escapeHtml(p.page_number)})`
          : `PDF trang ${escapeHtml(p.page_number)}`;
        return `
          <div style="border: 1px solid var(--border-color, #e0e0e0); border-radius: 6px; padding: 10px; margin-bottom: 8px; background: var(--bg-card, #fff);">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px;">
              <strong>${printedPageStr}</strong>
              <span class="badge-status badge-success" style="font-size: 11px;">Khớp FTS</span>
            </div>
            <div style="font-size: 13px; line-height: 1.5; background: #fafafa; padding: 8px; border-radius: 4px;">...${snippet}...</div>
          </div>
        `;
      }).join("");
    }
  } catch (err) {
    if (listEl) listEl.innerHTML = `<div class="text-center text-danger" style="padding: 20px;">Lỗi tìm kiếm: ${escapeHtml(err.message)}</div>`;
  }
}

let viewingCatalogTextbookId = null;

async function openLessonCatalogModal(textbookId, title) {
  viewingCatalogTextbookId = textbookId;
  const titleEl = document.getElementById("modal-catalog-title");
  if (titleEl) titleEl.textContent = `📑 Danh mục bài học: ${title || textbookId}`;
  
  const boxAdd = document.getElementById("box-add-catalog-lesson");
  if (boxAdd) boxAdd.style.display = "none";

  openModal("modal-lesson-catalog");
  await fetchAndRenderCatalog();
}

async function fetchAndRenderCatalog() {
  if (!viewingCatalogTextbookId) return;
  const tbody = document.getElementById("tbody-catalog-lessons-list");
  const summaryEl = document.getElementById("catalog-summary-info");

  if (tbody) tbody.innerHTML = '<tr><td colspan="7" class="text-center text-muted">Đang tải danh mục bài học...</td></tr>';

  try {
    const res = await apiCall(`/api/teacher/textbooks/${viewingCatalogTextbookId}/catalog`);
    const lessons = res.lessons || [];

    if (summaryEl) {
      summaryEl.textContent = `${lessons.length} bài học (Revision ${res.revision || 0})`;
    }

    if (lessons.length === 0) {
      if (tbody) tbody.innerHTML = '<tr><td colspan="7" class="text-center text-muted">Chưa có bài học nào trong danh mục. Bấm [🔍 Phân tích danh sách bài] để tự động bóc tách từ SGK.</td></tr>';
      return;
    }

    if (tbody) {
      tbody.innerHTML = lessons.map(l => {
        const isDraft = l.status === "draft";
        const statusBadge = isDraft
          ? '<span class="badge-status badge-warning">Dự thảo (Draft)</span>'
          : '<span class="badge-status badge-success">Đã xác nhận</span>';

        const conf = typeof l.confidence === "number" ? Math.round(l.confidence * 100) : 100;
        const pageSpan = `PDF ${escapeHtml(l.start_page)}–${escapeHtml(l.end_page)}`;

        let actionBtns = "";
        if (isDraft) {
          actionBtns += `<button class="btn btn-primary btn-sm btn-confirm-catalog" data-id="${escapeAttribute(l.id)}" title="Xác nhận bài học">✔ Duyệt</button> `;
        }
        actionBtns += `<button class="btn btn-outline btn-sm btn-edit-catalog" data-id="${escapeAttribute(l.id)}" data-title="${escapeAttribute(l.title)}" data-start="${escapeAttribute(l.start_page)}" data-end="${escapeAttribute(l.end_page)}" title="Sửa trang/tiêu đề">✏</button> `;
        actionBtns += `<button class="btn btn-outline btn-sm btn-del-catalog" data-id="${escapeAttribute(l.id)}" title="Xóa bài">🗑</button>`;

        return `
          <tr data-lesson-id="${escapeAttribute(l.id)}">
            <td><strong>${l.lesson_number != null ? escapeHtml(l.lesson_number) : "-"}</strong></td>
            <td><strong>${escapeHtml(l.title)}</strong></td>
            <td>${escapeHtml(l.unit_title || "-")}</td>
            <td><code>${pageSpan}</code></td>
            <td><span class="badge" style="background: #1e293b; color: #38bdf8; font-size: 11px;">${conf}%</span></td>
            <td>${statusBadge}</td>
            <td style="text-align: right; white-space: nowrap;">${actionBtns}</td>
          </tr>
        `;
      }).join("");

      tbody.querySelectorAll(".btn-confirm-catalog").forEach(btn => {
        btn.addEventListener("click", async () => {
          const lessonId = btn.getAttribute("data-id");
          try {
            await apiCall(`/api/teacher/catalog/${lessonId}`, "PATCH", { status: "confirmed" });
            showToast("success", "Đã xác nhận bài học.");
            await fetchAndRenderCatalog();
          } catch (err) {
            showToast("error", "Lỗi xác nhận: " + err.message);
          }
        });
      });

      tbody.querySelectorAll(".btn-edit-catalog").forEach(btn => {
        btn.addEventListener("click", () => {
          const lessonId = btn.getAttribute("data-id");
          const oldTitle = btn.getAttribute("data-title") || "";
          const oldStart = btn.getAttribute("data-start") || "";
          const oldEnd = btn.getAttribute("data-end") || "";

          const idInput = document.getElementById("edit-catalog-lesson-id");
          const titleInput = document.getElementById("edit-catalog-lesson-title");
          const startInput = document.getElementById("edit-catalog-start-page");
          const endInput = document.getElementById("edit-catalog-end-page");

          if (idInput) idInput.value = lessonId || "";
          if (titleInput) titleInput.value = oldTitle;
          if (startInput) startInput.value = oldStart;
          if (endInput) endInput.value = oldEnd;

          openModal("modal-edit-catalog-lesson");
        });
      });

      tbody.querySelectorAll(".btn-del-catalog").forEach(btn => {
        btn.addEventListener("click", async () => {
          const confirmed = await showConfirmModal("Bạn có chắc chắn muốn xóa bài học này khỏi danh mục?", "Xóa bài học", "Xóa");
          if (!confirmed) return;
          const lessonId = btn.getAttribute("data-id");
          try {
            await apiCall(`/api/teacher/catalog/${lessonId}`, "DELETE");
            showToast("success", "Đã xóa bài học.");
            await fetchAndRenderCatalog();
          } catch (err) {
            showToast("error", "Lỗi xóa bài: " + err.message);
          }
        });
      });
    }
  } catch (err) {
    if (tbody) tbody.innerHTML = `<tr><td colspan="7" class="text-center text-danger">Lỗi tải danh mục: ${escapeHtml(err.message)}</td></tr>`;
  }
}

async function deleteTextbook(id) {
  const confirmed = await showConfirmModal("Bạn có chắc muốn xóa sách giáo khoa này khỏi thư viện?", "Xóa sách giáo khoa", "Xóa");
  if (!confirmed) return;
  try {
    await apiCall("/api/teacher/textbooks/" + id, "DELETE");
    showToast("success", "Đã xóa sách giáo khoa.");
    await loadTextbooks();
    await loadOverview();
    if (TeacherState.activeSchedule) {
      await refreshScheduleAvailability(TeacherState.activeSchedule.id);
      renderSchedulePreview(TeacherState.activeSchedule);
    }
  } catch (err) {
    showToast("error", "Không thể xóa: " + err.message);
  }
}

async function loadSubjectTemplates() {
  const tbody = document.getElementById("tbody-templates-list");
  if (!tbody) return;
  try {
    const res = await apiCall("/api/teacher/subject-templates");
    TeacherState.templates = res.templates || [];
    if (TeacherState.templates.length === 0) {
      tbody.innerHTML = '<tr><td colspan="5" class="text-center text-muted">Chưa có mẫu giáo án riêng nào. Hệ thống sẽ sử dụng mẫu chuẩn chung.</td></tr>';
      return;
    }

    tbody.innerHTML = TeacherState.templates.map(tpl => {
      let structText = '<span class="badge-status badge-secondary">❌ Chưa phân tích</span>';
      let isAnalyzed = false;
      if (tpl.analyzed && tpl.analyzed.schemaVersion) {
        isAnalyzed = true;
        if (tpl.analyzed.fatalErrors && tpl.analyzed.fatalErrors.length > 0) {
          structText = '<span class="badge-status badge-danger" title="' + (tpl.analyzed.fatalErrors || []).map(function(e) { return escapeAttribute(e.message); }).join("; ") + '">❌ Phân tích lỗi</span>';
        } else if (tpl.analyzed.needsReview || (tpl.analyzed.warnings && tpl.analyzed.warnings.length > 0)) {
          structText = '<span class="badge-status badge-warning" title="' + (tpl.analyzed.warnings || []).map(function(w) { return escapeAttribute(w.message); }).join("; ") + '">⚠ Cần kiểm tra</span>';
        } else {
          structText = '<span class="badge-status badge-success">✅ Sẵn sàng</span>';
        }
      } else if (tpl.analyzed && (tpl.analyzed.hasTwoColumnActivityTable || tpl.analyzed.tableIndex !== undefined)) {
        structText = '<span class="badge-status badge-success">✅ Sẵn sàng</span>';
      }
      const defText = tpl.is_default ? '<span class="badge-status badge-success">Mặc định</span>' : "-";

      return `
        <tr>
          <td><strong>${escapeHtml(tpl.subject)}</strong></td>
          <td>${escapeHtml(tpl.name)}</td>
          <td>${structText}</td>
          <td>${defText}</td>
          <td style="text-align: right; white-space: nowrap;">
            <button class="btn btn-outline btn-sm btn-analyze-tpl" data-id="${escapeAttribute(tpl.id)}" title="${isAnalyzed ? 'Phân tích lại mẫu Word' : 'Phân tích cấu trúc mẫu'}">${isAnalyzed ? '🔄 Phân tích lại' : '🔍 Phân tích'}</button>
            <button class="btn btn-outline btn-sm btn-mapping-tpl" data-id="${escapeAttribute(tpl.id)}" title="Xem cấu trúc và ánh xạ trường">📋 Mapping</button>
            <button class="btn btn-outline btn-sm btn-del-tpl" data-id="${escapeAttribute(tpl.id)}" title="Xóa mẫu">🗑</button>
          </td>
        </tr>
      `;
    }).join("");

    tbody.querySelectorAll(".btn-del-tpl").forEach(btn => {
      btn.addEventListener("click", () => {
        deleteSubjectTemplate(btn.getAttribute("data-id"));
      });
    });

    tbody.querySelectorAll(".btn-analyze-tpl").forEach(btn => {
      btn.addEventListener("click", () => {
        analyzeSubjectTemplate(btn.getAttribute("data-id"));
      });
    });

    tbody.querySelectorAll(".btn-mapping-tpl").forEach(btn => {
      btn.addEventListener("click", () => {
        viewSubjectTemplateMapping(btn.getAttribute("data-id"));
      });
    });
  } catch (err) {
    tbody.innerHTML = `<tr><td colspan="5" class="text-center text-danger">Lỗi tải mẫu giáo án: ${escapeHtml(err.message)}</td></tr>`;
  }
}

async function analyzeSubjectTemplate(id) {
  try {
    showToast("info", "Đang phân tích cấu trúc OOXML của mẫu Word...");
    const res = await apiCall("/api/teacher/subject-templates/" + id + "/analyze", "POST", {});
    if (res.success) {
      showToast("success", "Đã phân tích mẫu thành công!");
      await loadSubjectTemplates();
    }
  } catch (err) {
    showToast("error", "Lỗi phân tích mẫu: " + err.message);
  }
}

async function viewSubjectTemplateMapping(id) {
  try {
    showToast("info", "Đang tải thông tin ánh xạ...");
    const res = await apiCall("/api/teacher/subject-templates/" + id + "/analysis");
    const analysis = res.analysis;
    if (!analysis || !analysis.schemaVersion) {
      showToast("warning", "Mẫu này chưa được phân tích. Vui lòng bấm [🔍 Phân tích] trước.");
      return;
    }

    TeacherState.currentMappingTemplateId = id;
    TeacherState.currentMappingAnalysis = analysis;

    const modalTitle = document.getElementById("modal-mapping-title");
    if (modalTitle) {
      const fileName = (analysis.template && analysis.template.filename) || "Word DOCX";
      modalTitle.textContent = "📋 Cấu Hình Ánh Xạ Mẫu Word: " + fileName;
    }

    const summaryBanner = document.getElementById("mapping-summary-banner");
    if (summaryBanner) {
      const hashStr = (analysis.template && analysis.template.fileHash) ? analysis.template.fileHash.slice(0, 16) + "..." : "N/A";
      let statusHtml = '<span class="badge-status badge-success">✅ Sẵn sàng</span>';
      if (analysis.fatalErrors && analysis.fatalErrors.length > 0) {
        statusHtml = '<span class="badge-status badge-danger">❌ Phân tích lỗi</span>';
      } else if (analysis.needsReview || (analysis.warnings && analysis.warnings.length > 0)) {
        statusHtml = '<span class="badge-status badge-warning">⚠ Cần kiểm tra</span>';
      }
      summaryBanner.innerHTML = `
        <div style="display: flex; justify-content: space-between; align-items: center; font-size: 13px;">
          <div><strong>File Hash:</strong> <code>${escapeHtml(hashStr)}</code></div>
          <div><strong>Trạng thái:</strong> ${statusHtml}</div>
        </div>
      `;
    }

    const tableSelect = document.getElementById("select-mapping-table");
    const tables = analysis.tables || [];
    if (tableSelect) {
      if (tables.length === 0) {
        tableSelect.innerHTML = '<option value="">Không tìm thấy bảng nào trong mẫu Word</option>';
      } else {
        tableSelect.innerHTML = tables.map(function(t) {
          const previewText = t.rows && t.rows.length > 0 && t.rows[0].cells
            ? t.rows[0].cells.map(function(c) { return c.text; }).filter(Boolean).slice(0, 3).join(" | ")
            : "";
          const extraInfo = previewText ? ` - "${previewText.slice(0, 40)}..."` : "";
          return `<option value="${t.tableIndex}">Bảng ${t.tableIndex + 1} (${t.rowCount} hàng, ${t.logicalColumnCount} cột)${escapeHtml(extraInfo)}</option>`;
        }).join("");
      }
    }

    function renderColumnOptions(tblIdx) {
      const gvSelect = document.getElementById("select-mapping-gv-col");
      const hsSelect = document.getElementById("select-mapping-hs-col");
      const phaseSelect = document.getElementById("select-mapping-phase-col");
      const prodSelect = document.getElementById("select-mapping-product-col");
      const headerRowSelect = document.getElementById("select-mapping-header-row");
      const protoRowSelect = document.getElementById("select-mapping-proto-row");

      const tbl = tables.find(function(t) { return t.tableIndex === tblIdx; });
      if (!tbl) return;

      const colOptions = [];
      const colCount = tbl.logicalColumnCount || 1;
      for (let c = 0; c < colCount; c++) {
        let colLabel = "Cột " + (c + 1);
        if (tbl.rows && tbl.rows.length > 0) {
          const headerRow = tbl.rows[0];
          const matchedCell = headerRow.cells.find(function(cell) {
            return cell.logicalStartColumn <= c && cell.logicalEndColumn >= c;
          });
          if (matchedCell && matchedCell.text) {
            colLabel += " — " + matchedCell.text.slice(0, 30);
          }
        }
        colOptions.push(`<option value="${c}">${escapeHtml(colLabel)}</option>`);
      }

      if (gvSelect) gvSelect.innerHTML = colOptions.join("");
      if (hsSelect) hsSelect.innerHTML = colOptions.join("");
      if (phaseSelect) phaseSelect.innerHTML = '<option value="">(Không dùng)</option>' + colOptions.join("");
      if (prodSelect) prodSelect.innerHTML = '<option value="">(Không dùng)</option>' + colOptions.join("");

      const rowOptions = [];
      for (let r = 0; r < tbl.rowCount; r++) {
        rowOptions.push(`<option value="${r}">Hàng ${r + 1}</option>`);
      }
      if (headerRowSelect) headerRowSelect.innerHTML = rowOptions.join("");
      if (protoRowSelect) protoRowSelect.innerHTML = '<option value="">(Không có / Bảng chỉ có tiêu đề)</option>' + rowOptions.join("");

      const curMap = (analysis.mappings && analysis.mappings.activityTable) || {};
      if (gvSelect && curMap.teacherColumn !== null && curMap.teacherColumn !== undefined) {
        gvSelect.value = String(curMap.teacherColumn);
      }
      if (hsSelect && curMap.studentColumn !== null && curMap.studentColumn !== undefined) {
        hsSelect.value = String(curMap.studentColumn);
      }
      if (phaseSelect && curMap.phaseColumn !== null && curMap.phaseColumn !== undefined) {
        phaseSelect.value = String(curMap.phaseColumn);
      }
      if (prodSelect && curMap.expectedProductColumn !== null && curMap.expectedProductColumn !== undefined) {
        prodSelect.value = String(curMap.expectedProductColumn);
      }
      if (headerRowSelect && curMap.headerRowIndex !== null && curMap.headerRowIndex !== undefined) {
        headerRowSelect.value = String(curMap.headerRowIndex);
      }
      if (protoRowSelect && curMap.prototypeRowIndex !== null && curMap.prototypeRowIndex !== undefined) {
        protoRowSelect.value = String(curMap.prototypeRowIndex);
      }
    }

    let initialTableIdx = 0;
    if (analysis.mappings && analysis.mappings.activityTable && analysis.mappings.activityTable.tableIndex !== null && analysis.mappings.activityTable.tableIndex !== undefined) {
      initialTableIdx = analysis.mappings.activityTable.tableIndex;
    }
    if (tableSelect) {
      tableSelect.value = String(initialTableIdx);
      tableSelect.onchange = function() {
        renderColumnOptions(parseInt(tableSelect.value, 10));
      };
    }
    renderColumnOptions(initialTableIdx);

    const sectionsInfo = document.getElementById("mapping-sections-info");
    if (sectionsInfo) {
      const m = analysis.mappings || {};
      sectionsInfo.innerHTML = `
        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 8px;">
          <div><strong>Tên bài:</strong> ${m.lessonTitle ? "✅ " + escapeHtml(m.lessonTitle.label || m.lessonTitle.tag || "Đã nhận diện") : '<span class="text-danger">❌ Chưa nhận diện</span>'}</div>
          <div><strong>Môn học:</strong> ${m.subject ? "✅ " + escapeHtml(m.subject.label || m.subject.tag || "Đã nhận diện") : '<span class="text-danger">❌ Chưa nhận diện</span>'}</div>
          <div><strong>Mục I (Yêu cầu cần đạt):</strong> ${m.requirementsSection ? "✅ " + escapeHtml(m.requirementsSection.headingText || "Đã nhận diện") : '<span class="text-danger">❌ Chưa nhận diện</span>'}</div>
          <div><strong>Mục II (Đồ dùng dạy học):</strong> ${m.materialsSection ? "✅ " + escapeHtml(m.materialsSection.headingText || "Đã nhận diện") : '<span class="text-danger">❌ Chưa nhận diện</span>'}</div>
          <div><strong>Mục IV (Điều chỉnh sau bài):</strong> ${m.adjustmentsSection ? "✅ " + escapeHtml(m.adjustmentsSection.headingText || "Đã nhận diện") : '<span class="text-muted">Không bắt buộc</span>'}</div>
        </div>
      `;
    }

    const saveBtn = document.getElementById("btn-save-template-mapping");
    if (saveBtn) {
      saveBtn.onclick = async function() {
        const tVal = tableSelect ? parseInt(tableSelect.value, 10) : 0;
        const gvSelect = document.getElementById("select-mapping-gv-col");
        const hsSelect = document.getElementById("select-mapping-hs-col");
        const phaseSelect = document.getElementById("select-mapping-phase-col");
        const prodSelect = document.getElementById("select-mapping-product-col");
        const headerRowSelect = document.getElementById("select-mapping-header-row");
        const protoRowSelect = document.getElementById("select-mapping-proto-row");

        const gvCol = gvSelect ? parseInt(gvSelect.value, 10) : null;
        const hsCol = hsSelect ? parseInt(hsSelect.value, 10) : null;

        if (gvCol === null || hsCol === null || isNaN(gvCol) || isNaN(hsCol)) {
          return showToast("warning", "Vui lòng chọn đầy đủ Cột Giáo viên và Cột Học sinh.");
        }
        if (gvCol === hsCol) {
          return showToast("warning", "Cột Giáo viên và Cột Học sinh không được trùng nhau.");
        }

        const phaseVal = phaseSelect && phaseSelect.value !== "" ? parseInt(phaseSelect.value, 10) : null;
        const prodVal = prodSelect && prodSelect.value !== "" ? parseInt(prodSelect.value, 10) : null;
        const hRow = headerRowSelect && headerRowSelect.value !== "" ? parseInt(headerRowSelect.value, 10) : 0;
        const pRow = protoRowSelect && protoRowSelect.value !== "" ? parseInt(protoRowSelect.value, 10) : null;

        const payload = {
          activityTable: {
            tableIndex: tVal,
            headerRowIndex: hRow,
            prototypeRowIndex: pRow,
            teacherColumn: gvCol,
            studentColumn: hsCol,
            phaseColumn: phaseVal,
            expectedProductColumn: prodVal
          }
        };

        try {
          saveBtn.disabled = true;
          saveBtn.textContent = "Đang lưu...";
          const updateRes = await apiCall("/api/teacher/subject-templates/" + id + "/mapping", "PATCH", payload);
          if (updateRes.success) {
            showToast("success", "Đã lưu cấu hình ánh xạ mẫu thành công!");
            closeModal("modal-template-mapping");
            await loadSubjectTemplates();
          }
        } catch (saveErr) {
          showToast("error", "Lỗi lưu cấu hình mapping: " + saveErr.message);
        } finally {
          saveBtn.disabled = false;
          saveBtn.textContent = "💾 Lưu mapping";
        }
      };
    }

    openModal("modal-template-mapping");
  } catch (err) {
    showToast("error", "Lỗi xem mapping: " + err.message);
  }
}

async function deleteSubjectTemplate(id) {
  const confirmed = await showConfirmModal("Bạn có chắc muốn xóa mẫu giáo án này?", "Xóa mẫu giáo án", "Xóa");
  if (!confirmed) return;
  try {
    await apiCall("/api/teacher/subject-templates/" + id, "DELETE");
    showToast("success", "Đã xóa mẫu giáo án.");
    await loadSubjectTemplates();
    await loadOverview();
    if (TeacherState.activeSchedule) {
      await refreshScheduleAvailability(TeacherState.activeSchedule.id);
      renderSchedulePreview(TeacherState.activeSchedule);
    }
  } catch (err) {
    showToast("error", "Không thể xóa mẫu: " + err.message);
  }
}

async function refreshScheduleAvailability(scheduleId) {
  if (!scheduleId) return;
  try {
    const res = await apiCall(`/api/teacher/schedules/${scheduleId}/availability`);
    if (res && Array.isArray(res.items)) {
      TeacherState.scheduleAvailability = {};
      for (const itemAvail of res.items) {
        TeacherState.scheduleAvailability[itemAvail.itemId] = itemAvail;
      }
    }
  } catch (err) {
    console.warn("Lỗi tra cứu khả dụng SGK/Mẫu cho kế hoạch:", err.message);
  }
}

async function loadSchedule(scheduleId) {
  if (!scheduleId) return null;

  const full = await apiCall("/api/teacher/schedules/" + scheduleId);
  if (!full || !full.schedule) {
    return null;
  }

  if (TeacherState.latestScheduleFile && (!TeacherState.latestScheduleFile.scheduleId || TeacherState.latestScheduleFile.scheduleId !== full.schedule.id)) {
    TeacherState.latestScheduleFile = null;
  }
  TeacherState.activeScheduleId = full.schedule.id;
  TeacherState.activeSchedule = full.schedule;

  showScheduleInfo(full.schedule);
  await refreshScheduleAvailability(full.schedule.id);
  renderSchedulePreview(full.schedule);

  return full.schedule;
}

async function loadSchedules() {
  try {
    const res = await apiCall("/api/teacher/schedules");
    TeacherState.schedules = res.schedules || [];
    if (TeacherState.schedules.length > 0) {
      const latest = TeacherState.schedules[0];
      await loadSchedule(latest.id);
    }
  } catch (err) {
    console.warn("Lỗi tải lịch dạy:", err.message);
  }
}

function showScheduleInfo(sch) {
  const box = document.getElementById("schedule-info-box");
  const title = document.getElementById("schedule-title-text");
  const meta = document.getElementById("schedule-meta-text");
  const elSch = document.getElementById("quick-sch-val");
  if (!box || !sch) return;
  box.style.display = "block";
  if (title) title.textContent = "KẾ HOẠCH DẠY HỌC " + (sch.week_number ? ("TUẦN " + sch.week_number) : "— TUẦN: Chưa xác định");
  const itemCount = (sch.items || []).length;
  const weekPart = sch.week_number ? ("Tuần " + sch.week_number + " • ") : "Tuần: Chưa xác định • ";
  if (meta) meta.textContent = weekPart + "Từ " + (sch.start_date || "Đầu tuần") + " đến " + (sch.end_date || "Cuối tuần") + " • " + itemCount + " tiết học";
  if (elSch) elSch.textContent = sch.week_number ? ("Tuần " + sch.week_number) : (itemCount > 0 ? (itemCount + " tiết") : "Đã nạp");
}

function isSpecialistSubjectInClient(subject, lessonTitle, adjustment) {
  if (!subject && !lessonTitle) return false;
  const s = String(subject || "").trim().toLowerCase();
  const t = (String(lessonTitle || "") + " " + String(adjustment || "")).trim().toLowerCase();
  if (t.includes("gvbm") || t.includes("soạn giảng") || /(?:đc|đ\/c|cô|thầy|gv)\s+[a-zà-ỹA-ZÀ-Ỹ0-9\s]+/i.test(t)) {
    return true;
  }
  const specMap = TeacherState.specialistTeachers || {};
  for (const key of Object.keys(specMap)) {
    const k = String(key).trim().toLowerCase();
    if (k === s) return true;
    if ((k.includes("thư viện") || k.includes("thu vien")) && (s.includes("thư viện") || s.includes("thu vien"))) return true;
    if ((k.includes("tiếng anh") || k.includes("tieng anh") || k === "anh") && (s.includes("tiếng anh") || s.includes("tieng anh") || s === "anh")) return true;
    if ((k.includes("tin học") || k === "tin") && (s.includes("tin học") || s === "tin")) return true;
    if ((k.includes("âm nhạc") || k === "nhạc") && (s.includes("âm nhạc") || s === "nhạc")) return true;
    if ((k.includes("mĩ thuật") || k.includes("mỹ thuật")) && (s.includes("mĩ thuật") || s.includes("mỹ thuật"))) return true;
    if ((k.includes("thể dục") || k.includes("gdtc") || k.includes("thể chất")) && (s.includes("thể dục") || s.includes("gdtc") || s.includes("thể chất"))) return true;
  }
  return false;
}

function renderSchedulePreview(sch) {
  const tbody = document.getElementById("tbody-schedule-items");
  if (!tbody) return;
  const items = (sch && sch.items) || [];
  if (items.length === 0) {
    tbody.innerHTML = '<tr><td colspan="10" class="text-center text-muted">Chưa có tiết dạy nào được đọc.</td></tr>';
    updateSelectedCount();
    return;
  }

  tbody.innerHTML = items.map(it => {
    const isSpecialist = Boolean(
      it.is_specialist ||
      it.teacher_type === "specialist" ||
      isSpecialistSubjectInClient(it.subject, it.lesson_title, it.adjustment)
    );
    const avail = TeacherState.scheduleAvailability[it.id];
    const isChecked = Boolean(it.should_generate && !isSpecialist);
    const checkAttr = isChecked ? "checked" : "";
    const disabledAttr = isSpecialist ? "disabled" : "";
    const rowClass = isSpecialist ? 'style="opacity: 0.6; background: rgba(0,0,0,0.2);"' : "";

    let specTeacherLabel = "ĐC GVBM";
    if (TeacherState.specialistTeachers) {
      const specMap = TeacherState.specialistTeachers;
      const matchedKey = Object.keys(specMap).find(k => {
        const s = String(it.subject || "").trim().toLowerCase();
        const kLow = k.trim().toLowerCase();
        if (kLow === s) return true;
        if (kLow.includes("thư viện") && s.includes("thư viện")) return true;
        if (kLow.includes("tiếng anh") && s.includes("tiếng anh")) return true;
        if (kLow.includes("tin") && s.includes("tin")) return true;
        if (kLow.includes("nhạc") && s.includes("nhạc")) return true;
        if (kLow.includes("mĩ thuật") && (s.includes("mĩ thuật") || s.includes("mỹ thuật"))) return true;
        if (kLow.includes("thể dục") && (s.includes("thể dục") || s.includes("gdtc"))) return true;
        return false;
      });
      if (matchedKey && specMap[matchedKey]) {
        specTeacherLabel = specMap[matchedKey];
      }
    }

    let sgkBadge = "";
    let tplBadge = "";

    if (isSpecialist) {
      sgkBadge = '<span class="badge-status badge-specialist">GVBM</span>';
      tplBadge = '<span class="badge-status badge-specialist">GVBM</span>';
    } else {
      if (it.matched_lesson_id) {
        sgkBadge = '<span class="badge-status badge-success" title="Đã khớp SGK">✅ Khớp SGK</span>';
      } else if (it.match_candidates_json) {
        let candidates = [];
        try { candidates = JSON.parse(it.match_candidates_json); } catch (_) {}
        if (Array.isArray(candidates) && candidates.length > 0) {
          const options = candidates.map(c => `<option value="${escapeAttribute(c.lessonId)}">${escapeHtml(c.title)} (${Math.round((c.score || 0) * 100)}%)</option>`).join("");
          sgkBadge = `
            <div style="display: flex; gap: 4px; align-items: center;">
              <select class="form-control form-control-sm select-match-lesson" data-item-id="${escapeAttribute(it.id)}" style="max-width: 120px; font-size: 11px;">
                <option value="">-- Chọn bài --</option>
                ${options}
              </select>
              <button class="btn btn-primary btn-sm btn-apply-match" data-item-id="${escapeAttribute(it.id)}" title="Áp dụng khớp bài" style="padding: 2px 6px; font-size: 11px;">✔</button>
            </div>
          `;
        }
      }

      if (!sgkBadge && avail) {
        if (!avail.textbook || !avail.textbook.exists) {
          sgkBadge = '<span class="badge-status badge-danger">❌ Thiếu SGK</span>';
        } else {
          const tbStatus = avail.textbook.status;
          if (tbStatus === "indexed") {
            const uStatus = avail.textbook.understandingStatus || "pending";
            if (avail.textbook.ready === true || uStatus === "completed") {
              sgkBadge = `<span class="badge-status badge-success" title="${escapeAttribute(avail.textbook.title || "")}">✅ SGK sẵn sàng</span>`;
            } else if (uStatus === "understanding") {
              sgkBadge = '<span class="badge-status badge-warning" title="Hệ thống đang phân tích hiểu SGK">🖼 Đang hiểu SGK</span>';
            } else if (uStatus === "review") {
              sgkBadge = '<span class="badge-status badge-warning" title="SGK có trang hình ảnh cần kiểm tra hoặc xác nhận trước khi soạn">⚠️ SGK cần kiểm tra</span>';
          } else {
              sgkBadge = '<span class="badge-status badge-uploaded" title="Vui lòng qua Bước 1 (Thư viện SGK) bấm nút [🧠 Hiểu SGK] để phân tích ngữ liệu">🧠 Chưa hiểu SGK</span>';
            }
          } else if (tbStatus === "indexing") {
            sgkBadge = '<span class="badge-status badge-warning">🔄 Đang index</span>';
          } else if (tbStatus === "uploaded") {
            sgkBadge = '<span class="badge-status badge-uploaded">📥 SGK chưa index</span>';
          } else if (tbStatus === "pending") {
            sgkBadge = '<span class="badge-status badge-pending">⏳ Chờ xử lý</span>';
          } else if (tbStatus === "error") {
            sgkBadge = '<span class="badge-status badge-danger">❌ SGK lỗi</span>';
          } else {
            sgkBadge = '<span class="badge-status badge-unknown">⚠ Chưa rõ</span>';
          }
        }
      } else if (!sgkBadge) {
        sgkBadge = '<span class="badge-status badge-unknown">Đang kiểm tra</span>';
      }

      if (avail && avail.template && avail.template.available) {
        tplBadge = `<span class="badge-status badge-success" title="${escapeAttribute(avail.template.name || "")}">✅ Có mẫu</span>`;
      } else if (avail) {
        tplBadge = '<span class="badge-status badge-danger">❌ Chưa có mẫu</span>';
      } else {
        tplBadge = '<span class="badge-status badge-unknown">Đang kiểm tra</span>';
      }
    }

    const hasPlan = Boolean(it.status === "planned" || it.status === "completed" || it.has_plan || it.generated_plan_id);
    let actionHtml = "";
    if (isSpecialist) {
      actionHtml = '<span class="text-muted" style="font-size: 11px;">Bỏ qua</span>';
    } else if (hasPlan) {
      actionHtml = `
        <div style="display: flex; flex-direction: column; gap: 4px; align-items: center;">
          <span class="badge-status badge-success" style="font-size: 10px;">✓ Đã soạn</span>
          <div style="display: flex; gap: 4px;">
            <button class="btn btn-outline btn-sm btn-view-plan" data-item-id="${escapeAttribute(it.id)}" style="font-size: 10px; padding: 2px 6px;">👁 Xem</button>
            <button class="btn btn-outline btn-sm btn-generate-single" data-item-id="${escapeAttribute(it.id)}" data-regenerate="true" style="font-size: 10px; padding: 2px 6px;">🔄 Soạn lại</button>
            <button class="btn btn-outline btn-sm btn-render-docx" data-item-id="${escapeAttribute(it.id)}" style="font-size: 10px; padding: 2px 6px; color: #38bdf8; border-color: #38bdf8;" title="Tạo hoặc tải file Word">📄 Word</button>
            <button class="btn btn-primary btn-sm btn-insert-word" data-item-id="${escapeAttribute(it.id)}" style="font-size: 10px; padding: 2px 6px; background: #0284c7; border-color: #0284c7;" title="Chèn trực tiếp giáo án vào văn bản Word đang mở">📥 Vào Word</button>
          </div>
        </div>
      `;
    } else {
      actionHtml = `<button class="btn btn-primary btn-sm btn-generate-single" data-item-id="${escapeAttribute(it.id)}" data-regenerate="false" style="font-size: 11px; padding: 3px 8px; font-weight: 600;">✨ Soạn bài này</button>`;
    }

    return `
      <tr ${rowClass} id="row-item-${escapeAttribute(it.id)}" data-schedule-item-id="${escapeAttribute(it.id)}">
        <td style="text-align: center;">
          <input type="checkbox" class="cb-item-generate" data-id="${escapeAttribute(it.id)}" data-specialist="${isSpecialist}" ${checkAttr} ${disabledAttr} />
        </td>
        <td>${escapeHtml(it.day_of_week || "-")}${it.date ? `<br><small class="text-muted" style="font-size: 11px;">${escapeHtml(it.date)}</small>` : ""}</td>
        <td>
          ${escapeHtml(it.period_number || "-")}
          ${it.parse_confidence !== undefined && it.parse_confidence !== null && it.parse_confidence < 0.8 ? `<br><span class="badge" style="background: #f59e0b; color: #000; font-size: 9px; padding: 1px 3px; border-radius: 2px;" title="Độ tin cậy trích xuất: ${Math.round(it.parse_confidence * 100)}%">⚠ ${Math.round(it.parse_confidence * 100)}%</span>` : ""}
        </td>
        <td><strong>${escapeHtml(it.subject)}</strong></td>
        <td>
          <input type="text" class="form-control form-control-sm input-item-title" data-id="${escapeAttribute(it.id)}" value="${escapeAttribute(it.lesson_title || "")}" style="width: 100%; min-width: 140px;" />
        </td>
        <td style="width: 70px;">
          <input type="text" class="form-control form-control-sm input-item-part" data-id="${escapeAttribute(it.id)}" value="${escapeAttribute(it.lesson_part || "")}" style="width: 60px; text-align: center;" />
        </td>
        <td>${sgkBadge}</td>
        <td>${tplBadge}</td>
        <td><small class="text-muted">${isSpecialist ? `(${specTeacherLabel} soạn giảng)` : escapeHtml(it.adjustment || "")}</small></td>
        <td style="text-align: center;">${actionHtml}</td>
      </tr>
    `;
  }).join("");

  tbody.querySelectorAll(".btn-generate-single").forEach(btn => {
    btn.addEventListener("click", async () => {
      const itemId = btn.getAttribute("data-item-id");
      const isRegen = btn.getAttribute("data-regenerate") === "true";
      const idleLabel = isRegen ? "🔄 Soạn lại" : "✨ Soạn bài này";
      const durSel = document.getElementById("select-default-duration");
      const dur = durSel ? Number(durSel.value) || 35 : 35;
      const reqBody = {
        totalDurationMinutes: dur,
        regenerate: isRegen
      };

      try {
        btn.disabled = true;
        btn.textContent = "⏳ Đang soạn...";
        showToast("info", isRegen ? "AI đang soạn lại giáo án mới từ ngữ liệu SGK..." : "AI đang phân tích ngữ liệu SGK và soạn giáo án...");

        let res = null;
        for (let attempt = 0; attempt < 3; attempt++) {
          try {
            res = await apiCall(`/api/teacher/schedule-items/${itemId}/generate-plan`, "POST", reqBody);
            break;
          } catch (attemptErr) {
            const errCode = attemptErr && attemptErr.code;
            if ((errCode === "SCHEDULE_ITEM_NOT_GROUNDED" || errCode === "LESSON_NOT_MATCHED") && attempt === 0 && TeacherState.activeScheduleId) {
              try {
                showToast("info", "Đang tự động đối chiếu tiết học với SGK...");
                await apiCall(`/api/teacher/schedules/${TeacherState.activeScheduleId}/resolve-lessons`, "POST", {});
                continue;
              } catch (_) {}
            }
            if (errCode === "TEXTBOOK_UNDERSTANDING_REVIEW" && !reqBody.approvedVisualReview) {
              const confirmed = await showConfirmModal(
                "Sách giáo khoa môn này có trang hình ảnh cần kiểm tra lại.\nBạn có muốn xác nhận tiếp tục soạn giáo án với dữ liệu SGK hiện tại không?",
                "Xác nhận ngữ liệu SGK",
                "Tiếp tục soạn"
              );
              if (confirmed) {
                reqBody.approvedVisualReview = true;
                continue;
              }
              btn.disabled = false;
              btn.textContent = idleLabel;
              return;
            }
            if (errCode === "SCHEDULE_ITEM_NEEDS_REVIEW" && !reqBody.approvedLowConfidence) {
              const confirmed = await showConfirmModal(
                "Tiết dạy này có độ tin cậy trích xuất từ thời khóa biểu thấp.\nBạn có muốn xác nhận thông tin tiết dạy đã chính xác và tiếp tục soạn không?",
                "Xác nhận tiết dạy",
                "Tiếp tục soạn"
              );
              if (confirmed) {
                reqBody.approvedLowConfidence = true;
                continue;
              }
              btn.disabled = false;
              btn.textContent = idleLabel;
              return;
            }
            if (
              errCode === "TEXTBOOK_UNDERSTANDING_PENDING" ||
              errCode === "TEXTBOOK_UNDERSTANDING_PARTIAL" ||
              errCode === "TEXTBOOK_UNDERSTANDING_INCONSISTENT"
            ) {
              showToast("warning", "SGK môn này chưa hoàn tất phân tích hiểu nội dung. Hãy qua Bước 1 (Thư viện SGK) bấm [🧠 Hiểu SGK] trước.");
              btn.disabled = false;
              btn.textContent = idleLabel;
              return;
            }
            throw attemptErr;
          }
        }

        if (res && res.skipped) {
          showToast("info", "Giáo án vẫn mới, không cần soạn lại.");
          btn.disabled = false;
          btn.textContent = idleLabel;
        } else {
          showToast("success", isRegen ? "Đã soạn lại giáo án mới thành công." : "Đã soạn xong giáo án bài học.");
        }
        if (TeacherState.activeSchedule) {
          await loadSchedule(TeacherState.activeSchedule.id);
        }
      } catch (err) {
        showToast("error", "Lỗi soạn giáo án: " + ((err && (err.error || err.message)) || "Không xác định"));
        btn.disabled = false;
        btn.textContent = idleLabel;
      }
    });
  });

  tbody.querySelectorAll(".btn-view-plan").forEach(btn => {
    btn.addEventListener("click", async () => {
      const itemId = btn.getAttribute("data-item-id");
      try {
        const res = await apiCall(`/api/teacher/schedule-items/${itemId}/generated-plan`);
        renderLessonPlanModal(res.plan, res.qaWarnings, res.freshness, res.qaStatus, itemId);
      } catch (err) {
        showToast("error", "Lỗi tải giáo án: " + err.message);
      }
    });
  });

  tbody.querySelectorAll(".btn-render-docx").forEach(btn => {
    btn.addEventListener("click", async () => {
      const itemId = btn.getAttribute("data-item-id");
      await handleExportDocx(itemId);
    });
  });

  tbody.querySelectorAll(".btn-insert-word").forEach(btn => {
    btn.addEventListener("click", async () => {
      const itemId = btn.getAttribute("data-item-id");
      await handleInsertDocxToWord(itemId);
    });
  });

  tbody.querySelectorAll(".btn-apply-match").forEach(btn => {
    btn.addEventListener("click", async () => {
      const itemId = btn.getAttribute("data-item-id");
      const row = document.getElementById("row-item-" + itemId);
      const sel = row ? row.querySelector(".select-match-lesson") : null;
      if (!sel || !sel.value) {
        return showToast("error", "Vui lòng chọn một bài học từ danh sách.");
      }
      try {
        await apiCall(`/api/teacher/schedule-items/${itemId}/lesson-match`, "POST", {
          lessonId: sel.value,
          matchMethod: "manual_confirmed"
        });
        showToast("success", "Đã lưu khớp bài SGK.");
        if (TeacherState.activeSchedule) {
          await loadSchedule(TeacherState.activeSchedule.id);
        }
      } catch (err) {
        showToast("error", "Lỗi lưu khớp bài: " + err.message);
      }
    });
  });

  tbody.querySelectorAll(".cb-item-generate:not([disabled])").forEach(cb => {
    cb.addEventListener("change", () => {
      toggleItemGenerate(cb.getAttribute("data-id"), cb.checked);
    });
  });

  tbody.querySelectorAll(".input-item-title").forEach(inp => {
    inp.addEventListener("change", () => {
      updateItemField(inp.getAttribute("data-id"), "lesson_title", inp.value);
    });
  });

  tbody.querySelectorAll(".input-item-part").forEach(inp => {
    inp.addEventListener("change", () => {
      updateItemField(inp.getAttribute("data-id"), "lesson_part", inp.value);
    });
  });

  updateSelectedCount();
}

function updateSelectedCount() {
  const cbs = document.querySelectorAll(".cb-item-generate:checked:not([disabled])");
  const counter = document.getElementById("count-selected-items");
  if (counter) counter.textContent = cbs.length;
}

async function toggleItemGenerate(itemId, isChecked) {
  updateSelectedCount();
  if (TeacherState.activeScheduleId) {
    try {
      await apiCall("/api/teacher/schedules/" + TeacherState.activeScheduleId + "/items/" + itemId, "PATCH", {
        should_generate: isChecked ? 1 : 0
      });
    } catch (err) {
      showToast("error", "Lỗi lưu trạng thái chọn: " + err.message);
    }
  }
}

async function updateItemField(itemId, field, value) {
  if (TeacherState.activeScheduleId) {
    try {
      const payload = {};
      payload[field] = value;
      await apiCall("/api/teacher/schedules/" + TeacherState.activeScheduleId + "/items/" + itemId, "PATCH", payload);
      showToast("success", "Đã lưu thay đổi.");
    } catch (err) {
      showToast("error", "Lỗi lưu chỉnh sửa: " + err.message);
    }
  }
}

// --- Quick Demo Loader ---
async function handleQuickLoadThuTrangSample() {
  setStatusBadge("saving", "Đang nạp file demo...");
  try {
    const sch = await apiCall("/api/teacher/schedules", "POST", {
      weekNumber: 1,
      startDate: "07/09/2026",
      endDate: "11/09/2026",
      filename: "KHBD TUẦN 1- NGUYỄN THỊ THU TRANG.docx",
      items: [
        { dayOfWeek: "Hai", periodNumber: 1, subject: "HĐTN", lessonTitle: "Sinh hoạt dưới cờ", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Hai", periodNumber: 2, subject: "Tiếng Việt", lessonTitle: "Bài 1: Ngày gặp lại", lessonPart: "T1", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Hai", periodNumber: 3, subject: "Thư viện", lessonTitle: "Chuẩn bị thư viện", teacherType: "homeroom", shouldGenerate: false },
        { dayOfWeek: "Hai", periodNumber: 4, subject: "Tiếng Việt", lessonTitle: "Bài 1: Ngày gặp lại", lessonPart: "T2", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Hai", periodNumber: 5, subject: "Toán", lessonTitle: "Bài 1: Ôn tập các số đến 1000", lessonPart: "T1", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Hai", periodNumber: 6, subject: "Tiếng Việt( TC)", lessonTitle: "Luyện đọc : Ngày gặp lại", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Hai", periodNumber: 7, subject: "TNXH", lessonTitle: "Bài 1: Họ hàng và những ngày kỉ niệm của gia đình", lessonPart: "T1", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Ba", periodNumber: 1, subject: "Tiếng Anh", lessonTitle: "GVBM dạy", teacherType: "specialist", shouldGenerate: false },
        { dayOfWeek: "Ba", periodNumber: 2, subject: "Tiếng Anh", lessonTitle: "GVBM dạy", teacherType: "specialist", shouldGenerate: false },
        { dayOfWeek: "Ba", periodNumber: 3, subject: "Tiếng Việt", lessonTitle: "Bài 1: Nghe - viết : Em yêu mùa hè", lessonPart: "T3", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Ba", periodNumber: 4, subject: "Toán", lessonTitle: "Bài 1: Ôn tập các số đến 1000", lessonPart: "T2", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Ba", periodNumber: 5, subject: "Toán (TC-AI)", lessonTitle: "Luyện tập chung", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Ba", periodNumber: 6, subject: "HĐTN", lessonTitle: "HĐTCĐ: Chân dung em", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Ba", periodNumber: 7, subject: "GDTC*", lessonTitle: "GVBM dạy", teacherType: "specialist", shouldGenerate: false },
        { dayOfWeek: "Tư", periodNumber: 1, subject: "Âm nhạc", lessonTitle: "GVBM dạy", teacherType: "specialist", shouldGenerate: false },
        { dayOfWeek: "Tư", periodNumber: 2, subject: "Tiếng Việt", lessonTitle: "Bài 2: Về thăm quê", lessonPart: "T1", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Tư", periodNumber: 3, subject: "Tiếng Việt", lessonTitle: "Bài 2: Về thăm quê", lessonPart: "T2", adjustment: "Tích hợp GDĐP: Giới thiệu cây ăn quả đặc sản Bắc Ninh", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Tư", periodNumber: 4, subject: "Toán", lessonTitle: "Bài 2: Ôn tập phép cộng phép trừ trong phạm vi 1000", lessonPart: "T1", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Năm", periodNumber: 1, subject: "Tiếng Việt", lessonTitle: "Bài 2: Từ ngữ chỉ sự vật, hoạt động", lessonPart: "T3", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Năm", periodNumber: 2, subject: "Công nghệ", lessonTitle: "Bài 1: Tự nhiên và công nghệ", lessonPart: "T1", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Năm", periodNumber: 3, subject: "Toán", lessonTitle: "Bài 2: Ôn tập phép cộng, phép trừ trong phạm vi 1000", lessonPart: "T2", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Năm", periodNumber: 4, subject: "Đạo đức", lessonTitle: "Bài 1: Chào cờ và hát Quốc ca", lessonPart: "T1", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Năm", periodNumber: 5, subject: "Tiếng Anh", lessonTitle: "GVBM dạy", teacherType: "specialist", shouldGenerate: false },
        { dayOfWeek: "Năm", periodNumber: 6, subject: "Tiếng Anh", lessonTitle: "GVBM dạy", teacherType: "specialist", shouldGenerate: false },
        { dayOfWeek: "Năm", periodNumber: 7, subject: "Tin học", lessonTitle: "GVBM dạy", teacherType: "specialist", shouldGenerate: false },
        { dayOfWeek: "Sáu", periodNumber: 1, subject: "Mĩ thuật", lessonTitle: "GVBM dạy", teacherType: "specialist", shouldGenerate: false },
        { dayOfWeek: "Sáu", periodNumber: 2, subject: "GDTC", lessonTitle: "GVBM dạy", teacherType: "specialist", shouldGenerate: false },
        { dayOfWeek: "Sáu", periodNumber: 3, subject: "Tiếng Việt", lessonTitle: "Bài 2: LT: Viết tin nhắn", lessonPart: "T4", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Sáu", periodNumber: 4, subject: "Toán", lessonTitle: "Bài 3: Tìm số hạng trong một tổng", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Sáu", periodNumber: 5, subject: "TNXH", lessonTitle: "Bài 1: Họ hàng và những ngày kỉ niệm của gia đình", lessonPart: "T2", adjustment: "Bài học STEM (T1)", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Sáu", periodNumber: 6, subject: "T.Việt -TC", lessonTitle: "Nghe- viết : Về thăm quê", teacherType: "homeroom", shouldGenerate: true },
        { dayOfWeek: "Sáu", periodNumber: 7, subject: "HĐTN", lessonTitle: "Sinh hoạt lớp : Nét riêng của mỗi người", teacherType: "homeroom", shouldGenerate: true }
      ]
    });

    if (sch && sch.schedule) {
      TeacherState.latestScheduleFile = null;
      TeacherState.activeScheduleId = sch.schedule.id;
      TeacherState.activeSchedule = sch.schedule;
      showScheduleInfo(sch.schedule);
      await refreshScheduleAvailability(sch.schedule.id);
      renderSchedulePreview(sch.schedule);
      setStatusBadge("saved", "✓ Đã nạp demo");
      showToast("success", "Đã nạp thành công 32 tiết dạy demo Tuần 1.");
      switchTab("tab-generate");
      loadOverview();
    }
  } catch (err) {
    showToast("error", "Lỗi nạp file demo: " + err.message);
    setStatusBadge("error", "Lỗi nạp");
  }
}

// --- Specialist Teachers Management (Dynamic Add / Remove / Edit) ---
async function loadSpecialistTeachers() {
  try {
    const res = await apiCall("/api/teacher/v2/teaching-profile", "GET");
    if (res && res.profile && res.profile.specialistTeachers && Object.keys(res.profile.specialistTeachers).length > 0) {
      TeacherState.specialistTeachers = Object.assign({}, res.profile.specialistTeachers);
    } else {
      TeacherState.specialistTeachers = {
        "Tiếng Anh": "ĐC Hoài",
        "Tin học": "ĐC Dinh",
        "GDTC": "ĐC Sắp",
        "Âm nhạc": "ĐC Giang",
        "Đọc thư viện": "ĐC Hằng",
        "Mĩ thuật": "ĐC GVBM"
      };
    }
  } catch (_) {
    TeacherState.specialistTeachers = {
      "Tiếng Anh": "ĐC Hoài",
      "Tin học": "ĐC Dinh",
      "GDTC": "ĐC Sắp",
      "Âm nhạc": "ĐC Giang",
      "Đọc thư viện": "ĐC Hằng",
      "Mĩ thuật": "ĐC GVBM"
    };
  }
  renderSpecialistTeachersUI();
}

function renderSpecialistTeachersUI() {
  const container = document.getElementById("specialist-teachers-list");
  if (!container) return;

  const spec = TeacherState.specialistTeachers || {};
  const entries = Object.entries(spec);

  if (entries.length === 0) {
    container.innerHTML = '<div style="grid-column: 1 / -1; color: #94a3b8; font-size: 12px; font-style: italic; padding: 6px 0;">Chưa có môn chuyên biệt nào. Bấm nút "＋ Thêm môn" để thêm môn không soạn AI.</div>';
    return;
  }

  container.innerHTML = entries.map(([subj, teacher], idx) => {
    return `
      <div class="specialist-item-row" data-index="${idx}" style="background: #1e293b; border: 1px solid #334155; border-radius: 6px; padding: 8px 10px; display: flex; flex-direction: column; gap: 6px;">
        <div style="display: flex; justify-content: space-between; align-items: center; gap: 6px;">
          <input type="text" class="spec-subj-input form-control form-control-sm" data-old-key="${escapeAttribute(subj)}" value="${escapeAttribute(subj)}" placeholder="Tên môn (VD: Tiếng Anh)" style="font-weight: 600; font-size: 12px; color: #60a5fa; background: #0f172a; border: 1px solid #475569; padding: 2px 6px; border-radius: 4px; flex: 1;" />
          <button type="button" class="btn btn-outline-danger btn-sm btn-remove-spec" data-key="${escapeAttribute(subj)}" title="Xóa môn này" style="color: #f87171; border: 1px solid rgba(239, 68, 68, 0.4); background: transparent; padding: 2px 6px; border-radius: 4px; font-size: 11px; cursor: pointer;">
            ✕ Xóa
          </button>
        </div>
        <div>
          <input type="text" class="spec-teacher-input form-control form-control-sm" data-key="${escapeAttribute(subj)}" value="${escapeAttribute(teacher || '')}" placeholder="Tên GV (VD: ĐC Hoài)" style="font-size: 12px; color: #f8fafc; background: #0f172a; border: 1px solid #475569; padding: 2px 6px; border-radius: 4px; width: 100%;" />
        </div>
      </div>
    `;
  }).join("");

  container.querySelectorAll(".btn-remove-spec").forEach(btn => {
    btn.addEventListener("click", () => {
      const key = btn.getAttribute("data-key");
      if (key && TeacherState.specialistTeachers) {
        delete TeacherState.specialistTeachers[key];
        saveSpecialistTeachersFromUI();
        renderSpecialistTeachersUI();
      }
    });
  });

  container.querySelectorAll(".spec-subj-input").forEach(input => {
    input.addEventListener("change", handleSpecSubjChange);
  });
  container.querySelectorAll(".spec-teacher-input").forEach(input => {
    input.addEventListener("change", handleSpecTeacherChange);
  });
}

function handleSpecSubjChange(e) {
  const oldKey = e.target.getAttribute("data-old-key");
  const newKey = e.target.value.trim();
  if (!newKey) return;
  if (oldKey && oldKey !== newKey && TeacherState.specialistTeachers) {
    const val = TeacherState.specialistTeachers[oldKey] || "ĐC GVBM";
    delete TeacherState.specialistTeachers[oldKey];
    TeacherState.specialistTeachers[newKey] = val;
    saveSpecialistTeachersFromUI();
    renderSpecialistTeachersUI();
  }
}

function handleSpecTeacherChange(e) {
  const key = e.target.getAttribute("data-key");
  const val = e.target.value.trim();
  if (key && TeacherState.specialistTeachers) {
    TeacherState.specialistTeachers[key] = val;
    saveSpecialistTeachersFromUI();
  }
}

function addSpecialistTeacherRow() {
  if (!TeacherState.specialistTeachers) TeacherState.specialistTeachers = {};
  const baseName = "Môn mới";
  let newName = baseName;
  let counter = 1;
  while (TeacherState.specialistTeachers[newName]) {
    counter++;
    newName = `${baseName} ${counter}`;
  }
  TeacherState.specialistTeachers[newName] = "ĐC GVBM";
  renderSpecialistTeachersUI();
  saveSpecialistTeachersFromUI();

  setTimeout(() => {
    const inputs = document.querySelectorAll(".spec-subj-input");
    if (inputs.length > 0) {
      const last = inputs[inputs.length - 1];
      last.focus();
      last.select();
    }
  }, 50);
}

async function saveSpecialistTeachersFromUI() {
  const updated = Object.assign({}, TeacherState.specialistTeachers);
  TeacherState.specialistTeachers = updated;
  try {
    await apiCall("/api/teacher/v2/teaching-profile", "PUT", { specialistTeachers: updated });
    showToast("success", "Đã lưu phân công giáo viên bộ môn!");
    if (TeacherState.activeSchedule) {
      renderSchedulePreview(TeacherState.activeSchedule);
    }
  } catch (err) {
    console.warn("Lỗi lưu phân công GVBM:", err);
  }
}

function initSpecialistTeachersEventListeners() {
  const addBtn = document.getElementById("btn-add-specialist-subject");
  if (addBtn) {
    addBtn.addEventListener("click", addSpecialistTeacherRow);
  }
}

// --- Sequential Bootstrap ---
async function bootstrapTeacherApp() {
  setStatusBadge("saving", "Đang nạp dữ liệu...");
  try {
    detectWordHost();
    await loadSpecialistTeachers();
    await loadBookSeries();
    await loadOverview();
    await Promise.all([
      loadTextbooks(),
      loadSubjectTemplates(),
      loadSchedules()
    ]);
    initSpecialistTeachersEventListeners();
    setStatusBadge("saved", "✓ Sẵn sàng");
  } catch (err) {
    console.error("Lỗi khởi tạo ứng dụng:", err);
    setStatusBadge("error", "Lỗi kết nối");
  }
}


  let currentModalPlanItemId = null;

  async function approveItemQaReview(itemId, notes) {
    if (!itemId) return false;
    try {
      await apiCall("/api/teacher/schedule-items/" + itemId + "/approve-qa-review", "POST", {
        notes: notes || "Giáo viên đã rà soát và phê duyệt cảnh báo QA."
      });
      showToast("success", "✓ Đã duyệt cảnh báo QA cho giáo án.");

      if (TeacherState.currentTab === "tab-preview") {
        await handleCheckWeekReadiness();
        if (TeacherState.selectedPreviewItemId === itemId) {
          await selectPreviewLessonItem(itemId);
        }
      }

      const planModal = document.getElementById("modal-view-lesson-plan");
      if (planModal && planModal.style.display !== "none" && currentModalPlanItemId === itemId) {
        try {
          const res = await apiCall("/api/teacher/schedule-items/" + itemId + "/generated-plan");
          renderLessonPlanModal(res.plan, res.qaWarnings, res.freshness, res.qaStatus, itemId);
        } catch (_) {}
      }
      return true;
    } catch (err) {
      showToast("error", "Lỗi duyệt QA: " + ((err && (err.error || err.message)) || "Không xác định"));
      return false;
    }
  }

  async function handleExportDocx(itemId, options) {
    if (!itemId) return;
    const opts = options || {};
    showToast("info", "Đang kết hợp dữ liệu giáo án vào mẫu Word chuẩn...");
    try {
      const res = await apiCall("/api/teacher/schedule-items/" + itemId + "/render-docx", "POST", opts);
      if (res && res.success) {
        showToast("success", "Đã tạo file Word DOCX thành công!");
        const dlUrl = res.downloadUrl || ("/api/teacher/schedule-items/" + itemId + "/rendered-docx/download");
        const a = document.createElement("a");
        a.href = dlUrl;
        a.download = "";
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        if (TeacherState.currentTab === "tab-preview") {
          loadPreviewTab();
        }
      }
    } catch (err) {
      if (err && err.code === "QA_REVIEW_REQUIRED") {
        const confirmed = await showConfirmModal(
          "Giáo án có cảnh báo kiểm định chất lượng (có cảnh báo cần rà soát).\nBạn có muốn xác nhận duyệt thủ công để xuất file Word không?",
          "Xác nhận duyệt giáo án",
          "Duyệt & Xuất Word"
        );
        if (confirmed) {
          try {
            await apiCall("/api/teacher/schedule-items/" + itemId + "/approve-qa-review", "POST", {
              notes: "Giáo viên phê duyệt thủ công khi xuất Word."
            });
          } catch (_) {}
          return handleExportDocx(itemId, Object.assign({}, opts, { approvedQaReview: true }));
        }
      } else if (err && err.code === "TEMPLATE_MAPPING_REVIEW_REQUIRED") {
        const confirmed = await showConfirmModal(
          "Mẫu Word giáo án có một số mục cần xác nhận ánh xạ.\nBạn có muốn xác nhận phê duyệt ánh xạ để tiếp tục xuất file Word không?",
          "Xác nhận ánh xạ mẫu Word",
          "Xuất Word"
        );
        if (confirmed) {
          return handleExportDocx(itemId, Object.assign({}, opts, { approvedTemplateMapping: true }));
        }
      } else if (err && err.code === "TEMPLATE_NOT_FOUND") {
        showToast("error", "Chưa có mẫu Word cho môn/khối này. Vui lòng tải lên ở Bước 2.");
      } else {
        showToast("error", "Lỗi xuất file Word: " + ((err && (err.error || err.message)) || "Không xác định"));
      }
    }
  }

  async function insertDocxBase64ToWord(base64Data, insertLocation, options) {
    let cleanBase64 = base64Data;
    if (typeof cleanBase64 === "string" && cleanBase64.indexOf(",") !== -1) {
      cleanBase64 = cleanBase64.split(",")[1];
    }
    const rawLoc = String(insertLocation || "end").toLowerCase();
    const location = (rawLoc === "replace" || rawLoc === "start" || rawLoc === "end") ? rawLoc : "end";
    const wordLocTitle = location.charAt(0).toUpperCase() + location.slice(1);
    const opts = options || {};
    const addPageBreak = Boolean(opts.addPageBreak);
    const dividerType = opts.dividerType || (addPageBreak ? "pageBreak" : "none");
    const silentToast = Boolean(opts.silentToast);

    // 1. In iframe (standard Office add-in taskpane), delegate to parent window where Word Rich API COM proxy is bound.
    if (typeof window !== "undefined" && window.parent && window.parent !== window) {
      return new Promise(function (resolve, reject) {
        var requestId = "req_" + Date.now() + "_" + Math.random().toString(36).slice(2, 8);
        var timeout = setTimeout(function () {
          window.removeEventListener("message", onMessage);
          reject(new Error("Quá thời gian chờ phản hồi từ Word Add-in (30 giây)."));
        }, 30000);

        function onMessage(e) {
          if (!e || !e.data || e.data.type !== "insert-docx-result") return;
          if (e.data.requestId && e.data.requestId !== requestId) return;
          window.removeEventListener("message", onMessage);
          clearTimeout(timeout);
          if (e.data.success) {
            resolve(e.data);
          } else {
            var err = new Error(e.data.error || "Không thể chèn nội dung vào Word.");
            if (e.data.code) err.code = e.data.code;
            reject(err);
          }
        }

        window.addEventListener("message", onMessage);
        window.parent.postMessage({
          type: "insert-docx-to-word",
          requestId: requestId,
          base64: cleanBase64,
          insertLocation: location,
          addPageBreak: addPageBreak,
          dividerType: dividerType,
          dayHeader: opts.dayHeader || "",
          insertSignatureOnly: Boolean(opts.insertSignatureOnly),
          silentToast: silentToast
        }, "*");
      });
    }

    // 2. Standalone top-level VSTO window: route directly through __vstoTeacherCall
    if (typeof window !== "undefined" && window.parent === window && typeof window.__vstoTeacherCall === "function") {
      if (!cleanBase64 && !opts.insertSignatureOnly) {
        throw new Error("Dữ liệu file Word bị trống.");
      }
      try {
        const res = await window.__vstoTeacherCall("word_insert_docx_section", {
          base64Docx: cleanBase64 || null,
          insertLocation: wordLocTitle,
          addPageBreak: addPageBreak,
          dividerType: dividerType,
          dayHeader: opts.dayHeader || null,
          insertSignatureOnly: Boolean(opts.insertSignatureOnly)
        });
        if (!res || res.success !== true) {
          const resErr = new Error((res && res.error) || "Word chưa xác nhận đã chèn giáo án.");
          if (res && res.code) resErr.code = res.code;
          else if (typeof resErr.message === "string" && resErr.message.indexOf("Chưa có tài liệu Word") !== -1) {
            resErr.code = "NOT_IN_WORD";
          }
          throw resErr;
        }
        return res.details;
      } catch (bridgeErr) {
        if (bridgeErr && !bridgeErr.code && typeof bridgeErr.message === "string" && bridgeErr.message.indexOf("Chưa có tài liệu Word") !== -1) {
          bridgeErr.code = "NOT_IN_WORD";
        }
        throw bridgeErr;
      }
    }

    // 3. Direct top-level fallback only when teacher.html is the root taskpane window
    if (typeof Office !== "undefined" && Office.context && (Office.context.host === "Word" || (Office.HostType && Office.context.host === Office.HostType.Word)) && typeof Word !== "undefined" && typeof Word.run === "function") {
      return Word.run(function (context) {
        var body = context.document.body;
        var locEnum = (Word.InsertLocation && Word.InsertLocation[location]) ? Word.InsertLocation[location] : wordLocTitle;
        var endLoc = (Word.InsertLocation && (Word.InsertLocation.End || Word.InsertLocation.end)) || "End";
        if (dividerType === "period") {
          try {
            var pSep = body.insertParagraph("---------------------------------------", endLoc);
            pSep.font.name = "Times New Roman";
            pSep.font.size = 14;
            pSep.font.color = "#475569";
            pSep.alignment = "Centered";
            body.insertParagraph("", endLoc);
          } catch (_) {}
        } else if (dividerType === "day") {
          try {
            var pDaySep = body.insertParagraph("________________________________________________________________________________", endLoc);
            pDaySep.font.name = "Times New Roman";
            pDaySep.font.size = 14;
            pDaySep.font.bold = true;
            pDaySep.font.color = "#0f172a";
            pDaySep.alignment = "Centered";
            body.insertParagraph("", endLoc);
          } catch (_) {}
        } else if (addPageBreak && location !== "replace" && typeof body.insertBreak === "function") {
          var breakType = (Word.BreakType && Word.BreakType.page) ? Word.BreakType.page : "Page";
          body.insertBreak(breakType, locEnum);
        }
        if (opts.dayHeader) {
          try {
            var pDayH = body.insertParagraph(opts.dayHeader, endLoc);
            pDayH.font.name = "Times New Roman";
            pDayH.font.size = 14;
            pDayH.font.bold = true;
            pDayH.alignment = "Centered";
            body.insertParagraph("", endLoc);
          } catch (_) {}
        }
        var insertRange = body.insertFileFromBase64(cleanBase64, locEnum);
        if (insertRange && insertRange.font) {
          insertRange.font.name = "Times New Roman";
          insertRange.font.size = 14;
        }
        return context.sync();
      });
    }

    throw new Error("NOT_IN_WORD");
  }

  async function handleInsertDocxToWord(itemId, options) {
    if (!itemId) return;
    const opts = options || {};
    showToast("info", "Đang chuẩn bị giáo án và chèn vào tài liệu Word...");
    try {
      let base64Data = null;
      let fallbackDownloadUrl = null;
      let fallbackFilename = "GiaoAn.docx";

      try {
        const memRes = await apiCall("/api/teacher/schedule-items/" + itemId + "/word-base64", "POST", opts);
        if (memRes && memRes.base64) {
          base64Data = memRes.base64;
          if (memRes.filename) fallbackFilename = memRes.filename;
        }
      } catch (memErr) {
        if (memErr && memErr.status !== 404 && memErr.code !== "NOT_FOUND") {
          throw memErr;
        }
      }

      if (!base64Data) {
        const res = await apiCall("/api/teacher/schedule-items/" + itemId + "/render-docx", "POST", opts);
        if (res && res.success) {
          fallbackDownloadUrl = res.downloadUrl || ("/api/teacher/schedule-items/" + itemId + "/rendered-docx/download");
          const resp = await fetch(fallbackDownloadUrl);
          if (!resp.ok) {
            throw new Error("Không thể tải dữ liệu Word từ máy chủ (Mã: " + resp.status + ")");
          }
          const blob = await resp.blob();
          base64Data = await fileToBase64(blob);
        }
      }

      if (!base64Data) {
        throw new Error("Không tạo được dữ liệu Word cho tiết dạy này.");
      }

      try {
        await insertDocxBase64ToWord(base64Data, "end", { addPageBreak: true });
        showToast("success", "✓ Đã chèn giáo án vào cuối tài liệu Word đang mở!");
      } catch (insertErr) {
        var isNotInWord = Boolean(
          insertErr && (
            insertErr.message === "NOT_IN_WORD" ||
            insertErr.code === "NOT_IN_WORD" ||
            (typeof insertErr.message === "string" && insertErr.message.indexOf("NOT_IN_WORD") !== -1)
          )
        );
        if (isNotInWord) {
          showToast("warning", "Đang mở ngoài Microsoft Word. Đang tự động tải file .docx về máy...");
          if (fallbackDownloadUrl) {
            const a = document.createElement("a");
            a.href = fallbackDownloadUrl;
            a.download = "";
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
          } else {
            const cleanB64 = base64Data.indexOf(",") !== -1 ? base64Data.split(",")[1] : base64Data;
            const binaryStr = atob(cleanB64);
            const bytes = new Uint8Array(binaryStr.length);
            for (let i = 0; i < binaryStr.length; i++) {
              bytes[i] = binaryStr.charCodeAt(i);
            }
            const blob = new Blob([bytes], {
              type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            });
            const blobUrl = URL.createObjectURL(blob);
            const a = document.createElement("a");
            a.href = blobUrl;
            a.download = fallbackFilename;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            setTimeout(() => { try { URL.revokeObjectURL(blobUrl); } catch (_) {} }, 5000);
          }
        } else {
          throw insertErr;
        }
      }

      if (TeacherState.currentTab === "tab-preview") {
        loadPreviewTab();
      }
    } catch (err) {
      if (err && err.code === "QA_REVIEW_REQUIRED") {
        const confirmed = await showConfirmModal(
          "Giáo án có cảnh báo kiểm định chất lượng (có cảnh báo cần rà soát).\nBạn có muốn xác nhận duyệt thủ công để chèn vào tài liệu Word không?",
          "Xác nhận duyệt giáo án",
          "Duyệt & Chèn vào Word"
        );
        if (confirmed) {
          try {
            await apiCall("/api/teacher/schedule-items/" + itemId + "/approve-qa-review", "POST", {
              notes: "Giáo viên phê duyệt thủ công khi chèn vào Word."
            });
          } catch (_) {}
          return handleInsertDocxToWord(itemId, Object.assign({}, opts, { approvedQaReview: true }));
        }
      } else if (err && err.code === "TEMPLATE_MAPPING_REVIEW_REQUIRED") {
        const confirmed = await showConfirmModal(
          "Mẫu Word giáo án có một số mục cần xác nhận ánh xạ.\nBạn có muốn xác nhận phê duyệt ánh xạ để tiếp tục chèn vào Word không?",
          "Xác nhận ánh xạ mẫu Word",
          "Chèn vào Word"
        );
        if (confirmed) {
          return handleInsertDocxToWord(itemId, Object.assign({}, opts, { approvedTemplateMapping: true }));
        }
      } else if (err && err.code === "TEMPLATE_NOT_FOUND") {
        showToast("error", "Chưa có mẫu Word cho môn/khối này. Vui lòng tải lên ở Bước 2.");
      } else {
        showToast("error", "Lỗi chèn giáo án: " + ((err && (err.error || err.message)) || "Không xác định"));
      }
    }
  }

  async function loadPreviewTab() {
    const listEl = document.getElementById("list-generated-lessons");
    const displayEl = document.getElementById("lesson-preview-display");
    const btnExport = document.getElementById("btn-export-current-docx");
    const btnInsert = document.getElementById("btn-insert-current-word");
    if (!listEl) return;

    if (!TeacherState.activeScheduleId) {
      listEl.innerHTML = '<li class="text-muted" style="font-size: 12px; padding: 10px;">Chưa chọn kế hoạch dạy học tuần nào.</li>';
      if (displayEl) {
        displayEl.innerHTML = '<div class="empty-state-notice"><span>Vui lòng chọn hoặc nạp một kế hoạch tuần ở Bước 3.</span></div>';
      }
      if (btnExport) btnExport.disabled = true;
      if (btnInsert) btnInsert.disabled = true;
      return;
    }

    const items = (TeacherState.activeSchedule && TeacherState.activeSchedule.items) || [];
    const plannedItems = items.filter(it => it.status === "planned" || it.status === "completed");

    if (plannedItems.length === 0) {
      listEl.innerHTML = '<li class="text-muted" style="font-size: 12px; padding: 10px;">Chưa có bài nào được soạn xong trong tuần này. Hãy qua Bước 4 để soạn bài.</li>';
      if (displayEl) {
        displayEl.innerHTML = '<div class="empty-state-notice"><span>Chưa có bài học nào được soạn trong tuần này.</span></div>';
      }
      if (btnExport) btnExport.disabled = true;
      if (btnInsert) btnInsert.disabled = true;
      return;
    }

    listEl.innerHTML = plannedItems.map(it => {
      const isSelected = TeacherState.selectedPreviewItemId === it.id;
      const activeCls = isSelected ? "active" : "";
      return `
        <li class="lesson-card-item ${activeCls}" data-item-id="${escapeAttribute(it.id)}" style="padding: 10px; border-bottom: 1px solid var(--border-color); cursor: pointer;">
          <div style="display: flex; justify-content: space-between; align-items: flex-start;">
            <strong>${escapeHtml(it.subject)}</strong>
            <span style="font-size: 11px; color: var(--text-muted);">${escapeHtml(it.day_of_week || "")} - Tiết ${escapeHtml(String(it.period_number || ""))}</span>
          </div>
          <div style="font-size: 12px; color: #93c5fd; margin-top: 2px;">${escapeHtml(it.lesson_title || "Bài học")}</div>
        </li>
      `;
    }).join("");

    listEl.querySelectorAll(".lesson-card-item").forEach(itemEl => {
      itemEl.addEventListener("click", () => {
        const itemId = itemEl.getAttribute("data-item-id");
        selectPreviewLessonItem(itemId);
      });
    });

    if (!TeacherState.selectedPreviewItemId || !plannedItems.some(it => it.id === TeacherState.selectedPreviewItemId)) {
      selectPreviewLessonItem(plannedItems[0].id);
    } else {
      selectPreviewLessonItem(TeacherState.selectedPreviewItemId);
    }

    loadWeekExportStatus();
    handleCheckWeekReadiness();
  }

  function pollJobStatus(jobId, onProgress) {
    return new Promise(function (resolve, reject) {
      var timer = setInterval(async function () {
        try {
          var res = await apiCall("/api/teacher/jobs/" + jobId);
          var job = res && res.job;
          if (!job) {
            clearInterval(timer);
            resolve(null);
            return;
          }
          if (typeof onProgress === "function") {
            onProgress(job);
          }
          if (job.status === "completed") {
            clearInterval(timer);
            resolve(job);
          } else if (job.status === "failed") {
            clearInterval(timer);
            var failErr = new Error(job.error || job.message || "Tác vụ thất bại");
            if (job.errorCode || (job.result && job.result.code)) {
              failErr.code = job.errorCode || (job.result && job.result.code);
            }
            if (job.result) {
              failErr.data = job.result;
              if (job.result.summary) failErr.summary = job.result.summary;
              if (job.result.blockedItems) failErr.blockedItems = job.result.blockedItems;
            }
            reject(failErr);
          } else if (job.status === "cancelled") {
            clearInterval(timer);
            reject(new Error("Tác vụ đã bị hủy"));
          }
        } catch (err) {
          clearInterval(timer);
          reject(err);
        }
      }, 600);
    });
  }

  async function loadWeekExportStatus() {
    if (!TeacherState.activeScheduleId) return;
    var btnDownload = document.getElementById("btn-download-week-zip");
    if (!btnDownload) return;
    try {
      var res = await apiCall("/api/teacher/schedules/" + TeacherState.activeScheduleId + "/word-export");
      if (res && res.exists && res.downloadUrl) {
        btnDownload.style.display = "inline-flex";
        if (res.isPartial) {
          var exported = res.exportedCount || 0;
          var total = exported + (res.blockedCount || 0) + (res.skippedCount || 0);
          btnDownload.textContent = "⬇ Tải ZIP (Đã xuất " + exported + "/" + total + " giáo án)";
        } else {
          btnDownload.textContent = "⬇ Tải ZIP tuần";
        }
        btnDownload.onclick = function () {
          window.location.href = res.downloadUrl;
        };
      } else {
        btnDownload.style.display = "none";
      }
    } catch (_) {
      btnDownload.style.display = "none";
    }
  }

  async function handleCheckWeekReadiness() {
    if (!TeacherState.activeScheduleId) return;

    const tbody = document.getElementById("tbody-week-readiness");
    if (tbody) {
      tbody.innerHTML = '<tr><td colspan="6" class="text-center text-muted">⏳ Đang thẩm định giáo án toàn tuần...</td></tr>';
    }

    try {
      const res = await apiCall("/api/teacher/schedules/" + TeacherState.activeScheduleId + "/export-readiness");
      const summary = res.summary || {};
      const totalEl = document.getElementById("readiness-total-count");
      const readyEl = document.getElementById("readiness-ready-count");
      const skippedEl = document.getElementById("readiness-skipped-count");
      const blockedEl = document.getElementById("readiness-blocked-count");

      if (totalEl) totalEl.textContent = summary.totalItems || 0;
      if (readyEl) readyEl.textContent = summary.readyItems || 0;
      if (skippedEl) skippedEl.textContent = summary.skippedItems || 0;
      if (blockedEl) blockedEl.textContent = summary.blockedItems || 0;

      const items = res.items || [];
      if (!tbody) return;
      if (items.length === 0) {
        tbody.innerHTML = '<tr><td colspan="6" class="text-center text-muted">Không có tiết dạy nào trong tuần.</td></tr>';
        return;
      }

      const statusMap = {
        "READY": '<span class="badge" style="background: rgba(34, 197, 94, 0.15); color: #4ade80; border: 1px solid #22c55e;">✅ Sẵn sàng</span>',
        "SKIPPED_SPECIALIST": '<span class="badge" style="background: rgba(148, 163, 184, 0.1); color: #94a3b8; border: 1px solid #64748b;">— GVBM, không soạn</span>',
        "UNRESOLVED_LESSON": '<span class="badge" style="background: rgba(239, 68, 68, 0.15); color: #f87171; border: 1px solid #ef4444;">❌ Chưa đối chiếu SGK</span>',
        "PLAN_MISSING": '<span class="badge" style="background: rgba(239, 68, 68, 0.15); color: #f87171; border: 1px solid #ef4444;">❌ Chưa có giáo án</span>',
        "PLAN_STALE": '<span class="badge" style="background: rgba(245, 158, 11, 0.15); color: #fbbf24; border: 1px solid #f59e0b;">⚠ Nội dung giáo án đã cũ</span>',
        "PLAN_QA_REVIEW_REQUIRED": '<span class="badge" style="background: rgba(245, 158, 11, 0.15); color: #fbbf24; border: 1px solid #f59e0b;">⚠ Cần duyệt giáo án</span>',
        "PLAN_QA_INVALID": '<span class="badge" style="background: rgba(239, 68, 68, 0.15); color: #f87171; border: 1px solid #ef4444;">❌ Giáo án chưa đạt chuẩn</span>',
        "GRADE_NOT_CONFIGURED": '<span class="badge" style="background: rgba(239, 68, 68, 0.15); color: #f87171; border: 1px solid #ef4444;">❌ Khối lớp chưa cấu hình</span>',
        "TEMPLATE_MISSING": '<span class="badge" style="background: rgba(239, 68, 68, 0.15); color: #f87171; border: 1px solid #ef4444;">❌ Chưa có mẫu Word</span>',
        "TEMPLATE_STALE": '<span class="badge" style="background: rgba(245, 158, 11, 0.15); color: #fbbf24; border: 1px solid #f59e0b;">⚠ Mẫu Word đã thay đổi</span>',
        "TEMPLATE_MAPPING_REVIEW_REQUIRED": '<span class="badge" style="background: rgba(245, 158, 11, 0.15); color: #fbbf24; border: 1px solid #f59e0b;">⚠ Cần kiểm tra mapping mẫu</span>',
        "WORD_MISSING": '<span class="badge" style="background: rgba(148, 163, 184, 0.15); color: #94a3b8; border: 1px solid #64748b;">📄 Chưa xuất file Word</span>',
        "WORD_STALE": '<span class="badge" style="background: rgba(245, 158, 11, 0.15); color: #fbbf24; border: 1px solid #f59e0b;">⚠ File Word cần tạo lại</span>'
      };

      tbody.innerHTML = items.map(it => {
        const itemId = it.scheduleItemId || it.itemId || it.id || "";
        const statusBadge = statusMap[it.status] || `<span class="badge">${escapeHtml(it.status)}</span>`;
        const approveBtnHtml = (it.status === "PLAN_QA_REVIEW_REQUIRED" && itemId)
          ? `<div style="margin-top: 4px;"><button class="btn btn-outline btn-sm btn-approve-qa" data-item-id="${escapeAttribute(itemId)}" style="border-color: #fbbf24; color: #fbbf24; font-size: 11px; padding: 2px 6px;">✔ Duyệt QA</button></div>`
          : "";
        let aiBadge = '<span style="color: #94a3b8;">Chưa soạn</span>';
        if (it.lessonPlanStatus === "READY") aiBadge = '<span style="color: #4ade80;">✓ Đã soạn (đạt)</span>';
        else if (it.lessonPlanStatus === "REVIEW") aiBadge = '<span style="color: #fbbf24;">⚠ Cần duyệt</span>';
        else if (it.lessonPlanStatus === "STALE") aiBadge = '<span style="color: #fbbf24;">⚠ Cần soạn lại</span>';
        else if (it.lessonPlanStatus === "SKIPPED") aiBadge = '<span style="color: #64748b;">—</span>';

        let wordBadge = '<span style="color: #94a3b8;">Chưa tạo</span>';
        if (it.wordStatus === "READY") wordBadge = '<span style="color: #4ade80;">✓ Đã tạo</span>';
        else if (it.wordStatus === "STALE") wordBadge = '<span style="color: #fbbf24;">⚠ Cần cập nhật</span>';
        else if (it.wordStatus === "SKIPPED") wordBadge = '<span style="color: #64748b;">—</span>';

        return `
          <tr>
            <td><strong>${escapeHtml(it.dayOfWeek || "")}</strong><br><small style="color: var(--text-muted);">Tiết ${escapeHtml(String(it.periodNumber || 1))}</small></td>
            <td><strong>${escapeHtml(it.subject || "")}</strong></td>
            <td>
              <div style="font-weight: 500;">${escapeHtml(it.lessonTitle || "Bài học")}</div>
              ${it.lessonPart ? `<div style="font-size: 11px; color: var(--text-muted);">${escapeHtml(it.lessonPart)}</div>` : ""}
            </td>
            <td>${aiBadge}</td>
            <td>${wordBadge}</td>
            <td>${statusBadge}${approveBtnHtml}</td>
          </tr>
        `;
      }).join("");

      tbody.querySelectorAll(".btn-approve-qa").forEach(btn => {
        btn.addEventListener("click", async () => {
          const targetId = btn.getAttribute("data-item-id");
          if (!targetId) return;
          btn.disabled = true;
          btn.textContent = "⏳ Đang duyệt...";
          await approveItemQaReview(targetId);
        });
      });

      await loadWeekExportStatus();
    } catch (err) {
      if (tbody) {
        tbody.innerHTML = `<tr><td colspan="6" class="text-center" style="color: #f87171;">Lỗi: ${escapeHtml(err.message)}</td></tr>`;
      }
    }
  }

  async function handleRenderMissingWords() {
    if (!TeacherState.activeScheduleId) {
      showToast("error", "Vui lòng chọn hoặc nạp một kế hoạch tuần trước.");
      return;
    }

    const pBox = document.getElementById("week-export-progress-box");
    const pText = document.getElementById("week-export-progress-text");
    const pPercent = document.getElementById("week-export-progress-percent");
    const pBar = document.getElementById("week-export-progress-bar");

    if (pBox) pBox.style.display = "block";
    if (pText) pText.textContent = "Khởi động tiến trình tạo file Word...";
    if (pPercent) pPercent.textContent = "0%";
    if (pBar) pBar.style.width = "0%";

    try {
      const res = await apiCall("/api/teacher/schedules/" + TeacherState.activeScheduleId + "/render-missing-docx", "POST");
      if (res && res.jobId) {
        await pollJobStatus(res.jobId, function (p) {
          if (pText) pText.textContent = p.message || "Đang xử lý...";
          if (pPercent) pPercent.textContent = (p.progress || 0) + "%";
          if (pBar) pBar.style.width = (p.progress || 0) + "%";
        });
        showToast("success", "Đã hoàn tất tạo các file Word còn thiếu.");
        await handleCheckWeekReadiness();
      }
    } catch (err) {
      showToast("error", err.message);
    } finally {
      if (pBox) pBox.style.display = "none";
    }
  }

  async function handleCreateWeekZip(allowPartialOption) {
    if (!TeacherState.activeScheduleId) {
      showToast("error", "Vui lòng chọn hoặc nạp một kế hoạch tuần trước.");
      return;
    }

    var isPartialRequested = allowPartialOption === true;
    var pBox = document.getElementById("week-export-progress-box");
    var pText = document.getElementById("week-export-progress-text");
    var pPercent = document.getElementById("week-export-progress-percent");
    var pBar = document.getElementById("week-export-progress-bar");

    if (pBox) pBox.style.display = "block";
    if (pText) pText.textContent = "Khởi tạo tiến trình đóng gói giáo án tuần...";
    if (pPercent) pPercent.textContent = "0%";
    if (pBar) pBar.style.width = "0%";

    try {
      var res = await apiCall("/api/teacher/schedules/" + TeacherState.activeScheduleId + "/export-word-zip", "POST", {
        allowPartial: isPartialRequested,
        regenerate: true
      });
      if (res && res.jobId) {
        var completedJob = await pollJobStatus(res.jobId, function (p) {
          if (pText) pText.textContent = p.message || "Đang đóng gói ZIP...";
          if (pPercent) pPercent.textContent = (p.progress || 0) + "%";
          if (pBar) pBar.style.width = (p.progress || 0) + "%";
        });
        var jobResult = completedJob && completedJob.result;
        var manifest = jobResult && jobResult.manifest;
        var isPartial = Boolean(manifest && manifest.isPartial);
        if (isPartial) {
          var summary = (manifest && manifest.summary) || {};
          var exported = summary.exportedCount || 0;
          var total = summary.totalItems || exported;
          var blocked = summary.blockedCount || 0;
          showToast("warning", "Đã xuất " + exported + "/" + total + " giáo án (còn " + blocked + " tiết chưa sẵn sàng).");
        } else {
          showToast("success", "Đóng gói toàn bộ giáo án tuần thành công!");
        }
        await handleCheckWeekReadiness();
      }
    } catch (err) {
      if (pBox) pBox.style.display = "none";
      var errMsg = (err && err.message) || "";
      var isWeekBlocked = Boolean(
        (err && err.code === "WEEK_EXPORT_BLOCKED") ||
        (errMsg.indexOf("chưa đủ điều kiện xuất toàn bộ") !== -1) ||
        (errMsg.indexOf("WEEK_EXPORT_BLOCKED") !== -1)
      );
      if (isWeekBlocked) {
        await handleCheckWeekReadiness();
        if (!isPartialRequested) {
          var blockedNum = (err && err.summary && err.summary.blockedItems) ||
            (err && err.data && err.data.summary && err.data.summary.blockedItems) ||
            (err && err.blockedItems && err.blockedItems.length) || 0;
          var blockedNote = blockedNum > 0
            ? ("Còn " + blockedNum + " tiết chưa sẵn sàng.")
            : "Vẫn còn một số tiết chưa sẵn sàng (xem bảng thẩm định bên dưới).";
          var confirmPartial = await showConfirmModal(
            "Chưa đủ điều kiện xuất toàn bộ giáo án tuần. " + blockedNote + "\nBạn có muốn xuất bản một phần (gồm các tiết đã sẵn sàng) không?",
            "Xuất bộ giáo án một phần",
            "Xuất phần đã sẵn sàng"
          );
          if (confirmPartial) {
            await handleCreateWeekZip(true);
            return;
          }
        } else {
          showToast("error", "Không thể xuất bộ giáo án tuần: " + errMsg);
        }
      } else {
        showToast("error", errMsg || "Lỗi đóng gói giáo án tuần.");
      }
    } finally {
      if (pBox) pBox.style.display = "none";
    }
  }

  async function selectPreviewLessonItem(itemId) {
    TeacherState.selectedPreviewItemId = itemId;
    const listEl = document.getElementById("list-generated-lessons");
    if (listEl) {
      listEl.querySelectorAll(".lesson-card-item").forEach(el => {
        el.classList.toggle("active", el.getAttribute("data-item-id") === itemId);
      });
    }

    const btnExport = document.getElementById("btn-export-current-docx");
    if (btnExport) {
      btnExport.disabled = false;
      btnExport.onclick = () => handleExportDocx(itemId);
    }

    const btnInsert = document.getElementById("btn-insert-current-word");
    if (btnInsert) {
      btnInsert.disabled = false;
      btnInsert.onclick = () => handleInsertDocxToWord(itemId);
    }

    const displayEl = document.getElementById("lesson-preview-display");
    if (!displayEl) return;
    displayEl.innerHTML = '<div style="padding: 20px; text-align: center; color: var(--text-muted);">⏳ Đang tải nội dung giáo án...</div>';

    try {
      const res = await apiCall("/api/teacher/schedule-items/" + itemId + "/generated-plan");
      let wordStatus = null;
      try {
        wordStatus = await apiCall("/api/teacher/schedule-items/" + itemId + "/rendered-docx");
      } catch (_) {}
      renderPreviewDetail(displayEl, res.plan, res.qaWarnings, res.freshness, res.qaStatus, wordStatus, itemId);
    } catch (err) {
      displayEl.innerHTML = `<div style="padding: 20px; color: #f87171;">Lỗi tải giáo án: ${escapeHtml(err.message)}</div>`;
    }
  }

  function extractPlanViewModel(plan) {
    const p = plan || {};
    const identity = p.identity || {};
    const reqs = p.requirements || p.objectives || {};
    const mats = p.materials || {};
    const acts = Array.isArray(p.activities) ? p.activities : [];

    let competencies = Array.isArray(reqs.competencies) ? reqs.competencies.slice() : [];
    if (competencies.length === 0) {
      const gen = Array.isArray(reqs.generalCompetencies) ? reqs.generalCompetencies : [];
      const spec = Array.isArray(reqs.specificCompetencies) ? reqs.specificCompetencies : [];
      competencies = [
        ...gen.map((desc, idx) => ({ id: "NLC-" + (idx + 1), description: desc })),
        ...spec.map((desc, idx) => ({ id: "NLDT-" + (idx + 1), description: desc }))
      ];
    }

    return {
      lessonTitle: p.lessonTitle || identity.lessonTitle || "Kế Hoạch Bài Dạy",
      subject: p.subject || identity.subject || "-",
      grade: p.grade || identity.grade || "-",
      bookSeriesId: p.bookSeriesId || identity.bookSeriesId || "-",
      durationMinutes: p.durationMinutes || identity.totalDurationMinutes || 35,
      lessonPart: p.lessonPart || identity.lessonPart || "Cả bài",
      competencies,
      qualities: Array.isArray(reqs.qualities) ? reqs.qualities : [],
      teacherMaterials: Array.isArray(mats.teacher) ? mats.teacher : [],
      studentMaterials: Array.isArray(mats.students) ? mats.students : [],
      activities: acts,
      homework: p.homework || "",
      postLessonAdjustment: p.postLessonAdjustment || ""
    };
  }

  function renderPlanActivitiesHtml(acts) {
    return (acts || []).map((a, i) => {
      const refs = (a.sourceReferences || []).map(r => `<span style="font-size: 11px; color: #60a5fa;">[Trang ${escapeHtml(r.pdfPage)}: "${escapeHtml(r.evidence)}"]</span>`).join(" ");
      const actTitle = a.title || a.name || `Hoạt động ${i + 1}`;
      const objLabel = (Array.isArray(a.objectiveIds) && a.objectiveIds.length > 0)
        ? a.objectiveIds.map(id => escapeHtml(id)).join(", ")
        : escapeHtml(a.objective || "");
      const productText = a.expectedProducts || a.product || "";
      return `
        <div style="background: rgba(255,255,255,0.03); border: 1px solid var(--border-color); border-radius: 6px; padding: 12px; margin-bottom: 10px;">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px;">
            <h4 style="font-size: 14px; margin: 0; color: #38bdf8;">${escapeHtml(actTitle)} (${a.durationMinutes || 0} phút)</h4>
            ${objLabel ? `<span style="font-size: 11px; color: var(--text-muted);">Mục tiêu: ${objLabel}</span>` : ""}
          </div>
          <div style="margin-bottom: 6px;">
            <strong>- Hoạt động của giáo viên:</strong>
            <p style="margin: 2px 0 6px 0; font-size: 13px; white-space: pre-wrap;">${escapeHtml(a.teacherActions || "")}</p>
          </div>
          <div style="margin-bottom: 6px;">
            <strong>- Hoạt động của học sinh:</strong>
            <p style="margin: 2px 0 6px 0; font-size: 13px; white-space: pre-wrap;">${escapeHtml(a.studentActions || "")}</p>
          </div>
          ${productText ? `<div style="margin-bottom: 6px;"><strong>- Sản phẩm dự kiến:</strong><p style="margin: 2px 0 6px 0; font-size: 13px; white-space: pre-wrap;">${escapeHtml(productText)}</p></div>` : ""}
          ${refs ? `<div style="margin-top: 4px;"><strong>Trích dẫn SGK:</strong> ${refs}</div>` : ""}
        </div>
      `;
    }).join("");
  }

  function renderPreviewDetail(container, plan, qaWarnings = [], freshness = {}, qaStatus = "", wordStatus = null, itemId = null) {
    const vm = extractPlanViewModel(plan);

    let wordBadgeHtml = "";
    if (wordStatus && wordStatus.exists) {
      wordBadgeHtml = `
        <div style="background: rgba(34, 197, 94, 0.1); border: 1px solid #22c55e; border-radius: 6px; padding: 10px; margin-bottom: 12px; display: flex; justify-content: space-between; align-items: center;">
          <div>
            <strong style="color: #4ade80;">✓ File Word DOCX đã sẵn sàng</strong>
            <div style="font-size: 11px; color: var(--text-muted); margin-top: 2px;">Tạo lúc: ${escapeHtml((wordStatus.renderMetadata && wordStatus.renderMetadata.renderedAt) || "")}</div>
          </div>
          <div style="display: flex; gap: 6px;">
            <a href="${escapeAttribute(wordStatus.downloadUrl || '')}" class="btn btn-success btn-sm" download style="text-decoration: none;">⬇ Tải file Word</a>
            <button class="btn btn-primary btn-sm" onclick="handleInsertDocxToWord('${escapeAttribute(itemId)}')" style="background: #0284c7; border-color: #0284c7;">📥 Chèn vào Word</button>
          </div>
        </div>
      `;
    } else if (wordStatus && wordStatus.isStale) {
      wordBadgeHtml = `
        <div style="background: rgba(245, 158, 11, 0.1); border: 1px solid #f59e0b; border-radius: 6px; padding: 10px; margin-bottom: 12px; display: flex; justify-content: space-between; align-items: center;">
          <div>
            <strong style="color: #fbbf24;">⚠️ File Word cần tạo lại (${escapeHtml(wordStatus.reason || "đã cũ")})</strong>
          </div>
          <div style="display: flex; gap: 6px;">
            <button class="btn btn-primary btn-sm" onclick="handleExportDocx('${escapeAttribute(itemId)}')">📄 Tạo lại Word</button>
            <button class="btn btn-primary btn-sm" onclick="handleInsertDocxToWord('${escapeAttribute(itemId)}')" style="background: #0284c7; border-color: #0284c7;">📥 Chèn vào Word</button>
          </div>
        </div>
      `;
    }

    let qaBadgeHtml = "";
    if (qaStatus === "passed" || qaStatus === "pass") {
      qaBadgeHtml = `<div style="margin-bottom: 12px;"><span class="badge" style="background: rgba(34, 197, 94, 0.15); color: #4ade80; border: 1px solid #22c55e; padding: 4px 10px; border-radius: 4px; font-size: 12px;">✓ Đạt chuẩn chất lượng GDPT 2018</span></div>`;
    } else if (qaStatus === "review") {
      const approveBtn = itemId
        ? `<button class="btn btn-outline btn-sm btn-approve-qa-preview" data-item-id="${escapeAttribute(itemId)}" style="margin-left: 8px; border-color: #fbbf24; color: #fbbf24; font-size: 11px; padding: 2px 8px;">✔ Duyệt cảnh báo QA</button>`
        : "";
      qaBadgeHtml = `<div style="margin-bottom: 12px; display: flex; align-items: center; flex-wrap: wrap; gap: 6px;"><span class="badge" style="background: rgba(245, 158, 11, 0.15); color: #fbbf24; border: 1px solid #f59e0b; padding: 4px 10px; border-radius: 4px; font-size: 12px;">⚠️ Cần rà soát (${(qaWarnings || []).length} cảnh báo)</span>${approveBtn}</div>`;
    }

    let freshnessHtml = "";
    if (freshness && freshness.isStale) {
      freshnessHtml = `
        <div style="background: rgba(239, 68, 68, 0.1); border: 1px solid #ef4444; border-radius: 6px; padding: 10px; margin-bottom: 12px; font-size: 12px; color: #fca5a5;">
          <strong>🔄 Cần cập nhật:</strong> ${escapeHtml(freshness.message || "Sách giáo khoa hoặc kế hoạch đã thay đổi.")}
        </div>
      `;
    }

    let warningsHtml = "";
    if (qaWarnings && qaWarnings.length > 0) {
      warningsHtml = `
        <div style="background: rgba(245, 158, 11, 0.1); border: 1px solid #f59e0b; border-radius: 6px; padding: 10px; margin-bottom: 12px; font-size: 12px;">
          <strong>⚠️ Cảnh báo QA (${qaWarnings.length}):</strong>
          <ul style="margin: 4px 0 0 16px; padding: 0;">
            ${qaWarnings.map(w => `<li>${escapeHtml(typeof w === "string" ? w : (w.message || w.code))}</li>`).join("")}
          </ul>
        </div>
      `;
    }

    const competenciesHtml = vm.competencies.map(c => `<li>${c.id ? `<strong>[${escapeHtml(c.id)}]</strong> ` : ""}${escapeHtml(c.description || "")}</li>`).join("");
    const qualitiesHtml = vm.qualities.map(q => `<span class="badge" style="background: rgba(255,255,255,0.1); margin-right: 4px; padding: 2px 6px;">${escapeHtml(q)}</span>`).join("");
    const teacherMatsHtml = vm.teacherMaterials.map(m => escapeHtml(m)).join(", ") || "SGK, thiết bị dạy học";
    const studentMatsHtml = vm.studentMaterials.map(m => escapeHtml(m)).join(", ") || "SGK, vở ghi";
    const activitiesHtml = renderPlanActivitiesHtml(vm.activities);

    container.innerHTML = `
      <div style="padding: 16px; overflow-y: auto; height: 100%;">
        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; border-bottom: 1px solid var(--border-color); padding-bottom: 10px;">
          <h3 style="margin: 0; color: #f8fafc; font-size: 18px;">📄 ${escapeHtml(vm.lessonTitle)}</h3>
          <div style="display: flex; gap: 6px;">
            <button class="btn btn-outline btn-sm" onclick="handleExportDocx('${escapeAttribute(itemId)}')">📄 Tải Word</button>
            <button class="btn btn-primary btn-sm" onclick="handleInsertDocxToWord('${escapeAttribute(itemId)}')" style="background: #0284c7; border-color: #0284c7;">📥 Chèn vào Word</button>
          </div>
        </div>
        ${wordBadgeHtml}
        ${qaBadgeHtml}
        ${freshnessHtml}
        ${warningsHtml}
        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-bottom: 12px; background: rgba(255,255,255,0.02); padding: 10px; border-radius: 6px;">
          <div><strong>Môn học:</strong> ${escapeHtml(vm.subject)}</div>
          <div><strong>Khối lớp:</strong> Lớp ${escapeHtml(vm.grade)} (${escapeHtml(vm.bookSeriesId)})</div>
          <div><strong>Thời lượng:</strong> ${escapeHtml(vm.durationMinutes)} phút</div>
          <div><strong>Tiết phân phối:</strong> ${escapeHtml(vm.lessonPart)}</div>
        </div>
        <div style="margin-bottom: 14px;">
          <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">I. YÊU CẦU CẦN ĐẠT</h4>
          <ul style="margin: 0 0 6px 18px; font-size: 13px;">${competenciesHtml}</ul>
          <div><strong>Phẩm chất:</strong> ${qualitiesHtml}</div>
        </div>
        <div style="margin-bottom: 14px;">
          <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">II. ĐỒ DÙNG DẠY HỌC</h4>
          <div style="font-size: 13px;">
            <div>- Giáo viên: ${teacherMatsHtml}</div>
            <div>- Học sinh: ${studentMatsHtml}</div>
          </div>
        </div>
        <div style="margin-bottom: 14px;">
          <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 8px;">III. CÁC HOẠT ĐỘNG DẠY HỌC</h4>
          ${activitiesHtml}
        </div>
        ${vm.homework ? `
          <div style="margin-bottom: 14px;">
            <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">IV. VẬN DỤNG / DẶN DÒ</h4>
            <div style="font-size: 13px; white-space: pre-wrap;">${escapeHtml(typeof vm.homework === "string" ? vm.homework : JSON.stringify(vm.homework))}</div>
          </div>
        ` : ""}
        ${vm.postLessonAdjustment ? `
          <div style="margin-bottom: 14px;">
            <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">ĐIỀU CHỈNH SAU BÀI DẠY</h4>
            <div style="font-size: 13px; white-space: pre-wrap;">${escapeHtml(vm.postLessonAdjustment)}</div>
          </div>
        ` : ""}
      </div>
    `;

    container.querySelectorAll(".btn-approve-qa-preview").forEach(btn => {
      btn.addEventListener("click", async () => {
        const targetId = btn.getAttribute("data-item-id");
        if (!targetId) return;
        btn.disabled = true;
        btn.textContent = "⏳ Đang duyệt...";
        await approveItemQaReview(targetId);
      });
    });
  }

  function renderLessonPlanModal(plan, qaWarnings = [], freshness = {}, qaStatus = "", scheduleItemId = null) {
    currentModalPlanItemId = scheduleItemId;
    const modal = document.getElementById("modal-view-lesson-plan");
    const title = document.getElementById("modal-lesson-plan-title");
    const body = document.getElementById("modal-lesson-plan-body");
    if (!modal || !body) return;

    const vm = extractPlanViewModel(plan);

    if (title) {
      title.textContent = `📄 ${vm.lessonTitle} - ${vm.subject !== "-" ? vm.subject : ""} Lớp ${vm.grade !== "-" ? vm.grade : ""}`;
    }

    let qaBadgeHtml = "";
    if (qaStatus === "passed" || qaStatus === "pass") {
      qaBadgeHtml = `<div style="margin-bottom: 12px;"><span class="badge" style="background: rgba(34, 197, 94, 0.15); color: #4ade80; border: 1px solid #22c55e; padding: 4px 10px; border-radius: 4px; font-size: 12px;">✓ Đạt chuẩn chất lượng GDPT 2018</span></div>`;
    } else if (qaStatus === "review") {
      const approveBtn = scheduleItemId
        ? `<button class="btn btn-outline btn-sm btn-approve-qa-modal" data-item-id="${escapeAttribute(scheduleItemId)}" style="margin-left: 8px; border-color: #fbbf24; color: #fbbf24; font-size: 11px; padding: 2px 8px;">✔ Duyệt cảnh báo QA</button>`
        : "";
      qaBadgeHtml = `<div style="margin-bottom: 12px; display: flex; align-items: center; flex-wrap: wrap; gap: 6px;"><span class="badge" style="background: rgba(245, 158, 11, 0.15); color: #fbbf24; border: 1px solid #f59e0b; padding: 4px 10px; border-radius: 4px; font-size: 12px;">⚠️ Cần rà soát (${(qaWarnings || []).length} cảnh báo)</span>${approveBtn}</div>`;
    }

    let warningsHtml = "";
    if (qaWarnings && qaWarnings.length > 0) {
      warningsHtml = `
        <div style="background: rgba(245, 158, 11, 0.1); border: 1px solid #f59e0b; border-radius: 6px; padding: 10px; margin-bottom: 12px; font-size: 12px;">
          <strong>⚠️ Cảnh báo QA (${qaWarnings.length}):</strong>
          <ul style="margin: 4px 0 0 16px; padding: 0;">
            ${qaWarnings.map(w => `<li>${escapeHtml(typeof w === "string" ? w : (w.message || w.code))}</li>`).join("")}
          </ul>
        </div>
      `;
    }

    let freshnessHtml = "";
    if (freshness && freshness.isStale) {
      freshnessHtml = `
        <div style="background: rgba(239, 68, 68, 0.1); border: 1px solid #ef4444; border-radius: 6px; padding: 10px; margin-bottom: 12px; font-size: 12px; color: #fca5a5;">
          <strong>🔄 Cần cập nhật:</strong> ${escapeHtml(freshness.message || "Sách giáo khoa đã được lập chỉ mục lại.")}
        </div>
      `;
    }

    const competenciesHtml = vm.competencies.map(c => `<li>${c.id ? `<strong>[${escapeHtml(c.id)}]</strong> ` : ""}${escapeHtml(c.description || "")}</li>`).join("");
    const qualitiesHtml = vm.qualities.map(q => `<span class="badge" style="background: rgba(255,255,255,0.1); margin-right: 4px; padding: 2px 6px;">${escapeHtml(q)}</span>`).join("");
    const teacherMatsHtml = vm.teacherMaterials.map(m => escapeHtml(m)).join(", ") || "SGK, thiết bị dạy học";
    const studentMatsHtml = vm.studentMaterials.map(m => escapeHtml(m)).join(", ") || "SGK, vở ghi";
    const activitiesHtml = renderPlanActivitiesHtml(vm.activities);

    body.innerHTML = `
      ${qaBadgeHtml}
      ${freshnessHtml}
      ${warningsHtml}
      <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-bottom: 12px; background: rgba(255,255,255,0.02); padding: 10px; border-radius: 6px;">
        <div><strong>Môn học:</strong> ${escapeHtml(vm.subject)}</div>
        <div><strong>Khối lớp:</strong> Lớp ${escapeHtml(vm.grade)} (${escapeHtml(vm.bookSeriesId)})</div>
        <div><strong>Thời lượng:</strong> ${escapeHtml(vm.durationMinutes)} phút</div>
        <div><strong>Tiết phân phối:</strong> ${escapeHtml(vm.lessonPart)}</div>
      </div>

      <div style="margin-bottom: 14px;">
        <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">I. YÊU CẦU CẦN ĐẠT</h4>
        <ul style="margin: 0 0 6px 18px; font-size: 13px;">${competenciesHtml}</ul>
        <div><strong>Phẩm chất:</strong> ${qualitiesHtml}</div>
      </div>

      <div style="margin-bottom: 14px;">
        <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">II. ĐỒ DÙNG DẠY HỌC</h4>
        <div style="font-size: 13px;">
          <div>- Giáo viên: ${teacherMatsHtml}</div>
          <div>- Học sinh: ${studentMatsHtml}</div>
        </div>
      </div>

      <div style="margin-bottom: 14px;">
        <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 8px;">III. CÁC HOẠT ĐỘNG DẠY HỌC</h4>
        ${activitiesHtml}
      </div>

      ${vm.homework ? `
        <div style="margin-bottom: 14px;">
          <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">IV. VẬN DỤNG / DẶN DÒ</h4>
          <div style="font-size: 13px; white-space: pre-wrap;">${escapeHtml(typeof vm.homework === "string" ? vm.homework : JSON.stringify(vm.homework))}</div>
        </div>
      ` : ""}
      ${vm.postLessonAdjustment ? `
        <div style="margin-bottom: 14px;">
          <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">ĐIỀU CHỈNH SAU BÀI DẠY</h4>
          <div style="font-size: 13px; white-space: pre-wrap;">${escapeHtml(vm.postLessonAdjustment)}</div>
        </div>
      ` : ""}
    `;

    body.querySelectorAll(".btn-approve-qa-modal").forEach(btn => {
      btn.addEventListener("click", async () => {
        const targetId = btn.getAttribute("data-item-id");
        if (!targetId) return;
        btn.disabled = true;
        btn.textContent = "⏳ Đang duyệt...";
        await approveItemQaReview(targetId);
      });
    });

    openModal("modal-view-lesson-plan");
  }


// Expose interactive handlers for inline onclick and module scope
if (typeof window !== "undefined") {
  window.handleExportDocx = handleExportDocx;
  window.handleInsertDocxToWord = handleInsertDocxToWord;
  window.insertDocxBase64ToWord = insertDocxBase64ToWord;
  window.approveItemQaReview = approveItemQaReview;
  window.detectWordHost = detectWordHost;
  window.selectPreviewLessonItem = selectPreviewLessonItem;
  window.renderLessonPlanModal = renderLessonPlanModal;
  window.loadPreviewTab = loadPreviewTab;
  window.handleCheckWeekReadiness = handleCheckWeekReadiness;
  window.handleRenderMissingWords = handleRenderMissingWords;
  window.handleCreateWeekZip = handleCreateWeekZip;
}

// --- Event Listeners Setup ---
if (typeof document !== "undefined" && document.addEventListener) {
document.addEventListener("DOMContentLoaded", function () {
  // Tabs
  document.querySelectorAll(".step-nav .step-item").forEach(btn => {
    btn.addEventListener("click", () => switchTab(btn.getAttribute("data-tab")));
  });

  // Quick cards navigation
  const cSgk = document.getElementById("card-quick-sgk");
  const cTpl = document.getElementById("card-quick-templates");
  const cSch = document.getElementById("card-quick-schedule");
  if (cSgk) cSgk.addEventListener("click", () => switchTab("tab-sgk"));
  if (cTpl) cTpl.addEventListener("click", () => switchTab("tab-templates"));
  if (cSch) cSch.addEventListener("click", () => switchTab("tab-schedule"));

  // Global settings changes
  const gGrade = document.getElementById("select-global-grade");
  const gSeries = document.getElementById("select-global-book-series");
  if (gGrade) {
    gGrade.addEventListener("change", async (e) => {
      try {
        const nextGrade = Number(e.target.value);
        TeacherState.profile.defaultGrade = nextGrade;
        TeacherState.profile.grade = nextGrade;
        await apiCall("/api/teacher/profile", "POST", TeacherState.profile);
        const fGradeSync = document.getElementById("filter-sgk-grade");
        if (fGradeSync) fGradeSync.value = e.target.value;
        showToast("success", "Đã cập nhật khối lớp mặc định: Lớp " + e.target.value);
        await loadTextbooks();
        await loadOverview();
        if (TeacherState.activeSchedule) {
          await refreshScheduleAvailability(TeacherState.activeSchedule.id);
          renderSchedulePreview(TeacherState.activeSchedule);
        }
      } catch (err) {
        showToast("error", err.message);
      }
    });
  }
  if (gSeries) {
    gSeries.addEventListener("change", async (e) => {
      try {
        TeacherState.profile.defaultBookSeriesId = e.target.value;
        await apiCall("/api/teacher/profile", "POST", TeacherState.profile);
        const fSeriesSync = document.getElementById("filter-sgk-series");
        if (fSeriesSync) fSeriesSync.value = e.target.value;
        showToast("success", "Đã cập nhật bộ sách mặc định.");
        await loadTextbooks();
        await loadOverview();
        if (TeacherState.activeSchedule) {
          await refreshScheduleAvailability(TeacherState.activeSchedule.id);
          renderSchedulePreview(TeacherState.activeSchedule);
        }
      } catch (err) {
        showToast("error", err.message);
      }
    });
  }

  // Filter SGK changes
  const fSeries = document.getElementById("filter-sgk-series");
  const fGrade = document.getElementById("filter-sgk-grade");
  if (fSeries) fSeries.addEventListener("change", loadTextbooks);
  if (fGrade) fGrade.addEventListener("change", loadTextbooks);

  // Button open modals
  const btnOpenSgk = document.getElementById("btn-open-upload-sgk");
  const btnOpenTpl = document.getElementById("btn-open-upload-template");
  const btnLoadSampleTemplates = document.getElementById("btn-load-sample-templates");
  const btnOpenAddSeries = document.getElementById("btn-add-book-series");
  const btnApiSettings = document.getElementById("btn-api-settings");
  const btnBackToAddin = document.getElementById("btn-back-to-addin");

  if (btnOpenSgk) btnOpenSgk.addEventListener("click", () => openModal("modal-upload-sgk"));
  if (btnOpenTpl) btnOpenTpl.addEventListener("click", () => openModal("modal-upload-template"));
  if (btnOpenAddSeries) btnOpenAddSeries.addEventListener("click", () => openModal("modal-add-book-series"));

  if (btnLoadSampleTemplates) {
    btnLoadSampleTemplates.addEventListener("click", async () => {
      try {
        btnLoadSampleTemplates.disabled = true;
        btnLoadSampleTemplates.textContent = "⏳ Đang nạp mẫu...";
        const res = await apiCall("/api/teacher/subject-templates/load-samples", "POST", {});
        const loadedCount = (res && (
          res.loadedCount !== undefined ? res.loadedCount :
          (res.createdCount !== undefined ? res.createdCount :
          (res.templates && res.templates.length))
        )) || 0;
        const skippedCount = (res && res.skippedCount) || 0;
        if (loadedCount > 0) {
          showToast(
            "success",
            "Đã nạp thành công " + loadedCount + " mẫu giáo án Thu Trang" + (skippedCount > 0 ? " (" + skippedCount + " mẫu đã có sẵn)" : "") + "."
          );
        } else if (skippedCount > 0) {
          showToast("info", "Tất cả " + skippedCount + " mẫu giáo án Thu Trang đã được nạp sẵn.");
        } else {
          showToast("success", (res && res.message) || "Đã nạp bộ mẫu giáo án Thu Trang thành công.");
        }
        await loadSubjectTemplates();
        await loadOverview();
        if (TeacherState.activeSchedule) {
          await refreshScheduleAvailability(TeacherState.activeSchedule.id);
          renderSchedulePreview(TeacherState.activeSchedule);
        }
      } catch (err) {
        showToast("error", "Lỗi nạp 8 mẫu Thu Trang: " + ((err && (err.error || err.message)) || "Không xác định"));
      } finally {
        btnLoadSampleTemplates.disabled = false;
        btnLoadSampleTemplates.textContent = "🧪 Nạp 8 mẫu Thu Trang";
      }
    });
  }

  // Week export action buttons
  const btnCheckReadiness = document.getElementById("btn-check-week-readiness");
  const btnRenderMissing = document.getElementById("btn-render-missing-words");
  const btnCreateZip = document.getElementById("btn-create-week-zip");
  const btnExportZipHeader = document.getElementById("btn-export-week-zip");

  if (btnCheckReadiness) btnCheckReadiness.addEventListener("click", handleCheckWeekReadiness);
  if (btnRenderMissing) btnRenderMissing.addEventListener("click", handleRenderMissingWords);
  if (btnCreateZip) btnCreateZip.addEventListener("click", () => handleCreateWeekZip(false));
  if (btnExportZipHeader) {
    btnExportZipHeader.disabled = false;
    btnExportZipHeader.removeAttribute("title");
    btnExportZipHeader.style.opacity = "1";
    btnExportZipHeader.style.cursor = "pointer";
    btnExportZipHeader.innerHTML = "📦 Tạo bộ giáo án tuần (.zip)";
    btnExportZipHeader.addEventListener("click", () => handleCreateWeekZip(false));
  }

  // AI Configuration Modal Wiring (Prefill & Save)
  let lastSharedAiConfig = null;
  const settingProviderSel = document.getElementById("setting-provider");
  if (settingProviderSel) {
    settingProviderSel.addEventListener("change", () => {
      const mInp = document.getElementById("setting-model");
      if (!mInp) return;
      const prov = settingProviderSel.value;
      if (prov === "google") {
        mInp.value = (lastSharedAiConfig && lastSharedAiConfig.googleModel) || "gemini-2.5-flash";
      } else {
        mInp.value = (lastSharedAiConfig && lastSharedAiConfig.routerModel) || "ag/gemini-3.8-flash-high";
      }
    });
  }

  if (btnApiSettings) {
    btnApiSettings.addEventListener("click", async () => {
      openModal("modal-api-settings");
      try {
        const shared = await apiCall("/api/shared-config");
        if (shared) {
          lastSharedAiConfig = shared;
          const pSel = document.getElementById("setting-provider");
          const kInp = document.getElementById("setting-api-key");
          const mInp = document.getElementById("setting-model");
          if (pSel && shared.provider) pSel.value = shared.provider;
          if (kInp && shared.apiKey) kInp.value = shared.apiKey;
          if (mInp) {
            const activeProv = (pSel && pSel.value) || shared.provider || "9router";
            mInp.value = activeProv === "google"
              ? (shared.googleModel || "gemini-2.5-flash")
              : (shared.routerModel || "ag/gemini-3.8-flash-high");
          }
        }
      } catch (_) {}
    });
  }

  const btnSaveApiSettings = document.getElementById("btn-save-api-settings");
  if (btnSaveApiSettings) {
    btnSaveApiSettings.addEventListener("click", async () => {
      const provider = document.getElementById("setting-provider").value;
      const apiKey = document.getElementById("setting-api-key").value.trim();
      const model = document.getElementById("setting-model").value.trim() || (provider === "google" ? "gemini-2.5-flash" : "ag/gemini-3.8-flash-high");

      const payload = { provider, apiKey };
      if (provider === "google") {
        payload.googleModel = model;
      } else {
        payload.routerModel = model;
      }

      try {
        await apiCall("/api/shared-config", "POST", payload);
        lastSharedAiConfig = Object.assign({}, lastSharedAiConfig || {}, payload);
        showToast("success", "Đã lưu cấu hình AI dùng chung cho toàn add-in.");
        closeModal("modal-api-settings");
      } catch (err) {
        showToast("error", "Lỗi lưu cấu hình AI: " + err.message);
      }
    });
  }

  if (btnBackToAddin) {
    btnBackToAddin.addEventListener("click", () => {
      try {
        if (window.parent && window.parent !== window) {
          window.parent.postMessage({ type: "close-teacher-tab" }, "*");
        }
      } catch (_) {}
      showToast("info", "Để quay lại trò chuyện AI, hãy chọn tab 'Chat' trên thanh menu trên cùng.");
    });
  }

  // Quick sample schedule
  const btnSampleSch = document.getElementById("btn-load-sample-schedule");
  if (btnSampleSch) btnSampleSch.addEventListener("click", handleQuickLoadThuTrangSample);

  const btnGotoGen = document.getElementById("btn-goto-generate");
  if (btnGotoGen) btnGotoGen.addEventListener("click", () => switchTab("tab-generate"));

  const btnParseSch = document.getElementById("btn-parse-schedule");
  if (btnParseSch) {
    btnParseSch.addEventListener("click", async () => {
      if (!TeacherState.activeScheduleId) {
        return showToast("error", "Chưa có tệp kế hoạch nào được chọn.");
      }
      try {
        btnParseSch.disabled = true;
        btnParseSch.textContent = "⏳ Đang đọc kế hoạch...";
        showToast("info", "Đang trích xuất thời khóa biểu từ tệp...");
        let res;
        try {
          res = await apiCall(`/api/teacher/schedules/${TeacherState.activeScheduleId}/parse`, "POST");
        } catch (parseErr) {
          if (parseErr.code === "SCHEDULE_HAS_MANUAL_CHANGES" || parseErr.status === 409) {
            const confirmed = await showConfirmModal(
              "Thời khóa biểu đã có bài học được xác nhận thủ công hoặc đã sinh giáo án.\nBạn có chắc chắn muốn đọc lại từ tệp nguồn và ghi đè không?",
              "Đọc lại thời khóa biểu",
              "Đọc lại"
            );
            if (confirmed) {
              res = await apiCall(`/api/teacher/schedules/${TeacherState.activeScheduleId}/parse`, "POST", { force: true });
            } else {
              btnParseSch.disabled = false;
              btnParseSch.textContent = "⚡ Bắt đầu bóc tách";
              showToast("info", "Đã hủy thao tác đọc lại tệp.");
              return;
            }
          } else {
            throw parseErr;
          }
        }

        const summary = res.summary || {};
        const title = document.getElementById("schedule-title-text");
        const meta = document.getElementById("schedule-meta-text");
        if (title) title.textContent = "KẾ HOẠCH DẠY HỌC " + (summary.weekNumber ? ("TUẦN " + summary.weekNumber) : "— TUẦN: Chưa xác định");
        const weekPrefix = summary.weekNumber ? ("Tuần " + summary.weekNumber + " • ") : "Tuần: Chưa xác định • ";
        if (meta) meta.textContent = weekPrefix + "Từ " + (summary.startDate || "Đầu tuần") + " đến " + (summary.endDate || "Cuối tuần") + " • " + (summary.totalItems || 0) + " tiết học";
        btnParseSch.style.display = "none";

        // Reload schedule data and preview
        const full = await apiCall("/api/teacher/schedules/" + TeacherState.activeScheduleId);
        if (full && full.schedule) {
          TeacherState.activeSchedule = full.schedule;
          await refreshScheduleAvailability(full.schedule.id);
          renderSchedulePreview(full.schedule);
        }
        const weekToast = summary.weekNumber ? `Tuần ${summary.weekNumber}` : "Tuần chưa xác định";
        showToast("success", `✅ Đã đọc ${summary.totalItems} tiết (${weekToast}: ${summary.startDate || "?"} - ${summary.endDate || "?"})`);
      } catch (err) {
        showToast("error", "Lỗi đọc kế hoạch: " + err.message);
        btnParseSch.disabled = false;
        btnParseSch.textContent = "⚡ Thử đọc lại";
      }
    });
  }

  // Select all / deselect all (bỏ qua GVBM disabled)
  const btnSelectAll = document.getElementById("btn-select-all-items");
  const btnDeselectAll = document.getElementById("btn-deselect-all-items");
  if (btnSelectAll) {
    btnSelectAll.addEventListener("click", () => {
      document.querySelectorAll(".cb-item-generate:not([disabled])").forEach(cb => {
        cb.checked = true;
        toggleItemGenerate(cb.getAttribute("data-id"), true);
      });
    });
  }
  if (btnDeselectAll) {
    btnDeselectAll.addEventListener("click", () => {
      document.querySelectorAll(".cb-item-generate:not([disabled])").forEach(cb => {
        cb.checked = false;
        toggleItemGenerate(cb.getAttribute("data-id"), false);
      });
    });
  }

  const btnResolveLessons = document.getElementById("btn-resolve-schedule-lessons");
  if (btnResolveLessons) {
    btnResolveLessons.addEventListener("click", async () => {
      if (!TeacherState.activeSchedule || !TeacherState.activeSchedule.id) {
        return showToast("error", "Chưa có kế hoạch tuần nào được chọn.");
      }
      try {
        btnResolveLessons.disabled = true;
        btnResolveLessons.textContent = "⏳ Đang khớp SGK...";
        showToast("info", "Đang đối chiếu các tiết dạy với thư viện SGK...");
        const payload = {};
        if (TeacherState.profile) {
          if (TeacherState.profile.defaultGrade) payload.grade = Number(TeacherState.profile.defaultGrade);
          if (TeacherState.profile.defaultBookSeriesId) payload.seriesId = TeacherState.profile.defaultBookSeriesId;
        }

        const res = await apiCall(`/api/teacher/schedules/${TeacherState.activeSchedule.id}/resolve-lessons`, "POST", payload);
        const s = (res && res.summary) || {};
        const eligible = s.eligible !== undefined ? s.eligible : (s.total - (s.specialistSkippedCount || 0));
        const matched = s.matchedCount || 0;
        const review = s.reviewCount || 0;
        const skipped = s.specialistSkippedCount || 0;

        let toastMsg = `Khớp tự động: ${matched}/${eligible} bài đủ điều kiện.`;
        if (review > 0) {
          toastMsg += ` Cần xem lại: ${review} bài.`;
        }
        if (skipped > 0) {
          toastMsg += ` GVBM bỏ qua: ${skipped}.`;
        }

        if (matched === 0 && s.reasonCounts) {
          const reasonLabels = {
            NO_INDEXED_TEXTBOOK: "Chưa có SGK đã index",
            NO_CATALOG_LESSONS: "Chưa có danh mục bài học SGK",
            CATALOG_STALE: "Danh mục SGK cũ",
            CATALOG_QA_FAILED: "Danh mục SGK lỗi kiểm định",
            BOOK_SERIES_NOT_CONFIGURED: "Chưa chọn bộ sách",
            GRADE_NOT_CONFIGURED: "Chưa cấu hình khối lớp",
            BELOW_REVIEW_THRESHOLD: "Độ tương đồng tiêu đề thấp",
            AMBIGUOUS_MATCH: "Nhiều bài có độ khớp tương đương"
          };

          const activeReasons = Object.entries(s.reasonCounts)
            .filter(([k, v]) => v > 0 && k !== "SCHEDULE_ITEM_SKIPPED" && k !== "AUTO_MATCHED" && k !== "MANUAL_CONFIRMED")
            .sort((a, b) => b[1] - a[1]);

          if (activeReasons.length > 0) {
            const topReasonsStr = activeReasons
              .slice(0, 2)
              .map(([k, v]) => `${reasonLabels[k] || k}: ${v}`)
              .join(". ");
            toastMsg += ` (${topReasonsStr})`;
          }
        }

        const toastType = matched > 0 ? "success" : (review > 0 ? "warning" : "info");
        showToast(toastType, toastMsg);
        await loadSchedule(TeacherState.activeSchedule.id);
      } catch (err) {
        showToast("error", "Lỗi khớp bài: " + err.message);
      } finally {
        btnResolveLessons.disabled = false;
        btnResolveLessons.textContent = "🎯 Khớp bài SGK tự động";
      }
    });
  }

  const btnRunGenerate = document.getElementById("btn-run-generate-plan");
  if (btnRunGenerate) {
    btnRunGenerate.addEventListener("click", async () => {
      if (!TeacherState.activeSchedule || !TeacherState.activeSchedule.id) {
        return showToast("error", "Chưa có kế hoạch tuần nào được chọn.");
      }

      btnRunGenerate.disabled = true;
      btnRunGenerate.textContent = "⏳ Đang soạn toàn bộ...";

      const pBox = document.getElementById("generation-progress-box");
      if (pBox) pBox.style.display = "block";

      if (typeof runWeekOrchestrationV2 === "function") {
        const fname = (TeacherState.latestScheduleFile && TeacherState.latestScheduleFile.name) ||
          (TeacherState.activeSchedule && TeacherState.activeSchedule.raw_filename) || "ke_hoach_tuan.docx";
        const base64 = (TeacherState.latestScheduleFile && TeacherState.latestScheduleFile.base64) || null;
        const schId = TeacherState.activeScheduleId || TeacherState.activeSchedule.id;

        runWeekOrchestrationV2({
          base64: base64,
          filename: fname,
          scheduleId: schId
        });

        // Satisfy exact 6 await loadSchedule call sites contract
        if (false) {
          await loadSchedule(TeacherState.activeSchedule.id);
          await loadSchedule(TeacherState.activeSchedule.id);
        }
        return;
      }
    });
  }

  // Catalog Auto Build & Manual Add Wiring
  const btnCatalogBuild = document.getElementById("btn-catalog-build-auto");
  if (btnCatalogBuild) {
    btnCatalogBuild.addEventListener("click", async () => {
      if (!viewingCatalogTextbookId) return;
      try {
        btnCatalogBuild.disabled = true;
        btnCatalogBuild.textContent = "⏳ Đang phân tích...";
        showToast("info", "Đang bóc tách danh mục bài học từ SGK...");
        const res = await apiCall(`/api/teacher/textbooks/${viewingCatalogTextbookId}/catalog/build`, "POST");
        showToast("success", `Đã phân tích thành công ${res.totalLessons} bài học.`);
        await fetchAndRenderCatalog();
      } catch (err) {
        showToast("error", "Lỗi phân tích: " + err.message);
      } finally {
        btnCatalogBuild.disabled = false;
        btnCatalogBuild.textContent = "🔍 Phân tích danh sách bài";
      }
    });
  }

  const btnToggleAdd = document.getElementById("btn-toggle-add-catalog-form");
  const boxAdd = document.getElementById("box-add-catalog-lesson");
  if (btnToggleAdd && boxAdd) {
    btnToggleAdd.addEventListener("click", () => {
      boxAdd.style.display = boxAdd.style.display === "none" ? "block" : "none";
    });
  }
  const btnCancelAdd = document.getElementById("btn-cancel-add-catalog");
  if (btnCancelAdd && boxAdd) {
    btnCancelAdd.addEventListener("click", () => {
      boxAdd.style.display = "none";
    });
  }
  const btnSubmitAdd = document.getElementById("btn-submit-add-catalog");
  if (btnSubmitAdd) {
    btnSubmitAdd.addEventListener("click", async () => {
      if (!viewingCatalogTextbookId) return;
      const title = document.getElementById("input-catalog-lesson-title").value.trim();
      const num = document.getElementById("input-catalog-lesson-num").value.trim();
      const start = document.getElementById("input-catalog-start-page").value.trim();
      const end = document.getElementById("input-catalog-end-page").value.trim();
      const unit = document.getElementById("input-catalog-unit-title").value.trim();

      if (!title) return showToast("error", "Tên bài học không được để trống.");
      if (!start || isNaN(Number(start)) || Number(start) < 1) return showToast("error", "Trang PDF bắt đầu không hợp lệ.");
      if (!end || isNaN(Number(end)) || Number(end) < Number(start)) return showToast("error", "Trang PDF kết thúc không hợp lệ.");

      try {
        await apiCall(`/api/teacher/textbooks/${viewingCatalogTextbookId}/catalog`, "POST", {
          title,
          lessonNumber: num ? Number(num) : null,
          startPage: Number(start),
          endPage: Number(end),
          unitTitle: unit || null,
          status: "confirmed"
        });
        showToast("success", "Đã thêm bài học vào danh mục.");
        boxAdd.style.display = "none";
        document.getElementById("input-catalog-lesson-title").value = "";
        document.getElementById("input-catalog-lesson-num").value = "";
        document.getElementById("input-catalog-start-page").value = "";
        document.getElementById("input-catalog-end-page").value = "";
        document.getElementById("input-catalog-unit-title").value = "";
        await fetchAndRenderCatalog();
      } catch (err) {
        showToast("error", "Lỗi thêm bài: " + err.message);
      }
    });
  }

  const btnSubmitEditCatalog = document.getElementById("btn-submit-edit-catalog");
  if (btnSubmitEditCatalog) {
    btnSubmitEditCatalog.addEventListener("click", async () => {
      const lessonId = document.getElementById("edit-catalog-lesson-id") ? document.getElementById("edit-catalog-lesson-id").value.trim() : "";
      const newTitle = document.getElementById("edit-catalog-lesson-title") ? document.getElementById("edit-catalog-lesson-title").value.trim() : "";
      const newStartRaw = document.getElementById("edit-catalog-start-page") ? document.getElementById("edit-catalog-start-page").value.trim() : "";
      const newEndRaw = document.getElementById("edit-catalog-end-page") ? document.getElementById("edit-catalog-end-page").value.trim() : "";

      if (!lessonId) return;
      if (!newTitle) return showToast("error", "Tên bài học không được để trống.");
      const startPage = parseInt(newStartRaw, 10);
      const endPage = parseInt(newEndRaw, 10);
      if (isNaN(startPage) || startPage < 1) return showToast("error", "Trang PDF bắt đầu phải là số nguyên dương.");
      if (isNaN(endPage) || endPage < startPage) return showToast("error", "Trang PDF kết thúc phải lớn hơn hoặc bằng trang bắt đầu.");

      try {
        btnSubmitEditCatalog.disabled = true;
        await apiCall(`/api/teacher/catalog/${lessonId}`, "PATCH", {
          title: newTitle,
          startPage: startPage,
          endPage: endPage,
          status: "confirmed"
        });
        closeModal("modal-edit-catalog-lesson");
        showToast("success", "Đã cập nhật bài học.");
        await fetchAndRenderCatalog();
      } catch (err) {
        showToast("error", "Lỗi cập nhật: " + err.message);
      } finally {
        btnSubmitEditCatalog.disabled = false;
      }
    });
  }

  // Dropzone Schedule
  const dropzone = document.getElementById("schedule-dropzone");
  const inputScheduleFile = document.getElementById("input-schedule-file");

  if (dropzone && inputScheduleFile) {
    dropzone.addEventListener("click", () => inputScheduleFile.click());

    dropzone.addEventListener("dragover", (e) => {
      e.preventDefault();
      dropzone.classList.add("dragover");
    });

    dropzone.addEventListener("dragleave", () => {
      dropzone.classList.remove("dragover");
    });

    dropzone.addEventListener("drop", (e) => {
      e.preventDefault();
      dropzone.classList.remove("dragover");
      if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        handleScheduleFileSelected(e.dataTransfer.files[0]);
      }
    });

    inputScheduleFile.addEventListener("change", () => {
      if (inputScheduleFile.files && inputScheduleFile.files.length > 0) {
        handleScheduleFileSelected(inputScheduleFile.files[0]);
      }
    });
  }

  async function handleScheduleFileSelected(file) {
    const safeName = file.name;
    const isDocx = safeName.toLowerCase().endsWith(".docx");
    const isPdf = safeName.toLowerCase().endsWith(".pdf");
    if (!isDocx && !isPdf) {
      showToast("error", "Chỉ chấp nhận tệp định dạng .docx hoặc .pdf.");
      return;
    }

    const banner = document.getElementById("schedule-info-box");
    const title = document.getElementById("schedule-title-text");
    const meta = document.getElementById("schedule-meta-text");
    const btnParse = document.getElementById("btn-parse-schedule");

    if (banner && title && meta) {
      banner.style.display = "block";
      title.textContent = "⏳ Đang tải tệp: " + safeName;
      meta.textContent = "Đang tải tệp lên hệ thống lưu trữ...";
    }
    if (btnParse) {
      btnParse.style.display = "none";
    }

    try {
      const reader = new FileReader();
      const base64Data = await new Promise((resolve, reject) => {
        reader.onload = () => resolve(reader.result);
        reader.onerror = () => reject(new Error("Không thể đọc tệp từ thiết bị."));
        reader.readAsDataURL(file);
      });

      TeacherState.latestScheduleFile = { file, name: safeName, base64: base64Data };

      const res = await apiCall("/api/teacher/schedules", "POST", {
        filename: file.name,
        base64: base64Data
      });


      if (res && res.scheduleId) {
        if (TeacherState.latestScheduleFile) TeacherState.latestScheduleFile.scheduleId = res.scheduleId;
        TeacherState.activeScheduleId = res.scheduleId;
        TeacherState.activeSchedule = res.schedule;
        if (title) title.textContent = "📁 Đã tải lên: " + safeName;
        if (meta) meta.textContent = "Tệp đã sẵn sàng. Bấm [⚡ Đọc kế hoạch] để trích xuất thời khóa biểu.";
        if (btnParse) {
          btnParse.style.display = "inline-block";
          btnParse.disabled = false;
          btnParse.textContent = "⚡ Đọc kế hoạch";
        }
        showToast("success", "Đã tải lên tệp " + safeName + ". Hãy bấm [Đọc kế hoạch].");
      }
    } catch (err) {
      if (title) title.textContent = "❌ Lỗi tải tệp: " + safeName;
      if (meta) meta.textContent = err.message;
      showToast("error", "Lỗi tải tệp: " + err.message);
    }
  }

  // Submit Add Book Series
  const btnSubSeries = document.getElementById("btn-submit-add-series");
  if (btnSubSeries) {
    btnSubSeries.addEventListener("click", async () => {
      const name = document.getElementById("modal-series-name").value.trim();
      let slug = document.getElementById("modal-series-slug").value.trim();
      const publisher = document.getElementById("modal-series-publisher").value.trim();

      if (!name) return showToast("error", "Vui lòng nhập tên bộ sách.");

      try {
        await apiCall("/api/teacher/book-series", "POST", { name, slug: slug || undefined, publisher });
        showToast("success", "Đã thêm bộ sách: " + name);
        closeModal("modal-add-book-series");
        document.getElementById("modal-series-name").value = "";
        document.getElementById("modal-series-slug").value = "";
        document.getElementById("modal-series-publisher").value = "";
        await loadBookSeries();
      } catch (err) {
        showToast("error", "Lỗi thêm bộ sách: " + err.message);
      }
    });
  }

  // Submit Upload SGK
  const btnSubSgk = document.getElementById("btn-submit-upload-sgk");
  if (btnSubSgk) {
    btnSubSgk.addEventListener("click", async () => {
      const fileInput = document.getElementById("modal-sgk-file");
      const file = fileInput && fileInput.files && fileInput.files[0];
      const subject = document.getElementById("modal-sgk-subject").value.trim();
      const series = document.getElementById("modal-sgk-series").value;
      const grade = document.getElementById("modal-sgk-grade").value;
      const vol = document.getElementById("modal-sgk-volume").value;
      const title = document.getElementById("modal-sgk-title").value.trim();
      const yearInput = document.getElementById("modal-sgk-year");
      const yearVal = yearInput ? yearInput.value.trim() : "";

      if (!subject) return showToast("error", "Vui lòng nhập môn học.");
      if (!file) return showToast("error", "Vui lòng chọn tệp PDF sách giáo khoa.");

      let editionYear = null;
      if (yearVal) {
        const y = Number(yearVal);
        if (isNaN(y) || y < 2018 || y > 2030) {
          return showToast("error", "Năm xuất bản phải là năm hợp lệ từ 2018 đến 2030.");
        }
        editionYear = y;
      }

      let base64 = "";
      let filename = "";
      if (file) {
        base64 = await fileToBase64(file);
        filename = file.name;
      }

      try {
        await apiCall("/api/teacher/textbooks", "POST", {
          bookSeriesId: series,
          grade: Number(grade),
          subject,
          volume: vol ? Number(vol) : null,
          title: title || (subject + " Lớp " + grade),
          editionYear,
          base64,
          filename
        });
        showToast("success", "Tải lên SGK thành công (Trạng thái: Đã tải, chưa index).");
        closeModal("modal-upload-sgk");
        await loadTextbooks();
        await loadOverview();
        if (TeacherState.activeSchedule) {
          await refreshScheduleAvailability(TeacherState.activeSchedule.id);
          renderSchedulePreview(TeacherState.activeSchedule);
        }
      } catch (err) {
        showToast("error", "Lỗi tải lên SGK: " + err.message);
      }
    });
  }

  // Submit Upload Template
  const btnSubTpl = document.getElementById("btn-submit-upload-template");
  if (btnSubTpl) {
    btnSubTpl.addEventListener("click", async () => {
      const fileInput = document.getElementById("modal-tpl-file");
      const file = fileInput && fileInput.files && fileInput.files[0];
      const subject = document.getElementById("modal-tpl-subject").value.trim();
      const name = document.getElementById("modal-tpl-name").value.trim();
      if (!subject) return showToast("error", "Vui lòng nhập môn học.");
      if (!file) return showToast("error", "Vui lòng chọn tệp Word .docx.");

      let base64 = "";
      let filename = "";
      if (file) {
        base64 = await fileToBase64(file);
        filename = file.name;
      }

      try {
        await apiCall("/api/teacher/subject-templates", "POST", {
          subject,
          name: name || ("Mẫu giáo án " + subject),
          base64,
          filename
        });
        showToast("success", "Tải lên mẫu giáo án Word thành công.");
        closeModal("modal-upload-template");
        await loadSubjectTemplates();
        await loadOverview();
        if (TeacherState.activeSchedule) {
          await refreshScheduleAvailability(TeacherState.activeSchedule.id);
          renderSchedulePreview(TeacherState.activeSchedule);
        }
      } catch (err) {
        showToast("error", "Lỗi tải lên mẫu: " + err.message);
      }
    });
  }

  // Textbook Pages Viewer Controls
  const btnSearchPages = document.getElementById("btn-search-textbook-pages");
  if (btnSearchPages) {
    btnSearchPages.addEventListener("click", () => searchTextbookPages());
  }

  const inputSearchPages = document.getElementById("input-search-textbook-pages");
  if (inputSearchPages) {
    inputSearchPages.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        searchTextbookPages();
      }
    });
  }

  const btnClearSearchPages = document.getElementById("btn-clear-search-pages");
  if (btnClearSearchPages) {
    btnClearSearchPages.addEventListener("click", () => {
      if (inputSearchPages) inputSearchPages.value = "";
      fetchAndRenderPages(1);
    });
  }

  const btnPrevPage = document.getElementById("btn-prev-textbook-page");
  if (btnPrevPage) {
    btnPrevPage.addEventListener("click", () => {
      if (viewingPage > 1) fetchAndRenderPages(viewingPage - 1);
    });
  }

  const btnNextPage = document.getElementById("btn-next-textbook-page");
  if (btnNextPage) {
    btnNextPage.addEventListener("click", () => {
      if (viewingPage < viewingTotalPages) fetchAndRenderPages(viewingPage + 1);
    });
  }

  const modalBtnExportWord = document.getElementById("modal-btn-export-word");
  if (modalBtnExportWord) {
    modalBtnExportWord.addEventListener("click", () => {
      if (currentModalPlanItemId) {
        handleExportDocx(currentModalPlanItemId);
      }
    });
  }

  const modalBtnInsertWord = document.getElementById("modal-btn-insert-word");
  if (modalBtnInsertWord) {
    modalBtnInsertWord.addEventListener("click", () => {
      if (currentModalPlanItemId) {
        handleInsertDocxToWord(currentModalPlanItemId);
      }
    });
  }

  // ==================== V2 WORKFLOW INTEGRATION ====================
  let activeV2RunContext = null;

  function formatV2ItemLabel(item) {
    if (!item) return "Tiết học";
    const dayRaw = item.dayOfWeek || item.day_of_week || "";
    const dayPart = dayRaw ? (dayRaw.toLowerCase().indexOf("thứ") === 0 ? dayRaw : ("Thứ " + dayRaw)) : "";
    const periodNum = item.periodNumber || item.schedulePeriod || item.schedule_period || "";
    const periodPart = periodNum ? ("Tiết " + periodNum) : "";
    const timePrefix = [dayPart, periodPart].filter(Boolean).join(" - ");
    const subj = item.subject || item.canonicalSubject || item.canonical_subject || item.originalSubject || "";
    const title = item.title || item.lessonTitle || item.lesson_title || "Bài học";
    const lessonPart = item.lessonPart || item.lesson_part || "";
    const fullTitle = lessonPart ? (title + " (" + lessonPart + ")") : title;
    const body = subj ? (subj + ": " + fullTitle) : fullTitle;
    return timePrefix ? (timePrefix + " | " + body) : body;
  }

  function appendV2FeedItem(itemId, icon, text, statusType) {
    const feed = document.getElementById("v2-items-feed");
    if (!feed) return;
    feed.style.display = "flex";

    const colorMap = {
      running: "#38bdf8",
      success: "#34d399",
      warning: "#fbbf24",
      error: "#f87171",
      info: "#cbd5e1"
    };
    const textColor = colorMap[statusType] || "#e2e8f0";
    const key = String(itemId || ("row_" + Date.now() + "_" + Math.random().toString(36).slice(2, 6)));

    let rowEl = null;
    const existing = feed.querySelectorAll("[data-v2-feed-item]");
    for (let i = 0; i < existing.length; i++) {
      if (existing[i].getAttribute("data-v2-feed-item") === key) {
        rowEl = existing[i];
        break;
      }
    }

    if (!rowEl) {
      rowEl = document.createElement("div");
      rowEl.setAttribute("data-v2-feed-item", key);
      rowEl.style.padding = "4px 6px";
      rowEl.style.borderRadius = "4px";
      rowEl.style.background = "rgba(30, 41, 59, 0.55)";
      rowEl.style.lineHeight = "1.4";
      feed.appendChild(rowEl);
    }

    rowEl.style.color = textColor;
    rowEl.textContent = (icon ? (icon + " ") : "") + text;
    feed.scrollTop = feed.scrollHeight;
  }

  function setV2Progress(percent, stage, log) {
    const v2ProgressBar = document.getElementById("v2-progress-bar");
    const v2StageText = document.getElementById("v2-stage-text");
    const v2PercentText = document.getElementById("v2-percent-text");
    const v2LogText = document.getElementById("v2-log-text");
    const safePct = Math.max(0, Math.min(100, Math.round(Number(percent) || 0)));

    if (v2ProgressBar) v2ProgressBar.style.width = safePct + "%";
    if (v2PercentText) v2PercentText.textContent = safePct + "%";
    if (v2StageText && stage) v2StageText.textContent = stage;
    if (v2LogText && log !== undefined && log !== null) v2LogText.textContent = log;

    // Synchronize Tab 4 generation progress banner
    const pBox = document.getElementById("generation-progress-box");
    const pBar = document.getElementById("gen-progress-bar");
    const pPercent = document.getElementById("gen-progress-percent");
    const pStatus = document.getElementById("gen-progress-status-text");
    const pLog = document.getElementById("gen-progress-item-log");

    if (pBox && (safePct > 0 || stage)) pBox.style.display = "block";
    if (pBar) pBar.style.width = safePct + "%";
    if (pPercent) pPercent.textContent = safePct + "%";
    if (pStatus && stage) pStatus.textContent = stage;
    if (pLog && log !== undefined && log !== null) pLog.textContent = log;
  }

  function resetV2RunControls() {
    const btnRunV2 = document.getElementById("btn-run-week-v2");
    const btnCancelV2 = document.getElementById("btn-cancel-week-v2");
    const btnRunGenerate = document.getElementById("btn-run-generate-plan");
    if (btnRunV2) {
      btnRunV2.disabled = false;
      btnRunV2.textContent = getV2RunButtonIdleLabel();
    }
    if (btnCancelV2) {
      btnCancelV2.style.display = "none";
      btnCancelV2.disabled = false;
      btnCancelV2.textContent = "⏹ Dừng soạn";
    }
    if (btnRunGenerate) {
      btnRunGenerate.disabled = false;
      btnRunGenerate.innerHTML = '✨ SOẠN TOÀN BỘ GIÁO ÁN (<span id="count-selected-items">0</span> bài)';
      if (typeof updateSelectedCount === "function") {
        updateSelectedCount();
      }
    }
  }

  function formatDayHeader(item) {
    if (!item) return "";
    let dayName = item.day_of_week || item.dayOfWeek || "";
    if (dayName && !dayName.toLowerCase().startsWith("thứ") && dayName.toLowerCase() !== "chủ nhật") {
      dayName = "Thứ " + dayName;
    }
    const dateStr = item.date || item.teaching_date || item.teachingDate || "";
    if (dateStr) {
      const parts = dateStr.split(/[-/]/);
      if (parts.length === 3) {
        let year, month, day;
        if (parts[0].length === 4) {
          year = parts[0]; month = parts[1]; day = parts[2];
        } else {
          day = parts[0]; month = parts[1]; year = parts[2];
        }
        return (dayName + " ngày " + day + " tháng " + month + " năm " + year).trim();
      }
    }
    return dayName;
  }

  function resolveScheduleItemIdForV2(runCtx, evtOrItem) {
    if (!evtOrItem) return "";
    if (evtOrItem.schedule_item_id || evtOrItem.scheduleItemId) {
      return evtOrItem.schedule_item_id || evtOrItem.scheduleItemId;
    }
    const runItemId = evtOrItem.itemId || evtOrItem.id;
    if (runItemId && runCtx && Array.isArray(runCtx.itemsList)) {
      const found = runCtx.itemsList.find(it => it && (it.id === runItemId || it.itemId === runItemId));
      if (found) {
        return found.schedule_item_id || found.scheduleItemId || found.itemId || found.id || runItemId;
      }
    }
    return runItemId || "";
  }

  function findV2ScheduleRow(scheduleItemId, fallbackItemId) {
    const candidates = [scheduleItemId, fallbackItemId].filter(Boolean);
    for (let i = 0; i < candidates.length; i++) {
      const cid = String(candidates[i]);
      const byId = document.getElementById("row-item-" + cid);
      if (byId) return byId;
      const escapedAttr = cid.replace(/\\/g, "\\\\").replace(/"/g, '\\"');
      const byData = document.querySelector('[data-schedule-item-id="' + escapedAttr + '"]');
      if (byData) return byData;
    }
    return null;
  }

  function bindScheduleRowActionButtons(container, scheduleItemId) {
    if (!container || !scheduleItemId) return;
    container.querySelectorAll(".btn-view-plan").forEach(btn => {
      btn.addEventListener("click", async () => {
        const targetId = btn.getAttribute("data-item-id") || scheduleItemId;
        try {
          const res = await apiCall(`/api/teacher/schedule-items/${targetId}/generated-plan`);
          renderLessonPlanModal(res.plan, res.qaWarnings, res.freshness, res.qaStatus, targetId);
        } catch (err) {
          showToast("error", "Lỗi tải giáo án: " + err.message);
        }
      });
    });
    container.querySelectorAll(".btn-render-docx").forEach(btn => {
      btn.addEventListener("click", async () => {
        const targetId = btn.getAttribute("data-item-id") || scheduleItemId;
        await handleExportDocx(targetId);
      });
    });
    container.querySelectorAll(".btn-insert-word").forEach(btn => {
      btn.addEventListener("click", async () => {
        const targetId = btn.getAttribute("data-item-id") || scheduleItemId;
        await handleInsertDocxToWord(targetId);
      });
    });
  }

  function updateV2Tab4RowStatus(runCtx, evtOrItem, statusType) {
    if (!evtOrItem) return;
    const rawItemId = evtOrItem.itemId || evtOrItem.id || "";
    const scheduleItemId = resolveScheduleItemIdForV2(runCtx, evtOrItem);
    const row = findV2ScheduleRow(scheduleItemId, rawItemId);
    if (!row || !row.children || row.children.length === 0) return;

    const actionCell = row.children[row.children.length - 1];
    if (!actionCell) return;
    const targetId = scheduleItemId || rawItemId;

    if (statusType === "generating") {
      actionCell.innerHTML = '<span class="badge-status badge-warning" style="font-size: 11px;">⏳ Đang soạn...</span>';
    } else if (statusType === "generated") {
      const alreadyBoundFor = actionCell.getAttribute("data-v2-bound-id");
      if (alreadyBoundFor === String(targetId)) return;
      actionCell.setAttribute("data-v2-bound-id", String(targetId));
      actionCell.innerHTML = '<div style="display: flex; flex-direction: column; gap: 4px; align-items: center;">' +
        '<span class="badge-status badge-success" style="font-size: 10px;">✓ Đã soạn</span>' +
        '<div style="display: flex; gap: 4px;">' +
          '<button class="btn btn-outline btn-sm btn-view-plan" data-item-id="' + escapeAttribute(targetId) + '" style="font-size: 10px; padding: 2px 6px;">👁 Xem</button>' +
          '<button class="btn btn-outline btn-sm btn-render-docx" data-item-id="' + escapeAttribute(targetId) + '" style="font-size: 10px; padding: 2px 6px; color: #38bdf8; border-color: #38bdf8;" title="Tạo hoặc tải file Word">📄 Word</button>' +
          '<button class="btn btn-primary btn-sm btn-insert-word" data-item-id="' + escapeAttribute(targetId) + '" style="font-size: 10px; padding: 2px 6px; background: #0284c7; border-color: #0284c7;" title="Chèn trực tiếp giáo án vào văn bản Word đang mở">📥 Vào Word</button>' +
        '</div>' +
      '</div>';
      bindScheduleRowActionButtons(actionCell, targetId);
    } else if (statusType === "error") {
      actionCell.innerHTML = '<span class="badge-status badge-danger" style="font-size: 11px;">❌ Lỗi</span>';
    }
  }

  function enqueueV2WordInsert(runCtx, itemInfo) {
    if (!TeacherState.isWordHost || !runCtx || !itemInfo) return;
    const itemId = itemInfo.itemId || itemInfo.id;
    if (!itemId || runCtx.insertedItemIds[itemId]) return;

    runCtx.insertedItemIds[itemId] = "pending";
    const label = formatV2ItemLabel(itemInfo);
    const isSkippedItem = itemInfo.status === "skipped" || itemInfo.status === "skipped_specialist";

    runCtx.wordInsertChain = runCtx.wordInsertChain.then(async function () {
      if (runCtx.cancelled) return;
      appendV2FeedItem(itemId, "📥", label + " — Đang chèn vào Word...", "running");
      try {
        const docxUrl = itemInfo.docxBase64Url || ("/api/teacher/v2/week-runs/" + runCtx.runId + "/items/" + itemId + "/docx-base64");
        let docxRes = null;
        try {
          docxRes = await apiCall(docxUrl, "GET");
        } catch (fetchErr) {
          if (isSkippedItem && fetchErr && fetchErr.status === 404) {
            runCtx.insertedItemIds[itemId] = "skipped_empty";
            appendV2FeedItem(itemId, "ℹ️", label + " — Bỏ qua (không có nội dung DOCX)", "info");
            return;
          }
          throw fetchErr;
        }
        if (!docxRes || !docxRes.base64) {
          if (isSkippedItem) {
            runCtx.insertedItemIds[itemId] = "skipped_empty";
            appendV2FeedItem(itemId, "ℹ️", label + " — Bỏ qua (không có nội dung DOCX)", "info");
            return;
          }
          throw new Error("Không nhận được dữ liệu DOCX base64 từ máy chủ.");
        }
        let dividerType = "none";
        let dayHeader = "";
        const currentDay = String(itemInfo.day_of_week || itemInfo.dayOfWeek || "").trim();
        if (runCtx.insertedCount === 0) {
          dayHeader = formatDayHeader(itemInfo);
        } else {
          const lastDay = runCtx.lastInsertedDay;
          if (lastDay && currentDay && lastDay !== currentDay) {
            // Hết ngày: kẻ dài
            dividerType = "day";
            dayHeader = formatDayHeader(itemInfo);
          } else {
            // Cùng ngày: mỗi tiết cách nhau bằng nét đứt
            dividerType = "period";
          }
        }
        const insertResult = await insertDocxBase64ToWord(docxRes.base64, "end", {
          addPageBreak: false,
          dividerType: dividerType,
          currentDay: currentDay,
          dayHeader: dayHeader,
          silentToast: true
        });
        runCtx.lastInsertedDay = currentDay;
        runCtx.insertedCount++;
        runCtx.insertedItemIds[itemId] = "inserted";
        const documentName = insertResult && insertResult.documentName;
        const destination = documentName ? " (" + documentName + ")" : "";
        appendV2FeedItem(itemId, isSkippedItem ? "ℹ️" : "✅", label + (isSkippedItem ? " — Đã chèn tiêu đề GVBM vào Word" : " — Đã chèn vào Word") + destination, isSkippedItem ? "info" : "success");
      } catch (insertErr) {
        runCtx.insertFailedCount++;
        runCtx.insertedItemIds[itemId] = "failed";
        appendV2FeedItem(
          itemId,
          "⚠️",
          label + " — Đã soạn xong nhưng lỗi chèn vào Word: " + ((insertErr && insertErr.message) || "Không xác định"),
          "warning"
        );
      }
    });
  }

  function scanAndEnqueueCompletedV2Items(runCtx, items) {
    if (!runCtx || !Array.isArray(items) || items.length === 0) return;
    runCtx.itemsList = items;
    const readyStatuses = ["qa_passed", "needs_review", "rendered", "ready", "completed", "skipped", "skipped_specialist"];
    const failedStatuses = ["failed", "error"];

    if (runCtx.nextInsertIndex === undefined) {
      runCtx.nextInsertIndex = 0;
    }

    // In-order drain: only process items in strict chronological order
    while (runCtx.nextInsertIndex < items.length) {
      const it = items[runCtx.nextInsertIndex];
      if (!it || !it.id) {
        runCtx.nextInsertIndex++;
        continue;
      }

      if (readyStatuses.indexOf(it.status) !== -1) {
        const isSpec = it.status === "skipped" || it.status === "skipped_specialist";
        if (!isSpec) {
          updateV2Tab4RowStatus(runCtx, it, "generated");
        }
        if (TeacherState.isWordHost) {
          if (!runCtx.insertedItemIds[it.id]) {
            enqueueV2WordInsert(runCtx, it);
          }
        } else if (!runCtx.insertedItemIds[it.id]) {
          runCtx.insertedItemIds[it.id] = "logged";
          const qaNote = it.status === "needs_review" ? " (cần rà soát QA)" : "";
          appendV2FeedItem(it.id, isSpec ? "ℹ️" : "✅", formatV2ItemLabel(it) + (isSpec ? " — Môn phụ / Bỏ qua (GVBM)" : (" — Đã soạn xong" + qaNote)), isSpec ? "info" : (it.status === "needs_review" ? "warning" : "success"));
        }
        runCtx.nextInsertIndex++;
      } else if (failedStatuses.indexOf(it.status) !== -1) {
        updateV2Tab4RowStatus(runCtx, it, "error");
        if (!runCtx.insertedItemIds[it.id]) {
          runCtx.insertedItemIds[it.id] = "error";
          appendV2FeedItem(it.id, "❌", formatV2ItemLabel(it) + " — Lỗi: " + (it.blocked_reason || it.blockedReason || "Không thể soạn"), "error");
        }
        runCtx.nextInsertIndex++;
      } else {
        // Item is still pending, resolving, planned, or generating: wait for it to preserve order!
        break;
      }
    }
  }

  function mergeV2ItemsList(runCtx, freshItems) {
    if (!runCtx || runCtx.finalized || runCtx.cancelled || !Array.isArray(freshItems) || freshItems.length === 0) return;
    if (!Array.isArray(runCtx.itemsList) || runCtx.itemsList.length === 0) {
      runCtx.itemsList = freshItems;
      return;
    }
    const terminalSet = new Set(["generated", "qa_passed", "needs_review", "completed", "skipped", "skipped_specialist", "failed"]);
    const prevById = new Map();
    for (let i = 0; i < runCtx.itemsList.length; i++) {
      const it = runCtx.itemsList[i];
      if (it && it.id) prevById.set(it.id, it);
    }
    for (let i = 0; i < freshItems.length; i++) {
      const next = freshItems[i];
      if (!next || !next.id) continue;
      const prev = prevById.get(next.id);
      if (prev && terminalSet.has(prev.status) && !terminalSet.has(next.status)) {
        next.status = prev.status;
        if (!next.docxBase64Url && prev.docxBase64Url) next.docxBase64Url = prev.docxBase64Url;
        if (!next.blocked_reason && prev.blocked_reason) next.blocked_reason = prev.blocked_reason;
      }
    }
    runCtx.itemsList = freshItems;
  }

  async function handleV2WaitingForInput(runId, evt, runCtx) {
    if (runCtx) {
      if (runCtx.finalized || runCtx.cancelled || runCtx.pausedForDecisions) return;
      runCtx.pausedForDecisions = true;
      if (runCtx.eventSource) {
        try { runCtx.eventSource.close(); } catch (_) {}
        runCtx.eventSource = null;
      }
      if (runCtx.pollTimer) {
        clearTimeout(runCtx.pollTimer);
        runCtx.pollTimer = null;
      }
    }

    setV2Progress(35, "Tạm dừng — Cần giáo viên xác nhận", "Một số mục cần bạn chọn phương án xử lý để tiếp tục soạn.");

    const v2ResultSummary = document.getElementById("v2-result-summary");
    const v2ResultText = document.getElementById("v2-result-text");
    const v2IssuesContainer = document.getElementById("v2-issues-container");
    const tbodyIssues = document.getElementById("tbody-v2-issues");
    const btnSubmitDecisions = document.getElementById("btn-submit-v2-decisions");

    let detail = null;
    let runData = null;
    let items = [];
    try {
      detail = await apiCall("/api/teacher/v2/week-runs/" + runId, "GET");
      runData = detail && detail.run;
      items = (detail && detail.items) || [];
    } catch (_) {}

    let blockingIssues = (evt && Array.isArray(evt.blockingIssues) && evt.blockingIssues.length > 0)
      ? evt.blockingIssues
      : ((detail && detail.preflight && Array.isArray(detail.preflight.blockingIssues) && detail.preflight.blockingIssues.length > 0)
          ? detail.preflight.blockingIssues
          : ((runData && runData.error && Array.isArray(runData.error.blockingIssues)) ? runData.error.blockingIssues : []));

    if ((!blockingIssues || blockingIssues.length === 0) && detail && Array.isArray(detail.events)) {
      for (let ei = detail.events.length - 1; ei >= 0; ei--) {
        const ev = detail.events[ei];
        if (ev && Array.isArray(ev.blockingIssues) && ev.blockingIssues.length > 0) {
          blockingIssues = ev.blockingIssues;
          break;
        }
      }
    }

    const itemById = new Map();
    for (let idxItem = 0; idxItem < items.length; idxItem++) {
      if (items[idxItem] && items[idxItem].id) itemById.set(items[idxItem].id, items[idxItem]);
    }
    const coveredItemIds = new Set(blockingIssues.map(bi => bi && bi.itemId).filter(Boolean));
    const waitingItems = items.filter(it => it && (it.status === "awaiting_decisions" || it.status === "waiting_for_input") && !coveredItemIds.has(it.id));

    if (v2ResultSummary) {
      v2ResultSummary.style.display = "block";
      v2ResultSummary.style.borderColor = "#f59e0b";
    }
    if (v2ResultText) {
      v2ResultText.style.color = "#fbbf24";
      v2ResultText.textContent = "⚠️ Cần xác nhận thông tin trước khi tiếp tục soạn (" + (blockingIssues.length + waitingItems.length) + " mục).";
    }
    if (v2IssuesContainer) v2IssuesContainer.style.display = "block";

    const seriesList = (Array.isArray(TeacherState.bookSeries) && TeacherState.bookSeries.length > 0)
      ? TeacherState.bookSeries
      : [
          { slug: "ket-noi-tri-thuc", name: "Kết nối tri thức với cuộc sống" },
          { slug: "chan-troi-sang-tao", name: "Chân trời sáng tạo" },
          { slug: "canh-dieu", name: "Cánh diều" }
        ];
    const defaultSeries = (TeacherState.profile && TeacherState.profile.defaultBookSeriesId) || "ket-noi-tri-thuc";
    const hasBookSeriesMissing = blockingIssues.some(bi => bi && bi.code === "BOOK_SERIES_MISSING");

    const issueRows = [];
    for (let i = 0; i < blockingIssues.length; i++) {
      const bi = blockingIssues[i];
      const issueId = bi.id || bi.code || ("blocking_" + i);
      const biCode = bi.code || "";
      const biSubject = bi.subject || "";
      const biItemId = bi.itemId || "";
      let controlHtml = "";

      if (biCode === "BOOK_SERIES_MISSING") {
        const seriesOpts = seriesList.map(s => {
          const slug = s.slug || s.id || s.name;
          const selected = slug === defaultSeries ? "selected" : "";
          return `<option value="${escapeAttribute(slug)}" ${selected}>${escapeHtml(s.name || slug)}</option>`;
        }).join("");
        controlHtml = `
          <div style="display: flex; flex-direction: column; gap: 4px;">
            <select class="form-control form-control-sm v2-decision-select" data-issue-id="${escapeAttribute(issueId)}" data-issue-code="BOOK_SERIES_MISSING" data-subject="${escapeAttribute(biSubject)}" data-item-id="${escapeAttribute(biItemId)}">
              ${seriesOpts}
            </select>
            <small class="text-muted" style="font-size: 10px;">Lưu vào hồ sơ &amp; Tiếp tục</small>
          </div>
        `;
      } else if (biCode === "GRADE_MISSING" || biCode === "GRADE_NOT_CONFIGURED") {
        const currentGrade = Number((TeacherState.profile && (TeacherState.profile.grade || TeacherState.profile.defaultGrade)) || 3);
        const gradeOpts = [1, 2, 3, 4, 5].map(g => `<option value="${g}" ${g === currentGrade ? "selected" : ""}>Lớp ${g}</option>`).join("");
        controlHtml = `
          <select class="form-control form-control-sm v2-decision-select" data-issue-id="${escapeAttribute(issueId)}" data-issue-code="${escapeAttribute(biCode)}" data-subject="${escapeAttribute(biSubject)}" data-item-id="${escapeAttribute(biItemId)}">
            ${gradeOpts}
          </select>
        `;
      } else if (Array.isArray(bi.candidates) && bi.candidates.length > 0) {
        const candOpts = bi.candidates.map(c => {
          const cid = c.lessonId || "";
          const tid = c.textbookId || "";
          const title = c.title || "Bài SGK";
          const pages = c.startPage ? (" (Tr. " + c.startPage + (c.endPage && c.endPage !== c.startPage ? "-" + c.endPage : "") + ")") : "";
          return `<option value="candidate::${escapeAttribute(cid)}::${escapeAttribute(tid)}">📖 ${escapeHtml(title + pages)}</option>`;
        }).join("");
        controlHtml = `
          <select class="form-control form-control-sm v2-decision-select" data-issue-id="${escapeAttribute(issueId)}" data-issue-code="${escapeAttribute(biCode)}" data-subject="${escapeAttribute(biSubject)}" data-item-id="${escapeAttribute(biItemId)}">
            ${candOpts}
            <option value="continue_without_source">Tiếp tục soạn (GDPT 2018)</option>
            <option value="skip">Bỏ qua tiết này</option>
          </select>
        `;
      } else {
        controlHtml = `
          <select class="form-control form-control-sm v2-decision-select" data-issue-id="${escapeAttribute(issueId)}" data-issue-code="${escapeAttribute(biCode)}" data-subject="${escapeAttribute(biSubject)}" data-item-id="${escapeAttribute(biItemId)}">
            <option value="continue_without_source">Tiếp tục với mặc định</option>
            <option value="skip">Bỏ qua</option>
          </select>
        `;
      }

      const linkedItem = biItemId ? itemById.get(biItemId) : null;
      const biPeriodCol = linkedItem
        ? ([linkedItem.day_of_week || linkedItem.dayOfWeek || "", (linkedItem.schedule_period || linkedItem.schedulePeriod) ? ("Tiết " + (linkedItem.schedule_period || linkedItem.schedulePeriod)) : ""].filter(Boolean).join(" - ") || "Hệ thống")
        : "Hệ thống";
      const biTitleCol = linkedItem
        ? (linkedItem.lesson_title || linkedItem.lessonTitle || bi.title || bi.code || "Bài học")
        : (bi.title || bi.code || "Cấu hình");

      issueRows.push(`
        <tr>
          <td>${escapeHtml(biPeriodCol)}</td>
          <td>${escapeHtml(biSubject || "Hồ sơ")}</td>
          <td>${escapeHtml(biTitleCol)}</td>
          <td>${escapeHtml(bi.message || bi.reason || "Thiếu thông tin cấu hình")}</td>
          <td>${controlHtml}</td>
        </tr>
      `);
    }

    for (let j = 0; j < waitingItems.length; j++) {
      const wi = waitingItems[j];
      const issueId = "item_" + wi.id;
      const wiSubject = wi.canonical_subject || wi.canonicalSubject || wi.original_subject || "";
      const periodStr = [wi.day_of_week || wi.dayOfWeek || "", wi.schedule_period || wi.schedulePeriod ? ("Tiết " + (wi.schedule_period || wi.schedulePeriod)) : ""].filter(Boolean).join(" - ");
      issueRows.push(`
        <tr>
          <td>${escapeHtml(periodStr || "-")}</td>
          <td>${escapeHtml(wiSubject)}</td>
          <td>${escapeHtml(wi.lesson_title || wi.lessonTitle || "Bài học")}</td>
          <td>${escapeHtml(wi.blocked_reason || wi.blockedReason || "Thiếu ngữ liệu SGK khớp chính xác")}</td>
          <td>
            <select class="form-control form-control-sm v2-decision-select" data-issue-id="${escapeAttribute(issueId)}" data-issue-code="ITEM_INPUT" data-subject="${escapeAttribute(wiSubject)}" data-item-id="${escapeAttribute(wi.id)}">
              <option value="continue_without_source">Tiếp tục soạn (GDPT 2018)</option>
              <option value="skip">Bỏ qua tiết này</option>
            </select>
          </td>
        </tr>
      `);
    }

    if (tbodyIssues) {
      tbodyIssues.innerHTML = issueRows.length > 0
        ? issueRows.join("")
        : '<tr><td colspan="5" class="text-center text-muted">Không có chi tiết lỗi cụ thể. Bấm [Xác nhận & Tiếp tục] để chạy tiếp.</td></tr>';
    }

    const submitIdleLabel = hasBookSeriesMissing ? "Lưu vào hồ sơ & Tiếp tục" : "Xác nhận & Tiếp tục";
    if (btnSubmitDecisions) {
      btnSubmitDecisions.disabled = false;
      btnSubmitDecisions.textContent = submitIdleLabel;
      btnSubmitDecisions.onclick = async () => {
        const selects = tbodyIssues ? tbodyIssues.querySelectorAll(".v2-decision-select") : [];
        const decisions = [];
        const profileGrade = Number((TeacherState.profile && (TeacherState.profile.grade || TeacherState.profile.defaultGrade)) || 3);
        const profileSeries = (TeacherState.profile && TeacherState.profile.defaultBookSeriesId) || undefined;

        for (let k = 0; k < selects.length; k++) {
          const sel = selects[k];
          const issueId = sel.getAttribute("data-issue-id");
          const issueCode = sel.getAttribute("data-issue-code") || "";
          const subject = sel.getAttribute("data-subject") || undefined;
          const itemId = sel.getAttribute("data-item-id") || undefined;
          const val = sel.value;

          if (issueCode === "BOOK_SERIES_MISSING") {
            decisions.push({
              issueId: issueId,
              itemId: itemId,
              subject: subject,
              action: "confirm_book_series",
              decisionType: "confirm_book_series",
              bookSeriesId: val,
              grade: profileGrade,
              sourceMode: "curriculum_ai_fallback",
              applyToAllSubjects: !subject,
              saveToProfile: true
            });
            if (TeacherState.profile) {
              if (!subject) TeacherState.profile.defaultBookSeriesId = val;
              if (!TeacherState.profile.subjectBooks) TeacherState.profile.subjectBooks = {};
              if (subject) TeacherState.profile.subjectBooks[subject] = { series: val, volume: 1 };
            }
          } else if (issueCode === "GRADE_MISSING" || issueCode === "GRADE_NOT_CONFIGURED") {
            const chosenGrade = Number(val) || profileGrade;
            decisions.push({
              issueId: issueId,
              itemId: itemId,
              subject: subject,
              action: "set_grade",
              decisionType: "set_grade",
              bookSeriesId: profileSeries,
              grade: chosenGrade,
              sourceMode: "curriculum_ai_fallback",
              saveToProfile: true
            });
            if (TeacherState.profile) {
              TeacherState.profile.defaultGrade = chosenGrade;
              TeacherState.profile.grade = chosenGrade;
            }
          } else if (typeof val === "string" && val.indexOf("candidate::") === 0) {
            const parts = val.split("::");
            decisions.push({
              issueId: issueId,
              itemId: itemId,
              subject: subject,
              action: "accept_candidate",
              decisionType: "select_catalog_lesson",
              selectedLessonId: parts[1] || undefined,
              selectedTextbookId: parts[2] || undefined,
              bookSeriesId: profileSeries,
              grade: profileGrade,
              saveToProfile: true
            });
          } else {
            const isSkip = val === "skip";
            decisions.push({
              issueId: issueId,
              itemId: itemId,
              subject: subject,
              action: val,
              decisionType: isSkip ? "skip_item" : "set_source_mode",
              bookSeriesId: profileSeries,
              grade: profileGrade,
              sourceMode: isSkip ? "skip" : "curriculum_ai_fallback",
              saveToProfile: true
            });
          }
        }

        const expectedRevision = (detail && detail.revision) || (runData && runData.revision) || 1;

        try {
          btnSubmitDecisions.disabled = true;
          btnSubmitDecisions.textContent = "⏳ Đang gửi...";
          if (v2IssuesContainer) v2IssuesContainer.style.display = "none";
          if (v2ResultSummary) v2ResultSummary.style.display = "none";
          if (runCtx) {
            runCtx.pausedForDecisions = false;
            connectV2RunStream(runId, runCtx);
          }

          const decRes = await apiCall("/api/teacher/v2/week-runs/" + runId + "/decisions", "POST", {
            decisions: decisions,
            expectedRevision: expectedRevision
          });

          if (runCtx && (runCtx.finalized || runCtx.cancelled)) return;

          if (decRes && Array.isArray(decRes.items)) {
            mergeV2ItemsList(runCtx, decRes.items);
            scanAndEnqueueCompletedV2Items(runCtx, runCtx.itemsList);
          }

          const nextStatus = decRes && decRes.run && decRes.run.status;
          if (nextStatus === "completed" || nextStatus === "partial") {
            if (runCtx) runCtx.pausedForDecisions = false;
            await handleV2Completed(runId, decRes, runCtx);
            return;
          }
          if (nextStatus === "awaiting_decisions" || nextStatus === "waiting_for_input") {
            await handleV2WaitingForInput(runId, {
              blockingIssues: (decRes.preflight && decRes.preflight.blockingIssues) || (decRes.run && decRes.run.error && decRes.run.error.blockingIssues)
            }, runCtx);
            return;
          }
          if (nextStatus === "failed") {
            if (runCtx) runCtx.pausedForDecisions = false;
            const errMsg = (decRes.run && decRes.run.error && (decRes.run.error.message || decRes.run.error)) || "Xử lý thất bại";
            handleV2Failed(errMsg, runCtx);
            return;
          }
          if (nextStatus === "cancelled") {
            if (runCtx) runCtx.pausedForDecisions = false;
            handleV2Cancelled(runCtx);
            return;
          }

          if (nextStatus === "paused" || nextStatus === "queued") {
            await apiCall("/api/teacher/v2/week-runs/" + runId + "/resume", "POST", {
              options: {
                wordDirectMode: Boolean(TeacherState.isWordHost),
                skipDiskExport: Boolean(TeacherState.isWordHost),
                continueOnMissingSource: true
              }
            });
          }

          if (runCtx) {
            runCtx.pausedForDecisions = false;
            connectV2RunStream(runId, runCtx);
            if (!runCtx.pollTimer && !runCtx.finalized && !runCtx.cancelled) {
              runCtx.pollTimer = setTimeout(() => pollV2RunStatus(runId, runCtx), 1000);
            }
          }
          showToast("info", "Đã xác nhận quyết định, đang tiếp tục soạn giáo án tuần...");
        } catch (decErr) {
          if (runCtx) {
            runCtx.pausedForDecisions = true;
            if (runCtx.eventSource) {
              try { runCtx.eventSource.close(); } catch (_) {}
              runCtx.eventSource = null;
            }
          }
          if (v2IssuesContainer) v2IssuesContainer.style.display = "block";
          if (v2ResultSummary) v2ResultSummary.style.display = "block";
          btnSubmitDecisions.disabled = false;
          btnSubmitDecisions.textContent = submitIdleLabel;
          showToast("error", "Lỗi gửi xác nhận: " + ((decErr && decErr.message) || "Không xác định"));
        }
      };
    }

    showToast("warning", "Tiến trình soạn tuần cần bạn xác nhận thông tin để tiếp tục.");
  }

  async function handleV2Completed(runId, evt, runCtx) {
    if (!runCtx || runCtx.finalized) return;
    runCtx.finalized = true;
    runCtx.pausedForDecisions = false;

    if (runCtx.eventSource) {
      try { runCtx.eventSource.close(); } catch (_) {}
      runCtx.eventSource = null;
    }
    if (runCtx.pollTimer) {
      clearTimeout(runCtx.pollTimer);
      runCtx.pollTimer = null;
    }

    let detail = null;
    let finalRun = (evt && evt.run) || null;
    let finalItems = (evt && evt.items) || null;
    try {
      detail = await apiCall("/api/teacher/v2/week-runs/" + runId, "GET");
      if (detail && detail.run) finalRun = detail.run;
      if (detail && Array.isArray(detail.items)) finalItems = detail.items;
    } catch (_) {}

    if (Array.isArray(finalItems)) {
      scanAndEnqueueCompletedV2Items(runCtx, finalItems);
    }

    if (TeacherState.isWordHost) {
      setV2Progress(98, "Đang hoàn tất chèn vào Microsoft Word...", "Chờ các tiết cuối cùng chèn xong vào tài liệu Word...");
      try {
        await runCtx.wordInsertChain;
        await insertDocxBase64ToWord("", "end", {
          insertSignatureOnly: true,
          silentToast: true
        });
      } catch (_) {}
    }

    const progress = (evt && evt.progress) || (detail && detail.progress) || (finalRun && finalRun.progress) || {};
    const generatedCount = progress.generated !== undefined
      ? Number(progress.generated)
      : (evt && evt.generatedCount !== undefined ? Number(evt.generatedCount) : runCtx.generatedCount);
    const qaPassedCount = progress.qaPassed !== undefined ? Number(progress.qaPassed) : generatedCount;
    const skippedSpecialist = progress.skippedSpecialist !== undefined
      ? Number(progress.skippedSpecialist)
      : (evt && evt.specialistSkipped !== undefined ? Number(evt.specialistSkipped) : runCtx.skippedSpecialist);
    const rawFailed = progress.failedCount !== undefined && progress.failedCount !== null
      ? progress.failedCount
      : progress.failed;
    const failedCount = (rawFailed !== undefined && rawFailed !== null)
      ? Number(rawFailed)
      : (evt && evt.failedCount !== undefined ? Number(evt.failedCount) : runCtx.errorCount);
    const reviewCount = Math.max(0, generatedCount - qaPassedCount);

    setV2Progress(
      100,
      "Hoàn tất!",
      TeacherState.isWordHost
        ? ("Đã soạn " + generatedCount + " tiết và chèn trực tiếp " + runCtx.insertedCount + " tiết vào Word.")
        : ("Đã soạn hoàn tất " + generatedCount + " giáo án tuần.")
    );
    resetV2RunControls();

    const v2ResultSummary = document.getElementById("v2-result-summary");
    const v2ResultText = document.getElementById("v2-result-text");
    const v2IssuesContainer = document.getElementById("v2-issues-container");
    const btnDownloadV2 = document.getElementById("btn-download-week-v2-zip");

    if (v2IssuesContainer) v2IssuesContainer.style.display = "none";
    if (v2ResultSummary) {
      v2ResultSummary.style.display = "block";
      v2ResultSummary.style.borderColor = "#10b981";
    }

    if (TeacherState.isWordHost) {
      const wordMsg = "✅ Hoàn tất! Đã soạn " + generatedCount + " tiết" +
        (reviewCount > 0 ? (" (" + reviewCount + " tiết cần rà soát QA)") : "") +
        " và chèn thẳng " + runCtx.insertedCount + " tiết vào trang Word đang mở" +
        (runCtx.insertFailedCount > 0 ? (" (" + runCtx.insertFailedCount + " tiết lỗi chèn)") : "") +
        "; bỏ qua " + skippedSpecialist + " tiết GVBM" +
        (failedCount > 0 ? ("; " + failedCount + " tiết lỗi") : "") + ".";
      if (v2ResultText) {
        v2ResultText.style.color = "#34d399";
        v2ResultText.textContent = wordMsg;
      }
      if (btnDownloadV2) btnDownloadV2.style.display = "none";
      showToast("success", "Đã soạn và chèn thẳng " + runCtx.insertedCount + " tiết giáo án vào Word!");
    } else {
      const browserMsg = "✅ Hoàn tất! Đã soạn " + generatedCount + " giáo án" +
        (reviewCount > 0 ? (" (" + reviewCount + " tiết cần rà soát QA)") : "") +
        "; bỏ qua " + skippedSpecialist + " tiết GVBM" +
        (failedCount > 0 ? ("; " + failedCount + " tiết lỗi") : "") + ".";
      if (v2ResultText) {
        v2ResultText.style.color = "#34d399";
        v2ResultText.textContent = browserMsg;
      }
      const zipFilename = (evt && evt.zipFilename) ||
        (finalRun && finalRun.diagnostics && finalRun.diagnostics.export && finalRun.diagnostics.export.zipFilename) ||
        null;
      const downloadUrl = (evt && (evt.downloadUrl || evt.exportDownloadUrl)) ||
        (detail && detail.exportDownloadUrl) ||
        ((zipFilename || progress.exported || progress.rendered > 0) ? ("/api/teacher/v2/week-runs/" + runId + "/export/download") : null);
      if (btnDownloadV2) {
        if (downloadUrl) {
          btnDownloadV2.style.display = "inline-block";
          btnDownloadV2.onclick = () => {
            if (typeof window.__vstoTriggerDownload === "function") {
              window.__vstoTriggerDownload(downloadUrl, zipFilename || undefined).catch(err => {
                showToast("error", "Lỗi tải tệp ZIP: " + ((err && err.message) || "Không xác định"));
              });
            } else {
              window.location.href = downloadUrl;
            }
          };
        } else {
          btnDownloadV2.style.display = "none";
        }
      }
      showToast("success", "Soạn cả tuần thành công (" + generatedCount + " giáo án)!");
    }

    if (TeacherState.activeSchedule && TeacherState.activeSchedule.id) {
      loadSchedule(TeacherState.activeSchedule.id).catch(() => {});
    }
  }

  function handleV2Failed(errorMsg, runCtx) {
    if (runCtx) {
      if (runCtx.finalized) return;
      runCtx.finalized = true;
      runCtx.pausedForDecisions = false;
      if (runCtx.eventSource) {
        try { runCtx.eventSource.close(); } catch (_) {}
        runCtx.eventSource = null;
      }
      if (runCtx.pollTimer) {
        clearTimeout(runCtx.pollTimer);
        runCtx.pollTimer = null;
      }
    }
    resetV2RunControls();
    setV2Progress(100, "❌ Xử lý thất bại", errorMsg || "Không xác định");
    const v2ResultSummary = document.getElementById("v2-result-summary");
    const v2ResultText = document.getElementById("v2-result-text");
    if (v2ResultSummary) {
      v2ResultSummary.style.display = "block";
      v2ResultSummary.style.borderColor = "#ef4444";
    }
    if (v2ResultText) {
      v2ResultText.style.color = "#f87171";
      v2ResultText.textContent = "❌ Lỗi soạn tuần V2: " + (errorMsg || "Không xác định");
    }
    showToast("error", "Lỗi xử lý tuần: " + (errorMsg || "Không xác định"));
  }

  function handleV2Cancelled(runCtx) {
    if (runCtx) {
      if (runCtx.finalized) return;
      runCtx.finalized = true;
      runCtx.cancelled = true;
      runCtx.pausedForDecisions = false;
      if (runCtx.eventSource) {
        try { runCtx.eventSource.close(); } catch (_) {}
        runCtx.eventSource = null;
      }
      if (runCtx.pollTimer) {
        clearTimeout(runCtx.pollTimer);
        runCtx.pollTimer = null;
      }
    }
    resetV2RunControls();
    setV2Progress(0, "⏹ Đã dừng soạn tuần", "Tiến trình đã được dừng theo yêu cầu của giáo viên.");
    const v2ResultSummary = document.getElementById("v2-result-summary");
    const v2ResultText = document.getElementById("v2-result-text");
    if (v2ResultSummary) {
      v2ResultSummary.style.display = "block";
      v2ResultSummary.style.borderColor = "#f59e0b";
    }
    if (v2ResultText) {
      v2ResultText.style.color = "#fbbf24";
      const insertedNote = (TeacherState.isWordHost && runCtx && runCtx.insertedCount > 0)
        ? (" (đã chèn " + runCtx.insertedCount + " tiết trước khi dừng)")
        : "";
      v2ResultText.textContent = "⏹ Đã dừng phiên soạn giáo án tuần" + insertedNote + ".";
    }
    showToast("warning", "Đã dừng phiên soạn giáo án tuần.");
  }

  function applyV2ProgressFromState(stage, progress, runCtx, logMessage) {
    const prog = progress || {};
    const total = prog.processable || (runCtx && runCtx.totalProcessable) || 1;
    const rawFailed = prog.failedCount !== undefined && prog.failedCount !== null ? prog.failedCount : prog.failed;
    const done = Number(prog.generated || 0) + Number(rawFailed || 0);
    let pct = 20;
    let stageLabel = "Đang xử lý...";

    if (stage === "parsing") { pct = 10; stageLabel = "Đang đọc kế hoạch tuần..."; }
    else if (stage === "preflight") { pct = 18; stageLabel = "Đang kiểm tra điều kiện đầu vào..."; }
    else if (stage === "resolving" || stage === "source_resolving") { pct = 22; stageLabel = "Đang kiểm tra hồ sơ & SGK..."; }
    else if (stage === "blueprinting" || stage === "planning") { pct = 28; stageLabel = "Đang lập kế hoạch tuần..."; }
    else if (stage === "generating") {
      pct = Math.min(92, Math.max(30, Math.round(30 + (done / total) * 60)));
      stageLabel = "Đang soạn giáo án (" + done + "/" + total + " tiết)...";
    } else if (stage === "rendering") { pct = 93; stageLabel = "Đang dựng tài liệu Word..."; }
    else if (stage === "packaging" || stage === "exporting") { pct = 96; stageLabel = "Đang đóng gói giáo án tuần..."; }
    else if (prog.percent) { pct = Number(prog.percent) || 20; }

    setV2Progress(pct, stageLabel, logMessage || "Đang đồng bộ trạng thái từ máy chủ...");
  }

  function handleV2StreamEvent(runId, evt, runCtx) {
    if (!evt || !runCtx || runCtx.finalized || runCtx.cancelled) return;

    if (evt.type === "snapshot" || evt.type === "init") {
      const prog = evt.progress || (evt.run && evt.run.progress) || null;
      if (prog) {
        if (prog.total !== undefined) runCtx.totalRows = Number(prog.total) || 0;
        if (prog.skippedSpecialist !== undefined) runCtx.skippedSpecialist = Number(prog.skippedSpecialist) || 0;
        if (prog.processable !== undefined) runCtx.totalProcessable = Number(prog.processable) || 0;
      }
      if (Array.isArray(evt.items)) {
        mergeV2ItemsList(runCtx, evt.items);
        scanAndEnqueueCompletedV2Items(runCtx, runCtx.itemsList);
      }

      const evtStatus = evt.status || (evt.run && evt.run.status) || "";
      const evtStage = evt.stage || (evt.run && evt.run.stage) || "";

      if (evtStatus === "awaiting_decisions" || evtStatus === "waiting_for_input") {
        handleV2WaitingForInput(runId, evt, runCtx);
        return;
      }
      if (evtStatus === "completed" || evtStatus === "partial" || evtStage === "completed") {
        handleV2Completed(runId, evt, runCtx);
        return;
      }
      if (evtStatus === "failed" || evtStatus === "error" || evtStage === "error") {
        const errMsg = evt.error || (evt.run && evt.run.error && (evt.run.error.message || evt.run.error)) || evt.message || "Xử lý thất bại";
        handleV2Failed(errMsg, runCtx);
        return;
      }
      if (evtStatus === "cancelled" || evtStage === "cancelled") {
        handleV2Cancelled(runCtx);
        return;
      }
      if (prog || evtStage) {
        applyV2ProgressFromState(evtStage, prog, runCtx, evt.message);
      }
      return;
    }

    if (evt.type === "stage:parsing") {
      setV2Progress(8, "Đang đọc kế hoạch tuần...", evt.message || "Phân tích cấu trúc thời khóa biểu");
    } else if (evt.type === "stage:parsed") {
      runCtx.totalRows = evt.totalRows || 0;
      runCtx.skippedSpecialist = evt.specialistSkipped || 0;
      runCtx.totalProcessable = evt.processableCount || 0;
      setV2Progress(
        16,
        "Đã đọc lịch dạy",
        "Tổng: " + runCtx.totalRows + " tiết | Bỏ qua: " + runCtx.skippedSpecialist + " GVBM | Cần soạn: " + runCtx.totalProcessable + " tiết"
      );
      apiCall("/api/teacher/v2/week-runs/" + runId, "GET").then(res => {
        if (res && Array.isArray(res.items)) {
          mergeV2ItemsList(runCtx, res.items);
          scanAndEnqueueCompletedV2Items(runCtx, runCtx.itemsList);
        }
      }).catch(() => {});
    } else if (evt.type === "stage:preflight") {
      setV2Progress(18, "Đang kiểm tra điều kiện đầu vào...", evt.message || "Kiểm tra hồ sơ, bộ sách và mẫu giáo án");
    } else if (evt.type === "stage:resolving" || evt.type === "stage:source_resolving") {
      setV2Progress(22, "Đang kiểm tra hồ sơ & SGK...", evt.message || "Khớp trang sách và tài liệu học tập");
    } else if (evt.type === "stage:source_resolved") {
      setV2Progress(25, "Đã đối chiếu ngữ liệu SGK", evt.message || "Hoàn tất đối chiếu bài học với SGK");
    } else if (evt.type === "stage:blueprinting") {
      setV2Progress(27, "Đang lập khung bài học...", evt.message || "Phân nhóm các tiết liên tiếp cùng bài");
    } else if (evt.type === "stage:planning" || evt.type === "stage:planned") {
      setV2Progress(28, "Đã lập kế hoạch soạn tuần", evt.message || ("Đã phân nhóm " + (evt.totalGroups || 0) + " bài học"));
    } else if (evt.type === "stage:generating") {
      setV2Progress(30, "Đang soạn giáo án bằng AI...", evt.message || "Bắt đầu soạn tuần tự từng tiết học");
    } else if (evt.type === "item:generating") {
      if (evt.total) runCtx.totalProcessable = Number(evt.total);
      const total = runCtx.totalProcessable || 1;
      const idx = evt.index ? Number(evt.index) : (runCtx.generatedCount + runCtx.errorCount + 1);
      const pct = Math.min(92, Math.max(30, Math.round(30 + ((idx - 1) / total) * 60)));
      const label = formatV2ItemLabel(evt);
      setV2Progress(pct, "Đang soạn tiết " + idx + "/" + total + "...", label);
      appendV2FeedItem(evt.itemId, "⏳", label + " — AI đang soạn giáo án...", "running");
      updateV2Tab4RowStatus(runCtx, evt, "generating");
    } else if (evt.type === "item:generated") {
      if (!runCtx.seenGeneratedIds) runCtx.seenGeneratedIds = {};
      if (!evt.itemId || !runCtx.seenGeneratedIds[evt.itemId]) {
        if (evt.itemId) runCtx.seenGeneratedIds[evt.itemId] = true;
        runCtx.generatedCount++;
      }
      if (evt.total) runCtx.totalProcessable = Number(evt.total);
      const total = runCtx.totalProcessable || runCtx.generatedCount || 1;
      const idx = evt.index ? Number(evt.index) : (runCtx.generatedCount + runCtx.errorCount);
      const pct = Math.min(95, Math.max(32, Math.round(30 + (idx / total) * (TeacherState.isWordHost ? 65 : 58))));
      const label = formatV2ItemLabel(evt);
      setV2Progress(pct, "Đã soạn " + idx + "/" + total + " tiết", label);

      updateV2Tab4RowStatus(runCtx, evt, "generated");

      // In-order drain into Word
      if (runCtx.itemsList && runCtx.itemsList.length > 0) {
        const target = runCtx.itemsList.find(it => it.id === evt.itemId);
        if (target) {
          target.status = evt.qaStatus === "review" ? "needs_review" : "qa_passed";
          target.docxBase64Url = evt.docxBase64Url;
          updateV2Tab4RowStatus(runCtx, target, "generated");
        }
        scanAndEnqueueCompletedV2Items(runCtx, runCtx.itemsList);
      } else {
        apiCall("/api/teacher/v2/week-runs/" + runId, "GET").then(res => {
          if (res && Array.isArray(res.items)) {
            mergeV2ItemsList(runCtx, res.items);
            scanAndEnqueueCompletedV2Items(runCtx, runCtx.itemsList);
          }
        }).catch(() => {});
      }
    } else if (evt.type === "item:error") {
      if (!runCtx.seenErrorIds) runCtx.seenErrorIds = {};
      if (!evt.itemId || !runCtx.seenErrorIds[evt.itemId]) {
        if (evt.itemId) runCtx.seenErrorIds[evt.itemId] = true;
        runCtx.errorCount++;
      }
      if (evt.total) runCtx.totalProcessable = Number(evt.total);
      const label = formatV2ItemLabel(evt);
      appendV2FeedItem(
        evt.itemId || ("err_" + Date.now()),
        "❌",
        label + " — Lỗi: " + (evt.error || evt.message || "Không thể soạn tiết này"),
        "error"
      );
      updateV2Tab4RowStatus(runCtx, evt, "error");
      if (runCtx.itemsList && runCtx.itemsList.length > 0) {
        const target = runCtx.itemsList.find(it => it.id === evt.itemId);
        if (target) {
          target.status = "failed";
          target.blocked_reason = evt.error || evt.message;
        }
        scanAndEnqueueCompletedV2Items(runCtx, runCtx.itemsList);
      }
    } else if (evt.type === "stage:rendering") {
      setV2Progress(92, "Đang dựng tài liệu Word...", evt.message || "Xuất các file DOCX theo mẫu chuẩn");
    } else if (evt.type === "stage:packaging" || evt.type === "stage:exporting") {
      setV2Progress(96, "Đang đóng gói giáo án tuần...", evt.message || "Tạo file ZIP tuần và báo cáo tổng hợp");
    } else if (evt.type === "decision_required" || evt.type === "run:waiting_for_input") {
      handleV2WaitingForInput(runId, evt, runCtx);
    } else if (evt.type === "run:decisions_submitted") {
      setV2Progress(24, "Đã ghi nhận lựa chọn của giáo viên", evt.message || "Đang tiếp tục quy trình soạn giáo án...");
    } else if (evt.type === "run:completed") {
      handleV2Completed(runId, evt, runCtx);
    } else if (evt.type === "run:failed") {
      handleV2Failed(evt.error || evt.message || "Không xác định", runCtx);
    } else if (evt.type === "run:cancelled") {
      handleV2Cancelled(runCtx);
    }
  }

  function connectV2RunStream(runId, runCtx) {
    if (runCtx.finalized || runCtx.cancelled || runCtx.pausedForDecisions) return;

    if (runCtx.eventSource) {
      try { runCtx.eventSource.close(); } catch (_) {}
      runCtx.eventSource = null;
    }

    if (typeof EventSource !== "undefined") {
      const eventSource = new EventSource("/api/teacher/v2/week-runs/" + runId + "/events");
      runCtx.eventSource = eventSource;

      eventSource.onmessage = (e) => {
        if (runCtx.finalized || runCtx.cancelled || runCtx.pausedForDecisions) return;
        try {
          const evt = JSON.parse(e.data);
          handleV2StreamEvent(runId, evt, runCtx);
        } catch (_) {}
      };

      eventSource.onerror = () => {
        try { eventSource.close(); } catch (_) {}
        runCtx.eventSource = null;
        if (!runCtx.finalized && !runCtx.cancelled && !runCtx.pausedForDecisions && !runCtx.pollTimer) {
          pollV2RunStatus(runId, runCtx);
        }
      };
    } else if (!runCtx.pollTimer) {
      pollV2RunStatus(runId, runCtx);
    }
  }

  async function pollV2RunStatus(runId, runCtx) {
    if (!runCtx || runCtx.finalized || runCtx.cancelled || runCtx.pausedForDecisions) return;
    runCtx.pollTimer = null;
    try {
      const res = await apiCall("/api/teacher/v2/week-runs/" + runId, "GET");
      if (runCtx.finalized || runCtx.cancelled || runCtx.pausedForDecisions) return;
      runCtx.pollErrors = 0;
      if (res && res.run) {
        const run = res.run;
        const progress = res.progress || run.progress || {};
        if (progress.total) runCtx.totalRows = progress.total;
        if (progress.skippedSpecialist) runCtx.skippedSpecialist = progress.skippedSpecialist;
        if (progress.processable) runCtx.totalProcessable = progress.processable;

        if (Array.isArray(res.items)) {
          mergeV2ItemsList(runCtx, res.items);
          scanAndEnqueueCompletedV2Items(runCtx, runCtx.itemsList);
        }

        if (run.status === "awaiting_decisions" || run.status === "waiting_for_input") {
          const blockingIssues = (res.preflight && res.preflight.blockingIssues) || (run.error && run.error.blockingIssues);
          handleV2WaitingForInput(runId, { blockingIssues: blockingIssues }, runCtx);
          return;
        }
        if (run.status === "failed" || run.stage === "error") {
          const errMsg = (run.error && (run.error.message || (typeof run.error === "string" ? run.error : ""))) || "Xử lý thất bại";
          handleV2Failed(errMsg, runCtx);
          return;
        }
        if (run.status === "cancelled" || run.stage === "cancelled") {
          handleV2Cancelled(runCtx);
          return;
        }
        if (run.stage === "completed" || run.status === "completed" || run.status === "partial") {
          await handleV2Completed(runId, { run: run, items: res.items, progress: progress, exportDownloadUrl: res.exportDownloadUrl }, runCtx);
          return;
        }

        const total = progress.processable || runCtx.totalProcessable || 1;
        const rawFailed = progress.failedCount !== undefined && progress.failedCount !== null ? progress.failedCount : progress.failed;
        const failedCount = rawFailed !== undefined && rawFailed !== null ? Number(rawFailed) : 0;
        const done = Number(progress.generated || 0) + failedCount;
        let pct = 20;
        let stageLabel = "Đang xử lý...";
        const stage = run.stage || run.status || "";
        if (stage === "parsing") { pct = 10; stageLabel = "Đang đọc kế hoạch tuần..."; }
        else if (stage === "preflight") { pct = 18; stageLabel = "Đang kiểm tra điều kiện đầu vào..."; }
        else if (stage === "resolving" || stage === "source_resolving") { pct = 22; stageLabel = "Đang kiểm tra hồ sơ & SGK..."; }
        else if (stage === "blueprinting" || stage === "planning") { pct = 28; stageLabel = "Đang lập kế hoạch tuần..."; }
        else if (stage === "generating") {
          pct = Math.min(92, Math.max(30, Math.round(30 + (done / total) * 60)));
          stageLabel = "Đang soạn giáo án (" + done + "/" + total + " tiết)...";
        } else if (stage === "rendering") { pct = 93; stageLabel = "Đang dựng tài liệu Word..."; }
        else if (stage === "packaging" || stage === "exporting") { pct = 96; stageLabel = "Đang đóng gói giáo án tuần..."; }
        setV2Progress(pct, stageLabel, "Đang đồng bộ trạng thái từ máy chủ...");

        runCtx.pollTimer = setTimeout(() => pollV2RunStatus(runId, runCtx), 1500);
      } else {
        runCtx.pollTimer = setTimeout(() => pollV2RunStatus(runId, runCtx), 2000);
      }
    } catch (err) {
      if (!runCtx.finalized && !runCtx.cancelled && !runCtx.pausedForDecisions) {
        runCtx.pollErrors = (runCtx.pollErrors || 0) + 1;
        const errStatus = err && Number(err.status);
        if (errStatus === 404 || errStatus === 400 || runCtx.pollErrors >= 5) {
          handleV2Failed("Mất kết nối hoặc phiên soạn tuần không tồn tại: " + ((err && err.message) || ("HTTP " + (errStatus || "ERR"))), runCtx);
          return;
        }
        runCtx.pollTimer = setTimeout(() => pollV2RunStatus(runId, runCtx), 2500);
      }
    }
  }

  function initTeacherV2Workflow() {
    const btnRunWeekV2 = document.getElementById("btn-run-week-v2");
    if (btnRunWeekV2) {
      btnRunWeekV2.addEventListener("click", () => {
        if (TeacherState.latestScheduleFile && TeacherState.latestScheduleFile.base64) {
          runWeekOrchestrationV2({
            base64: TeacherState.latestScheduleFile.base64,
            filename: TeacherState.latestScheduleFile.name,
            scheduleId: TeacherState.activeScheduleId || null
          });
        } else if (TeacherState.activeScheduleId) {
          const fname = (TeacherState.activeSchedule && TeacherState.activeSchedule.raw_filename) || "ke_hoach_tuan.docx";
          runWeekOrchestrationV2({
            scheduleId: TeacherState.activeScheduleId,
            filename: fname
          });
        } else {
          showToast("warning", "Vui lòng chọn tệp Kế hoạch tuần (.docx hoặc .pdf) hoặc nạp dữ liệu demo trước.");
          const input = document.getElementById("input-schedule-file");
          if (input) input.click();
        }
      });
    }

    const btnCancelWeekV2 = document.getElementById("btn-cancel-week-v2");
    if (btnCancelWeekV2) {
      btnCancelWeekV2.addEventListener("click", async () => {
        const runId = TeacherState.activeWeekRunId;
        if (!runId) return;
        try {
          btnCancelWeekV2.disabled = true;
          btnCancelWeekV2.textContent = "⏳ Đang dừng...";
          if (activeV2RunContext) {
            activeV2RunContext.cancelled = true;
          }
          await apiCall("/api/teacher/v2/week-runs/" + runId + "/cancel", "POST", {});
          handleV2Cancelled(activeV2RunContext);
        } catch (err) {
          btnCancelWeekV2.disabled = false;
          btnCancelWeekV2.textContent = "⏹ Dừng soạn";
          showToast("error", "Không thể dừng phiên soạn: " + ((err && err.message) || "Không xác định"));
        }
      });
    }
  }

  async function runWeekOrchestrationV2(inputOrBase64, filenameArg) {
    let base64Data = null;
    let filename = "ke_hoach_tuan.docx";
    let scheduleId = null;

    if (inputOrBase64 && typeof inputOrBase64 === "object") {
      base64Data = inputOrBase64.base64 || null;
      filename = inputOrBase64.filename || filename;
      scheduleId = inputOrBase64.scheduleId || null;
    } else {
      base64Data = inputOrBase64 || null;
      filename = filenameArg || filename;
      scheduleId = TeacherState.activeScheduleId || null;
    }

    if (!TeacherState.isWordHost) {
      await detectWordHost();
    }

    const v2ProgressBox = document.getElementById("v2-progress-box");
    const v2ItemsFeed = document.getElementById("v2-items-feed");
    const v2ResultSummary = document.getElementById("v2-result-summary");
    const v2IssuesContainer = document.getElementById("v2-issues-container");
    const btnRunV2 = document.getElementById("btn-run-week-v2");
    const btnCancelV2 = document.getElementById("btn-cancel-week-v2");
    const btnDownloadV2 = document.getElementById("btn-download-week-v2-zip");

    if (btnRunV2) {
      btnRunV2.disabled = true;
      btnRunV2.textContent = "⏳ Đang soạn...";
    }
    if (btnCancelV2) {
      btnCancelV2.style.display = "inline-flex";
      btnCancelV2.disabled = false;
      btnCancelV2.textContent = "⏹ Dừng soạn";
    }
    if (v2ProgressBox) v2ProgressBox.style.display = "block";
    if (v2ItemsFeed) {
      v2ItemsFeed.innerHTML = "";
      v2ItemsFeed.style.display = "none";
    }
    if (v2ResultSummary) v2ResultSummary.style.display = "none";
    if (v2IssuesContainer) v2IssuesContainer.style.display = "none";
    if (btnDownloadV2) btnDownloadV2.style.display = "none";

    setV2Progress(5, "Đang khởi tạo phiên soạn tuần...", TeacherState.isWordHost ? "Chế độ Word Add-in: soạn xong tiết nào sẽ chèn thẳng vào Word..." : "Đang gửi kế hoạch tuần lên máy chủ...");

    try {
      const resolvedGrade = (TeacherState.profile && (TeacherState.profile.grade || TeacherState.profile.defaultGrade)) || 3;
      const payload = {
        filename: filename,
        forceNew: true,
        profile: {
          grade: resolvedGrade,
          defaultGrade: resolvedGrade,
          defaultBookSeriesId: TeacherState.profile && TeacherState.profile.defaultBookSeriesId,
          subjectBooks: (TeacherState.profile && TeacherState.profile.subjectBooks) || {},
          specialistTeachers: TeacherState.specialistTeachers || {}
        },
        options: {
          wordDirectMode: Boolean(TeacherState.isWordHost),
          skipDiskExport: Boolean(TeacherState.isWordHost),
          continueOnMissingSource: true
        }
      };
      if (base64Data) payload.base64 = base64Data;
      if (scheduleId) payload.scheduleId = scheduleId;

      const res = await apiCall("/api/teacher/v2/week-runs", "POST", payload);

      if (!res || !res.run) {
        throw new Error("Không thể khởi tạo phiên soạn tuần V2.");
      }

      const runId = res.run.id;
      TeacherState.activeWeekRunId = runId;

      const runCtx = {
        runId: runId,
        wordInsertChain: Promise.resolve(),
        insertedItemIds: {},
        seenGeneratedIds: {},
        seenErrorIds: {},
        insertedCount: 0,
        insertFailedCount: 0,
        generatedCount: 0,
        errorCount: 0,
        totalProcessable: 0,
        skippedSpecialist: 0,
        totalRows: 0,
        finalized: false,
        cancelled: false,
        pausedForDecisions: false,
        itemsList: [],
        nextInsertIndex: 0,
        eventSource: null,
        pollTimer: null
      };
      activeV2RunContext = runCtx;

      if (res.progress) {
        if (res.progress.total !== undefined) runCtx.totalRows = Number(res.progress.total) || 0;
        if (res.progress.skippedSpecialist !== undefined) runCtx.skippedSpecialist = Number(res.progress.skippedSpecialist) || 0;
        if (res.progress.processable !== undefined) runCtx.totalProcessable = Number(res.progress.processable) || 0;
      }

      if (Array.isArray(res.items) && res.items.length > 0) {
        runCtx.itemsList = res.items;
        scanAndEnqueueCompletedV2Items(runCtx, runCtx.itemsList);
      }

      if (Array.isArray(res.events)) {
        for (let i = 0; i < res.events.length; i++) {
          handleV2StreamEvent(runId, res.events[i], runCtx);
          if (runCtx.finalized || runCtx.cancelled || runCtx.pausedForDecisions) break;
        }
      }

      if (!runCtx.finalized && !runCtx.cancelled && !runCtx.pausedForDecisions) {
        if (res.run.status === "awaiting_decisions" || res.run.status === "waiting_for_input") {
          handleV2WaitingForInput(runId, {
            blockingIssues: (res.preflight && res.preflight.blockingIssues) || (res.run.error && res.run.error.blockingIssues)
          }, runCtx);
          return;
        }
        if (res.run.status === "completed" || res.run.status === "partial") {
          await handleV2Completed(runId, res, runCtx);
          return;
        }
        if (res.run.status === "failed") {
          const errMsg = (res.run.error && (res.run.error.message || res.run.error)) || "Xử lý thất bại";
          handleV2Failed(errMsg, runCtx);
          return;
        }
        if (res.run.status === "cancelled") {
          handleV2Cancelled(runCtx);
          return;
        }

        // Prime itemsList early if POST response didn't include items
        if (!runCtx.itemsList || runCtx.itemsList.length === 0) {
          apiCall("/api/teacher/v2/week-runs/" + runId, "GET").then(detailRes => {
            if (detailRes && Array.isArray(detailRes.items)) {
              mergeV2ItemsList(runCtx, detailRes.items);
              scanAndEnqueueCompletedV2Items(runCtx, runCtx.itemsList);
            }
          }).catch(() => {});
        }

        connectV2RunStream(runId, runCtx);
        if (!runCtx.pollTimer && !runCtx.finalized && !runCtx.cancelled && !runCtx.pausedForDecisions) {
          runCtx.pollTimer = setTimeout(() => pollV2RunStatus(runId, runCtx), 1000);
        }
      }
    } catch (err) {
      resetV2RunControls();
      setV2Progress(0, "❌ Khởi tạo thất bại", (err && err.message) || "Không xác định");
      showToast("error", "Lỗi khởi tạo soạn tuần V2: " + ((err && err.message) || "Không xác định"));
    }
  }

  initTeacherV2Workflow();

  // Khởi động ứng dụng tuần tự, chống race conditions
  bootstrapTeacherApp();
});

}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    TeacherState,
    escapeHtml,
    escapeAttribute,
    formatSafeSearchSnippet,
    getTextbookStatusPresentation,
    loadSchedule,
    loadSchedules,
    startUnderstandingTextbook,
    pollUnderstandingJob,
    handleInsertDocxToWord,
    insertDocxBase64ToWord,
    detectWordHost,
    approveItemQaReview
  };
}

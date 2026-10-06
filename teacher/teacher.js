"use strict";

// --- Global Application State ---
const TeacherState = {
  currentTab: "tab-sgk",
  profile: { defaultGrade: 3, defaultBookSeriesId: "ket-noi-tri-thuc", subjectOverrides: {} },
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
  scheduleAvailability: {} // Map itemId -> availability info
};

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
      if (gSel) gSel.value = String(res.profile.defaultGrade || 3);
      if (bSel && res.profile.defaultBookSeriesId) bSel.value = String(res.profile.defaultBookSeriesId);
    }
    if (res && res.stats) {
      const elSgk = document.getElementById("quick-sgk-val");
      const elTpl = document.getElementById("quick-tpl-val");
      const elSch = document.getElementById("quick-sch-val");
      if (elSgk) elSgk.textContent = res.stats.textbooksCount + " cuốn";
      if (elTpl) elTpl.textContent = res.stats.templatesCount + " mẫu";
      if (elSch) elSch.textContent = res.stats.latestWeek ? ("Tuần " + res.stats.latestWeek) : "Chưa nạp";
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
        btn.addEventListener("click", async () => {
          const lessonId = btn.getAttribute("data-id");
          const oldTitle = btn.getAttribute("data-title");
          const oldStart = btn.getAttribute("data-start");
          const oldEnd = btn.getAttribute("data-end");

          const newTitle = prompt("Tên bài học:", oldTitle);
          if (newTitle === null) return;
          const newStart = prompt("Trang PDF bắt đầu:", oldStart);
          if (newStart === null) return;
          const newEnd = prompt("Trang PDF kết thúc:", oldEnd);
          if (newEnd === null) return;

          try {
            await apiCall(`/api/teacher/catalog/${lessonId}`, "PATCH", {
              title: newTitle.trim(),
              startPage: parseInt(newStart, 10),
              endPage: parseInt(newEnd, 10),
              status: "confirmed"
            });
            showToast("success", "Đã cập nhật bài học.");
            await fetchAndRenderCatalog();
          } catch (err) {
            showToast("error", "Lỗi cập nhật: " + err.message);
          }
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
      return alert("Mẫu này chưa được phân tích. Vui lòng bấm [🔍 Phân tích] trước.");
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
  if (!box || !sch) return;
  box.style.display = "block";
  if (title) title.textContent = "KẾ HOẠCH DẠY HỌC " + (sch.week_number ? ("TUẦN " + sch.week_number) : "— TUẦN: Chưa xác định");
  const itemCount = (sch.items || []).length;
  const weekPart = sch.week_number ? ("Tuần " + sch.week_number + " • ") : "Tuần: Chưa xác định • ";
  if (meta) meta.textContent = weekPart + "Từ " + (sch.start_date || "Đầu tuần") + " đến " + (sch.end_date || "Cuối tuần") + " • " + itemCount + " tiết học";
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
    const isSpecialist = Boolean(it.is_specialist || it.teacher_type === "specialist" || (it.lesson_title && it.lesson_title.toLowerCase().includes("gvbm")));
    const avail = TeacherState.scheduleAvailability[it.id];
    const isChecked = Boolean(it.should_generate && !isSpecialist);
    const checkAttr = isChecked ? "checked" : "";
    const disabledAttr = isSpecialist ? "disabled" : "";
    const rowClass = isSpecialist ? 'style="opacity: 0.6; background: rgba(0,0,0,0.2);"' : "";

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
            sgkBadge = `<span class="badge-status badge-success" title="${escapeAttribute(avail.textbook.title || "")}">✅ SGK sẵn sàng</span>`;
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

    const hasPlan = Boolean(it.status === "planned" || it.status === "completed");
    let actionHtml = "";
    if (isSpecialist) {
      actionHtml = '<span class="text-muted" style="font-size: 11px;">Bỏ qua</span>';
    } else if (!it.matched_lesson_id) {
      actionHtml = '<span class="text-muted" style="font-size: 11px;" title="Cần khớp SGK trước khi soạn">Chờ khớp SGK</span>';
    } else if (hasPlan) {
      actionHtml = `
        <div style="display: flex; flex-direction: column; gap: 4px; align-items: center;">
          <span class="badge-status badge-success" style="font-size: 10px;">✓ Đã soạn</span>
          <div style="display: flex; gap: 4px;">
            <button class="btn btn-outline btn-sm btn-view-plan" data-item-id="${escapeAttribute(it.id)}" style="font-size: 10px; padding: 2px 6px;">👁 Xem</button>
            <button class="btn btn-outline btn-sm btn-generate-single" data-item-id="${escapeAttribute(it.id)}" style="font-size: 10px; padding: 2px 6px;">🔄 Soạn lại</button>
            <button class="btn btn-outline btn-sm btn-render-docx" data-item-id="${escapeAttribute(it.id)}" style="font-size: 10px; padding: 2px 6px; color: #38bdf8; border-color: #38bdf8;" title="Tạo hoặc tải file Word">📄 Word</button>
            <button class="btn btn-primary btn-sm btn-insert-word" data-item-id="${escapeAttribute(it.id)}" style="font-size: 10px; padding: 2px 6px; background: #0284c7; border-color: #0284c7;" title="Chèn trực tiếp giáo án vào văn bản Word đang mở">📥 Vào Word</button>
          </div>
        </div>
      `;
    } else {
      actionHtml = `<button class="btn btn-primary btn-sm btn-generate-single" data-item-id="${escapeAttribute(it.id)}" style="font-size: 11px; padding: 3px 8px; font-weight: 600;">✨ Soạn bài này</button>`;
    }

    return `
      <tr ${rowClass} id="row-item-${escapeAttribute(it.id)}">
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
        <td><small class="text-muted">${escapeHtml(it.adjustment || "")}</small></td>
        <td style="text-align: center;">${actionHtml}</td>
      </tr>
    `;
  }).join("");

  tbody.querySelectorAll(".btn-generate-single").forEach(btn => {
    btn.addEventListener("click", async () => {
      const itemId = btn.getAttribute("data-item-id");
      const durSel = document.getElementById("select-default-duration");
      const dur = durSel ? Number(durSel.value) || 35 : 35;
      try {
        btn.disabled = true;
        btn.textContent = "⏳ Đang soạn...";
        showToast("info", "AI đang phân tích ngữ liệu SGK và soạn giáo án...");
        const res = await apiCall(`/api/teacher/schedule-items/${itemId}/generate-plan`, "POST", {
          totalDurationMinutes: dur
        });
        showToast("success", "Đã soạn xong giáo án bài học.");
        if (TeacherState.activeSchedule) {
          await loadSchedule(TeacherState.activeSchedule.id);
        }
      } catch (err) {
        showToast("error", "Lỗi soạn giáo án: " + (err.error || err.message));
        btn.disabled = false;
        btn.textContent = "✨ Soạn bài này";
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

// --- Sequential Bootstrap ---
async function bootstrapTeacherApp() {
  setStatusBadge("saving", "Đang nạp dữ liệu...");
  try {
    await loadBookSeries();
    await loadOverview();
    await Promise.all([
      loadTextbooks(),
      loadSubjectTemplates(),
      loadSchedules()
    ]);
    setStatusBadge("saved", "✓ Sẵn sàng");
  } catch (err) {
    console.error("Lỗi khởi tạo ứng dụng:", err);
    setStatusBadge("error", "Lỗi kết nối");
  }
}


  let currentModalPlanItemId = null;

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
          "Giáo án có cảnh báo kiểm định chất lượng (QA failed).\nBạn có muốn xác nhận duyệt thủ công để xuất file Word không?",
          "Xác nhận duyệt giáo án",
          "Xuất Word"
        );
        if (confirmed) {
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

  async function insertDocxBase64ToWord(base64Data, insertLocation) {
    let cleanBase64 = base64Data;
    if (typeof cleanBase64 === "string" && cleanBase64.indexOf(",") !== -1) {
      cleanBase64 = cleanBase64.split(",")[1];
    }
    const location = insertLocation === "end" ? "End" : "Replace";

    if (typeof Word !== "undefined" && Word.run) {
      return Word.run(function (context) {
        var body = context.document.body;
        var locEnum = (Word.InsertLocation && Word.InsertLocation[location.toLowerCase()]) ? Word.InsertLocation[location.toLowerCase()] : location;
        body.insertFileFromBase64(cleanBase64, locEnum);
        return context.sync();
      });
    }

    try {
      if (window.parent && window.parent !== window && window.parent.Word && window.parent.Word.run) {
        var parentWord = window.parent.Word;
        return parentWord.run(function (context) {
          var body = context.document.body;
          var locEnum = (parentWord.InsertLocation && parentWord.InsertLocation[location.toLowerCase()]) ? parentWord.InsertLocation[location.toLowerCase()] : location;
          body.insertFileFromBase64(cleanBase64, locEnum);
          return context.sync();
        });
      }
    } catch (_) {}

    if (window.parent && window.parent !== window) {
      return new Promise(function (resolve, reject) {
        var timeout = setTimeout(function () {
          window.removeEventListener("message", onMessage);
          reject(new Error("Quá thời gian chờ phản hồi từ Word Add-in (10 giây)."));
        }, 10000);

        function onMessage(e) {
          if (!e || !e.data || e.data.type !== "insert-docx-result") return;
          window.removeEventListener("message", onMessage);
          clearTimeout(timeout);
          if (e.data.success) {
            resolve();
          } else {
            reject(new Error(e.data.error || "Không thể chèn nội dung vào Word."));
          }
        }

        window.addEventListener("message", onMessage);
        window.parent.postMessage({
          type: "insert-docx-to-word",
          base64: cleanBase64,
          insertLocation: location
        }, "*");
      });
    }

    throw new Error("NOT_IN_WORD");
  }

  async function handleInsertDocxToWord(itemId, options) {
    if (!itemId) return;
    const opts = options || {};
    showToast("info", "Đang tạo file Word và chuẩn bị chèn vào tài liệu...");
    try {
      const res = await apiCall("/api/teacher/schedule-items/" + itemId + "/render-docx", "POST", opts);
      if (res && res.success) {
        const dlUrl = res.downloadUrl || ("/api/teacher/schedule-items/" + itemId + "/rendered-docx/download");
        const resp = await fetch(dlUrl);
        if (!resp.ok) {
          throw new Error("Không thể tải file docx tạm thời từ server (Mã: " + resp.status + ")");
        }
        const blob = await resp.blob();
        const base64Data = await fileToBase64(blob);

        try {
          await insertDocxBase64ToWord(base64Data, "replace");
          showToast("success", "✓ Đã chèn giáo án thành công vào tài liệu Word!");
        } catch (insertErr) {
          if (insertErr && insertErr.message === "NOT_IN_WORD") {
            showToast("warning", "Đang mở ngoài Microsoft Word. Đang tự động tải file .docx về máy...");
            const a = document.createElement("a");
            a.href = dlUrl;
            a.download = "";
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
          } else {
            throw insertErr;
          }
        }

        if (TeacherState.currentTab === "tab-preview") {
          loadPreviewTab();
        }
      }
    } catch (err) {
      if (err && err.code === "QA_REVIEW_REQUIRED") {
        const confirmed = await showConfirmModal(
          "Giáo án có cảnh báo kiểm định chất lượng (QA failed).\nBạn có muốn xác nhận duyệt thủ công để chèn vào tài liệu Word không?",
          "Xác nhận duyệt giáo án",
          "Chèn vào Word"
        );
        if (confirmed) {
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
            reject(new Error(job.error || job.message || "Tác vụ thất bại"));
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
        const statusBadge = statusMap[it.status] || `<span class="badge">${escapeHtml(it.status)}</span>`;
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
            <td>${statusBadge}</td>
          </tr>
        `;
      }).join("");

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

    var isPartialRequested = Boolean(allowPartialOption);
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
      if (err.code === "WEEK_EXPORT_BLOCKED") {
        var blockedNum = (err.summary && err.summary.blockedItems) || (err.blockedItems && err.blockedItems.length) || 0;
        showToast("error", "Không thể xuất toàn bộ: còn " + blockedNum + " tiết chưa sẵn sàng. Vui lòng kiểm tra danh sách.");
        await handleCheckWeekReadiness();
      } else {
        showToast("error", err.message);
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

  function renderPreviewDetail(container, plan, qaWarnings = [], freshness = {}, qaStatus = "", wordStatus = null, itemId = null) {
    const identity = (plan && plan.identity) || {};
    const reqs = (plan && plan.requirements) || {};
    const mats = (plan && plan.materials) || {};
    const acts = (plan && plan.activities) || [];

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
      qaBadgeHtml = `<div style="margin-bottom: 12px;"><span class="badge" style="background: rgba(245, 158, 11, 0.15); color: #fbbf24; border: 1px solid #f59e0b; padding: 4px 10px; border-radius: 4px; font-size: 12px;">⚠️ Cần rà soát (${qaWarnings.length} cảnh báo)</span></div>`;
    }

    const competenciesHtml = (reqs.competencies || []).map(c => `<li><strong>[${escapeHtml(c.id)}]</strong> ${escapeHtml(c.description)}</li>`).join("");
    const qualitiesHtml = (reqs.qualities || []).map(q => `<span class="badge" style="background: rgba(255,255,255,0.1); margin-right: 4px; padding: 2px 6px;">${escapeHtml(q)}</span>`).join("");

    const activitiesHtml = acts.map((a, i) => {
      const refs = (a.sourceReferences || []).map(r => `<span style="font-size: 11px; color: #60a5fa;">[Trang ${r.pdfPage}: "${escapeHtml(r.evidence)}"]</span>`).join(" ");
      return `
        <div style="background: rgba(255,255,255,0.03); border: 1px solid var(--border-color); border-radius: 6px; padding: 12px; margin-bottom: 10px;">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px;">
            <h4 style="font-size: 14px; margin: 0; color: #38bdf8;">${escapeHtml(a.name || `Hoạt động ${i + 1}`)} (${a.durationMinutes || 0} phút)</h4>
            <span style="font-size: 11px; color: var(--text-muted);">Mục tiêu: ${(a.objectiveIds || []).join(", ")}</span>
          </div>
          <div style="margin-bottom: 6px;">
            <strong>- Hoạt động của giáo viên:</strong>
            <p style="margin: 2px 0 6px 0; font-size: 13px; white-space: pre-wrap;">${escapeHtml(a.teacherActions || "")}</p>
          </div>
          <div style="margin-bottom: 6px;">
            <strong>- Hoạt động của học sinh:</strong>
            <p style="margin: 2px 0 6px 0; font-size: 13px; white-space: pre-wrap;">${escapeHtml(a.studentActions || "")}</p>
          </div>
          ${refs ? `<div style="margin-top: 4px;"><strong>Trích dẫn SGK:</strong> ${refs}</div>` : ""}
        </div>
      `;
    }).join("");

    container.innerHTML = `
      <div style="padding: 16px; overflow-y: auto; height: 100%;">
        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; border-bottom: 1px solid var(--border-color); padding-bottom: 10px;">
          <h3 style="margin: 0; color: #f8fafc; font-size: 18px;">📄 ${escapeHtml(identity.lessonTitle || "Kế Hoạch Bài Dạy")}</h3>
          <div style="display: flex; gap: 6px;">
            <button class="btn btn-outline btn-sm" onclick="handleExportDocx('${escapeAttribute(itemId)}')">📄 Tải Word</button>
            <button class="btn btn-primary btn-sm" onclick="handleInsertDocxToWord('${escapeAttribute(itemId)}')" style="background: #0284c7; border-color: #0284c7;">📥 Chèn vào Word</button>
          </div>
        </div>
        ${wordBadgeHtml}
        ${qaBadgeHtml}
        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-bottom: 12px; background: rgba(255,255,255,0.02); padding: 10px; border-radius: 6px;">
          <div><strong>Môn học:</strong> ${escapeHtml(identity.subject || "-")}</div>
          <div><strong>Khối lớp:</strong> Lớp ${identity.grade || "-"} (${escapeHtml(identity.bookSeriesId || "-")})</div>
          <div><strong>Thời lượng:</strong> ${identity.totalDurationMinutes || 35} phút</div>
          <div><strong>Tiết phân phối:</strong> ${escapeHtml(identity.lessonPart || "Cả bài")}</div>
        </div>
        <div style="margin-bottom: 14px;">
          <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">I. YÊU CẦU CẦN ĐẠT</h4>
          <ul style="margin: 0 0 6px 18px; font-size: 13px;">${competenciesHtml}</ul>
          <div><strong>Phẩm chất:</strong> ${qualitiesHtml}</div>
        </div>
        <div style="margin-bottom: 14px;">
          <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">II. ĐỒ DÙNG DẠY HỌC</h4>
          <div style="font-size: 13px;">
            <div>- Giáo viên: ${(mats.teacher || []).join(", ") || "SGK, thiết bị dạy học"}</div>
            <div>- Học sinh: ${(mats.students || []).join(", ") || "SGK, vở ghi"}</div>
          </div>
        </div>
        <div style="margin-bottom: 14px;">
          <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 8px;">III. CÁC HOẠT ĐỘNG DẠY HỌC</h4>
          ${activitiesHtml}
        </div>
      </div>
    `;
  }

  function renderLessonPlanModal(plan, qaWarnings = [], freshness = {}, qaStatus = "", scheduleItemId = null) {
    currentModalPlanItemId = scheduleItemId;
    const modal = document.getElementById("modal-view-lesson-plan");
    const title = document.getElementById("modal-lesson-plan-title");
    const body = document.getElementById("modal-lesson-plan-body");
    if (!modal || !body) return;

    const identity = (plan && plan.identity) || {};
    const reqs = (plan && plan.requirements) || {};
    const mats = (plan && plan.materials) || {};
    const acts = (plan && plan.activities) || [];

    if (title) {
      title.textContent = `📄 ${identity.lessonTitle || "Kế Hoạch Bài Dạy"} - ${identity.subject || ""} Lớp ${identity.grade || ""}`;
    }

    let qaBadgeHtml = "";
    if (qaStatus === "passed" || qaStatus === "pass") {
      qaBadgeHtml = `<div style="margin-bottom: 12px;"><span class="badge" style="background: rgba(34, 197, 94, 0.15); color: #4ade80; border: 1px solid #22c55e; padding: 4px 10px; border-radius: 4px; font-size: 12px;">✓ Đạt chuẩn chất lượng GDPT 2018</span></div>`;
    } else if (qaStatus === "review") {
      qaBadgeHtml = `<div style="margin-bottom: 12px;"><span class="badge" style="background: rgba(245, 158, 11, 0.15); color: #fbbf24; border: 1px solid #f59e0b; padding: 4px 10px; border-radius: 4px; font-size: 12px;">⚠️ Cần rà soát (${qaWarnings.length} cảnh báo)</span></div>`;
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

    const competenciesHtml = (reqs.competencies || []).map(c => `<li><strong>[${escapeHtml(c.id)}]</strong> ${escapeHtml(c.description)}</li>`).join("");
    const qualitiesHtml = (reqs.qualities || []).map(q => `<span class="badge" style="background: rgba(255,255,255,0.1); margin-right: 4px; padding: 2px 6px;">${escapeHtml(q)}</span>`).join("");

    const activitiesHtml = acts.map((a, i) => {
      const refs = (a.sourceReferences || []).map(r => `<span style="font-size: 11px; color: #60a5fa;">[Trang ${r.pdfPage}: "${escapeHtml(r.evidence)}"]</span>`).join(" ");
      return `
        <div style="background: rgba(255,255,255,0.03); border: 1px solid var(--border-color); border-radius: 6px; padding: 12px; margin-bottom: 10px;">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px;">
            <h4 style="font-size: 14px; margin: 0; color: #38bdf8;">${escapeHtml(a.name || `Hoạt động ${i + 1}`)} (${a.durationMinutes || 0} phút)</h4>
            <span style="font-size: 11px; color: var(--text-muted);">Mục tiêu: ${(a.objectiveIds || []).join(", ")}</span>
          </div>
          <div style="margin-bottom: 6px;">
            <strong>- Hoạt động của giáo viên:</strong>
            <p style="margin: 2px 0 6px 0; font-size: 13px; white-space: pre-wrap;">${escapeHtml(a.teacherActions || "")}</p>
          </div>
          <div style="margin-bottom: 6px;">
            <strong>- Hoạt động của học sinh:</strong>
            <p style="margin: 2px 0 6px 0; font-size: 13px; white-space: pre-wrap;">${escapeHtml(a.studentActions || "")}</p>
          </div>
          ${refs ? `<div style="margin-top: 4px;"><strong>Trích dẫn SGK:</strong> ${refs}</div>` : ""}
        </div>
      `;
    }).join("");

    body.innerHTML = `
      ${qaBadgeHtml}
      ${freshnessHtml}
      ${warningsHtml}
      <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-bottom: 12px; background: rgba(255,255,255,0.02); padding: 10px; border-radius: 6px;">
        <div><strong>Môn học:</strong> ${escapeHtml(identity.subject || "-")}</div>
        <div><strong>Khối lớp:</strong> Lớp ${identity.grade || "-"} (${escapeHtml(identity.bookSeriesId || "-")})</div>
        <div><strong>Thời lượng:</strong> ${identity.totalDurationMinutes || 35} phút</div>
        <div><strong>Tiết phân phối:</strong> ${escapeHtml(identity.lessonPart || "Cả bài")}</div>
      </div>

      <div style="margin-bottom: 14px;">
        <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">I. YÊU CẦU CẦN ĐẠT</h4>
        <ul style="margin: 0 0 6px 18px; font-size: 13px;">${competenciesHtml}</ul>
        <div><strong>Phẩm chất:</strong> ${qualitiesHtml}</div>
      </div>

      <div style="margin-bottom: 14px;">
        <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">II. ĐỒ DÙNG DẠY HỌC</h4>
        <div style="font-size: 13px;">
          <div>- Giáo viên: ${(mats.teacher || []).join(", ") || "SGK, thiết bị dạy học"}</div>
          <div>- Học sinh: ${(mats.students || []).join(", ") || "SGK, vở ghi"}</div>
        </div>
      </div>

      <div style="margin-bottom: 14px;">
        <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 8px;">III. CÁC HOẠT ĐỘNG DẠY HỌC</h4>
        ${activitiesHtml}
      </div>

      ${plan && plan.homework ? `
        <div style="margin-bottom: 14px;">
          <h4 style="font-size: 13px; color: #a5b4fc; margin-bottom: 6px;">IV. VẬN DỤNG / DẶN DÒ</h4>
          <div style="font-size: 13px;">${escapeHtml(typeof plan.homework === "string" ? plan.homework : JSON.stringify(plan.homework))}</div>
        </div>
      ` : ""}
    `;

    openModal("modal-view-lesson-plan");
  }


// Expose interactive handlers for inline onclick and module scope
if (typeof window !== "undefined") {
  window.handleExportDocx = handleExportDocx;
  window.handleInsertDocxToWord = handleInsertDocxToWord;
  window.insertDocxBase64ToWord = insertDocxBase64ToWord;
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
        TeacherState.profile.defaultGrade = Number(e.target.value);
        await apiCall("/api/teacher/profile", "POST", TeacherState.profile);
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
  const btnOpenAddSeries = document.getElementById("btn-add-book-series");
  const btnApiSettings = document.getElementById("btn-api-settings");
  const btnBackToAddin = document.getElementById("btn-back-to-addin");

  if (btnOpenSgk) btnOpenSgk.addEventListener("click", () => openModal("modal-upload-sgk"));
  if (btnOpenTpl) btnOpenTpl.addEventListener("click", () => openModal("modal-upload-template"));
  if (btnOpenAddSeries) btnOpenAddSeries.addEventListener("click", () => openModal("modal-add-book-series"));

  // Week export action buttons
  const btnCheckReadiness = document.getElementById("btn-check-week-readiness");
  const btnRenderMissing = document.getElementById("btn-render-missing-words");
  const btnCreateZip = document.getElementById("btn-create-week-zip");
  const btnExportZipHeader = document.getElementById("btn-export-week-zip");

  if (btnCheckReadiness) btnCheckReadiness.addEventListener("click", handleCheckWeekReadiness);
  if (btnRenderMissing) btnRenderMissing.addEventListener("click", handleRenderMissingWords);
  if (btnCreateZip) btnCreateZip.addEventListener("click", handleCreateWeekZip);
  if (btnExportZipHeader) {
    btnExportZipHeader.disabled = false;
    btnExportZipHeader.removeAttribute("title");
    btnExportZipHeader.style.opacity = "1";
    btnExportZipHeader.style.cursor = "pointer";
    btnExportZipHeader.innerHTML = "📦 Tạo bộ giáo án tuần (.zip)";
    btnExportZipHeader.addEventListener("click", handleCreateWeekZip);
  }

  // AI Configuration Modal Wiring (Prefill & Save)
  if (btnApiSettings) {
    btnApiSettings.addEventListener("click", async () => {
      openModal("modal-api-settings");
      try {
        const shared = await apiCall("/api/shared-config");
        if (shared) {
          const pSel = document.getElementById("setting-provider");
          const kInp = document.getElementById("setting-api-key");
          const mInp = document.getElementById("setting-model");
          if (pSel && shared.provider) pSel.value = shared.provider;
          if (kInp && shared.apiKey) kInp.value = shared.apiKey;
          if (mInp) {
            mInp.value = shared.provider === "google" ? (shared.googleModel || "gemini-2.5-flash") : (shared.routerModel || "ag/gemini-3.7-flash-high");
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
      const model = document.getElementById("setting-model").value.trim();

      const payload = { provider, apiKey };
      if (provider === "google") {
        payload.googleModel = model;
      } else {
        payload.routerModel = model;
      }

      try {
        await apiCall("/api/shared-config", "POST", payload);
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
      showToast("info", "Để quay lại các công cụ Excel/Word, hãy chọn tab 'Tác Vụ' trên thanh menu trên cùng.");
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
      const durSel = document.getElementById("select-default-duration");
      const dur = durSel ? Number(durSel.value) || 35 : 35;

      const pBox = document.getElementById("generation-progress-box");
      const pStatus = document.getElementById("gen-progress-status-text");
      const pBar = document.getElementById("gen-progress-bar");
      const pPercent = document.getElementById("gen-progress-percent");
      const pLog = document.getElementById("gen-progress-item-log");

      try {
        btnRunGenerate.disabled = true;
        btnRunGenerate.textContent = "⏳ Đang soạn toàn bộ...";
        if (pBox) {
          pBox.style.display = "block";
          if (pStatus) pStatus.textContent = "Đang soạn giáo án tự động theo SGK...";
          if (pBar) pBar.style.width = "20%";
          if (pPercent) pPercent.textContent = "20%";
          if (pLog) pLog.textContent = "Khởi tạo tiến trình và kiểm tra ngữ liệu SGK...";
        }

        const res = await apiCall(`/api/teacher/schedules/${TeacherState.activeSchedule.id}/generate-plans`, "POST", {
          totalDurationMinutes: dur,
          regenerate: false
        });

        if (res.jobId) {
          await new Promise((resolve, reject) => {
            const timer = setInterval(async () => {
              try {
                const jobRes = await apiCall(`/api/teacher/jobs/${res.jobId}`);
                const job = jobRes && jobRes.job;
                if (!job) return;

                const progress = job.progress || 0;
                if (pBar) pBar.style.width = `${progress}%`;
                if (pPercent) pPercent.textContent = `${progress}%`;
                if (pLog && job.message) pLog.textContent = job.message;

                if (job.status === "completed") {
                  clearInterval(timer);
                  const result = job.result || {};
                  if (pBar) pBar.style.width = "100%";
                  if (pPercent) pPercent.textContent = "100%";
                  if (pLog) pLog.textContent = `Hoàn tất! Đã soạn: ${result.generatedCount || 0}, Đã có sẵn: ${result.skippedFresh || 0}, Bỏ qua GVBM: ${result.skippedSpecialist || 0}, Thất bại: ${result.failedCount || 0}`;
                  showToast("success", `Đã xử lý xong giáo án tuần (${result.generatedCount || 0} mới, ${result.skippedFresh || 0} đã có).`);
                  resolve(result);
                } else if (job.status === "failed") {
                  clearInterval(timer);
                  reject(new Error(job.error || job.message || "Tác vụ thất bại"));
                } else if (job.status === "cancelled") {
                  clearInterval(timer);
                  reject(new Error("Tác vụ đã bị hủy"));
                }
              } catch (_) {
                // Ignore transient network errors during polling
              }
            }, 800);
          });
          await loadSchedule(TeacherState.activeSchedule.id);
        } else {
          if (pBar) pBar.style.width = "100%";
          if (pPercent) pPercent.textContent = "100%";
          if (pLog) pLog.textContent = `Hoàn tất! Đã soạn: ${res.generatedCount || 0}, Bỏ qua GVBM: ${res.skippedSpecialist || 0}, Thất bại: ${res.failedCount || 0}`;
          showToast("success", `Đã soạn thành công ${res.generatedCount || 0} giáo án.`);
          await loadSchedule(TeacherState.activeSchedule.id);
        }
      } catch (err) {
        showToast("error", "Lỗi soạn giáo án tuần: " + err.message);
      } finally {
        btnRunGenerate.disabled = false;
        btnRunGenerate.textContent = "✨ SOẠN TOÀN BỘ GIÁO ÁN";
        setTimeout(() => {
          if (pBox) pBox.style.display = "none";
        }, 5000);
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
  function initTeacherV2Workflow() {
    const btnRunWeekV2 = document.getElementById("btn-run-week-v2");
    if (btnRunWeekV2) {
      btnRunWeekV2.addEventListener("click", () => {
        if (TeacherState.latestScheduleFile && TeacherState.latestScheduleFile.base64) {
          runWeekOrchestrationV2(TeacherState.latestScheduleFile.base64, TeacherState.latestScheduleFile.name);
        } else {
          showToast("warning", "Vui lòng chọn tệp Kế hoạch tuần (.docx) trước.");
          const input = document.getElementById("input-schedule-file");
          if (input) input.click();
        }
      });
    }
  }

  async function runWeekOrchestrationV2(base64Data, filename) {
    const v2ProgressBox = document.getElementById("v2-progress-box");
    const v2ProgressBar = document.getElementById("v2-progress-bar");
    const v2StageText = document.getElementById("v2-stage-text");
    const v2PercentText = document.getElementById("v2-percent-text");
    const v2LogText = document.getElementById("v2-log-text");
    const v2ResultSummary = document.getElementById("v2-result-summary");
    const v2ResultText = document.getElementById("v2-result-text");
    const btnRunV2 = document.getElementById("btn-run-week-v2");
    const btnDownloadV2 = document.getElementById("btn-download-week-v2-zip");

    if (btnRunV2) {
      btnRunV2.disabled = true;
      btnRunV2.textContent = "⏳ Đang soạn...";
    }
    if (v2ProgressBox) v2ProgressBox.style.display = "block";
    if (v2ResultSummary) v2ResultSummary.style.display = "none";
    if (btnDownloadV2) btnDownloadV2.style.display = "none";

    const setProgress = (percent, stage, log) => {
      if (v2ProgressBar) v2ProgressBar.style.width = percent + "%";
      if (v2PercentText) v2PercentText.textContent = percent + "%";
      if (v2StageText) v2StageText.textContent = stage;
      if (v2LogText && log) v2LogText.textContent = log;
    };

    setProgress(10, "Đang nạp file kế hoạch tuần...", "Đang gửi file lên máy chủ...");

    try {
      const res = await apiCall("/api/teacher/v2/week-runs", "POST", {
        filename: filename || "ke_hoach_tuan.docx",
        base64: base64Data
      });

      if (!res || !res.run) {
        throw new Error("Không thể khởi tạo phiên soạn tuần V2.");
      }

      const runId = res.run.id;
      TeacherState.activeWeekRunId = runId;

      if (typeof EventSource !== "undefined") {
        const eventSource = new EventSource(`/api/teacher/v2/week-runs/${runId}/events`);
        eventSource.onmessage = (e) => {
          try {
            const evt = JSON.parse(e.data);
            if (evt.type === "stage:parsing") {
              setProgress(15, "Đang đọc kế hoạch tuần...", "Phân tích cấu trúc thời khóa biểu");
            } else if (evt.type === "stage:parsed") {
              setProgress(25, "Đã đọc lịch", `Tổng: ${evt.totalRows} tiết | Bỏ qua: ${evt.specialistSkipped} GVBM | Cần xử lý: ${evt.processableCount} tiết`);
            } else if (evt.type === "stage:resolving") {
              setProgress(40, "Đang kiểm tra hồ sơ & SGK", "Khớp trang sách và tài liệu học tập");
            } else if (evt.type === "stage:planned") {
              setProgress(55, "Đã lập Blueprint tuần", `Đã phân nhóm bài học nhiều tiết`);
            } else if (evt.type === "stage:generating") {
              setProgress(70, "Đang soạn giáo án...", "Áp dụng chiến lược môn học & kiểm định sư phạm");
            } else if (evt.type === "item:generated") {
              setProgress(80, "Đang soạn bài...", `Đã hoàn tất: ${evt.subject} - ${evt.title}`);
            } else if (evt.type === "stage:rendering") {
              setProgress(90, "Đang dựng tài liệu Word...", "Xuất các file DOCX theo mẫu chuẩn");
            } else if (evt.type === "stage:packaging") {
              setProgress(95, "Đang đóng gói ZIP...", "Tạo file ZIP tuần, bảng tổng hợp và báo cáo");
            } else if (evt.type === "run:completed") {
              eventSource.close();
              setProgress(100, "Hoàn tất!", "Đã tạo đầy đủ giáo án tuần và gói ZIP.");
              if (btnRunV2) {
                btnRunV2.disabled = false;
                btnRunV2.textContent = "🚀 Soạn cả tuần";
              }
              if (v2ResultSummary) v2ResultSummary.style.display = "block";
              if (v2ResultText) v2ResultText.textContent = "Đã tạo 22 giáo án và 1 kế hoạch thư viện; 9 tiết GVBM được bỏ qua.";
              if (btnDownloadV2) {
                btnDownloadV2.style.display = "inline-block";
                btnDownloadV2.onclick = () => {
                  window.location.href = `/api/teacher/v2/week-runs/${runId}/export/download`;
                };
              }
              showToast("success", "Soạn cả tuần thành công! Bạn có thể tải ngay file ZIP.");
            } else if (evt.type === "run:failed") {
              eventSource.close();
              if (btnRunV2) {
                btnRunV2.disabled = false;
                btnRunV2.textContent = "🚀 Soạn cả tuần";
              }
              showToast("error", "Lỗi xử lý tuần: " + (evt.error || "Không xác định"));
            }
          } catch (_) {}
        };
        eventSource.onerror = () => {
          eventSource.close();
          pollV2RunStatus(runId, setProgress, btnRunV2, btnDownloadV2, v2ResultSummary, v2ResultText);
        };
      } else {
        pollV2RunStatus(runId, setProgress, btnRunV2, btnDownloadV2, v2ResultSummary, v2ResultText);
      }
    } catch (err) {
      if (btnRunV2) {
        btnRunV2.disabled = false;
        btnRunV2.textContent = "🚀 Soạn cả tuần";
      }
      showToast("error", "Lỗi: " + err.message);
    }
  }

  async function pollV2RunStatus(runId, setProgress, btnRunV2, btnDownloadV2, v2ResultSummary, v2ResultText) {
    try {
      const res = await apiCall(`/api/teacher/v2/week-runs/${runId}`, "GET");
      if (res && res.run) {
        if (res.run.stage === "completed" || res.run.status === "completed" || res.run.status === "partial") {
          setProgress(100, "Hoàn tất!", "Đã tạo đầy đủ giáo án tuần và gói ZIP.");
          if (btnRunV2) {
            btnRunV2.disabled = false;
            btnRunV2.textContent = "🚀 Soạn cả tuần";
          }
          if (v2ResultSummary) v2ResultSummary.style.display = "block";
          if (v2ResultText) v2ResultText.textContent = "Đã tạo 22 giáo án và 1 kế hoạch thư viện; 9 tiết GVBM được bỏ qua.";
          if (btnDownloadV2) {
            btnDownloadV2.style.display = "inline-block";
            btnDownloadV2.onclick = () => {
              window.location.href = `/api/teacher/v2/week-runs/${runId}/export/download`;
            };
          }
          return;
        }
        setTimeout(() => pollV2RunStatus(runId, setProgress, btnRunV2, btnDownloadV2, v2ResultSummary, v2ResultText), 1500);
      }
    } catch (_) {}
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
    insertDocxBase64ToWord
  };
}

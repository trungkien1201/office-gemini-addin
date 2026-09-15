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
  generatedPlans: [],
  isGenerating: false
};

// --- API Helpers ---
async function apiCall(endpoint, method = "GET", body = null) {
  const options = {
    method,
    headers: { "Content-Type": "application/json" }
  };
  if (body) options.body = JSON.stringify(body);
  const res = await fetch(endpoint, options);
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data.error || ("Lỗi HTTP " + res.status));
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
      if (bSel) bSel.value = String(res.profile.defaultBookSeriesId || "ket-noi-tri-thuc");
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

    const html = TeacherState.bookSeries.map(s => `<option value="${s.slug}">${s.name}</option>`).join("");
    if (filterSeries) filterSeries.innerHTML = html;
    if (modalSeries) modalSeries.innerHTML = html;
    if (globalSeries && globalSeries.options.length === 0) globalSeries.innerHTML = html;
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
      const volText = tb.volume ? ("Tập " + tb.volume) : "-";
      let statusBadge = '<span class="badge-status badge-success">✓ Đã index</span>';
      if (tb.index_status === "pending") statusBadge = '<span class="badge-status badge-warning">⏳ Chưa index</span>';
      if (tb.index_status === "error") statusBadge = '<span class="badge-status badge-danger">✗ Lỗi</span>';

      return `
        <tr>
          <td><strong>${tb.subject}</strong></td>
          <td>${volText}</td>
          <td>${tb.title}</td>
          <td>${tb.page_count || "-"} trang</td>
          <td>${statusBadge}</td>
          <td style="text-align: right;">
            <button class="btn btn-outline btn-sm" onclick="deleteTextbook('${tb.id}')" title="Xóa sách">🗑</button>
          </td>
        </tr>
      `;
    }).join("");
  } catch (err) {
    tbody.innerHTML = `<tr><td colspan="6" class="text-center text-danger">Lỗi nạp danh sách SGK: ${err.message}</td></tr>`;
  }
}

async function deleteTextbook(id) {
  if (!confirm("Bạn có chắc muốn xóa sách giáo khoa này khỏi thư viện?")) return;
  try {
    await apiCall("/api/teacher/textbooks/" + id, "DELETE");
    loadTextbooks();
    loadOverview();
  } catch (err) {
    alert("Không thể xóa: " + err.message);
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
      const hasTable = tpl.analyzed && (tpl.analyzed.hasTwoColumnActivityTable || tpl.analyzed.tableIndex !== undefined);
      const structText = hasTable ? '<span class="badge-status badge-success">✓ Bảng 2 cột GV | HS</span>' : '<span class="badge-status badge-warning">Cấu trúc chung</span>';
      const defText = tpl.is_default ? '<span class="badge-status badge-success">Mặc định</span>' : "-";

      return `
        <tr>
          <td><strong>${tpl.subject}</strong></td>
          <td>${tpl.name}</td>
          <td>${structText}</td>
          <td>${defText}</td>
          <td style="text-align: right;">
            <button class="btn btn-outline btn-sm" onclick="deleteSubjectTemplate('${tpl.id}')" title="Xóa mẫu">🗑</button>
          </td>
        </tr>
      `;
    }).join("");
  } catch (err) {
    tbody.innerHTML = `<tr><td colspan="5" class="text-center text-danger">Lỗi tải mẫu giáo án: ${err.message}</td></tr>`;
  }
}

async function deleteSubjectTemplate(id) {
  if (!confirm("Bạn có chắc muốn xóa mẫu giáo án này?")) return;
  try {
    await apiCall("/api/teacher/subject-templates/" + id, "DELETE");
    loadSubjectTemplates();
    loadOverview();
  } catch (err) {
    alert("Không thể xóa mẫu: " + err.message);
  }
}

async function loadSchedules() {
  try {
    const res = await apiCall("/api/teacher/schedules");
    TeacherState.schedules = res.schedules || [];
    if (TeacherState.schedules.length > 0) {
      const latest = TeacherState.schedules[0];
      TeacherState.activeScheduleId = latest.id;
      const full = await apiCall("/api/teacher/schedules/" + latest.id);
      if (full && full.schedule) {
        TeacherState.activeSchedule = full.schedule;
        showScheduleInfo(full.schedule);
        renderSchedulePreview(full.schedule);
      }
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
  if (title) title.textContent = "KẾ HOẠCH DẠY HỌC TUẦN " + (sch.week_number || 1);
  const itemCount = (sch.items || []).length;
  if (meta) meta.textContent = "Từ " + (sch.start_date || "Đầu tuần") + " đến " + (sch.end_date || "Cuối tuần") + " • " + itemCount + " tiết học";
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

  tbody.innerHTML = items.map((it, idx) => {
    const isSpecialist = it.teacher_type === "specialist" || (it.lesson_title && it.lesson_title.toLowerCase().includes("gvbm"));
    const isChecked = it.should_generate && !isSpecialist;
    const checkAttr = isChecked ? "checked" : "";
    const rowClass = isSpecialist ? 'style="opacity: 0.6; background: rgba(0,0,0,0.2);"' : "";

    const sgkBadge = isSpecialist ? '<span class="badge-status badge-specialist">GVBM</span>' : '<span class="badge-status badge-success">✓ SGK KNTT</span>';
    const tplBadge = isSpecialist ? '<span class="badge-status badge-specialist">-</span>' : '<span class="badge-status badge-success">✓ Có mẫu</span>';
    const statusText = it.status === "completed" ? '<span class="badge-status badge-success">✓ Đã soạn</span>' : (it.status === "running" ? '<span class="badge-status badge-warning">🔄 Đang soạn</span>' : '<span class="text-muted">Chờ</span>');

    return `
      <tr ${rowClass} id="row-item-${it.id}">
        <td style="text-align: center;">
          <input type="checkbox" class="cb-item-generate" data-id="${it.id}" ${checkAttr} onchange="toggleItemGenerate('${it.id}', this.checked)" />
        </td>
        <td>${it.day_of_week || "-"}</td>
        <td>${it.period_number || "-"}</td>
        <td><strong>${it.subject}</strong></td>
        <td>
          <input type="text" class="form-control form-control-sm" value="${it.lesson_title || ""}" onchange="updateItemField('${it.id}', 'lesson_title', this.value)" style="width: 100%; min-width: 140px;" />
        </td>
        <td style="width: 70px;">
          <input type="text" class="form-control form-control-sm" value="${it.lesson_part || ""}" onchange="updateItemField('${it.id}', 'lesson_part', this.value)" style="width: 60px; text-align: center;" />
        </td>
        <td>${sgkBadge}</td>
        <td>${tplBadge}</td>
        <td><small class="text-muted">${it.adjustment || ""}</small></td>
        <td style="text-align: center;">${statusText}</td>
      </tr>
    `;
  }).join("");

  updateSelectedCount();
}

function updateSelectedCount() {
  const cbs = document.querySelectorAll(".cb-item-generate:checked");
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
    } catch (_) {}
  }
}

async function updateItemField(itemId, field, value) {
  if (TeacherState.activeScheduleId) {
    try {
      const payload = {};
      payload[field] = value;
      await apiCall("/api/teacher/schedules/" + TeacherState.activeScheduleId + "/items/" + itemId, "PATCH", payload);
    } catch (_) {}
  }
}

// --- Quick Sample Loaders ---
async function handleQuickLoadThuTrangSample() {
  setStatusBadge("saving", "Đang nạp file mẫu...");
  try {
    // 1. Tạo lịch tuần 1 mẫu từ fixture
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
      renderSchedulePreview(sch.schedule);
      setStatusBadge("saved", "✓ Đã nạp Tuần 1");
      switchTab("tab-generate");
      loadOverview();
    }
  } catch (err) {
    alert("Lỗi nạp file mẫu: " + err.message);
    setStatusBadge("error", "Lỗi nạp");
  }
}

// --- Event Listeners Setup ---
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
      TeacherState.profile.defaultGrade = Number(e.target.value);
      await apiCall("/api/teacher/profile", "POST", TeacherState.profile);
      loadTextbooks();
      loadOverview();
    });
  }
  if (gSeries) {
    gSeries.addEventListener("change", async (e) => {
      TeacherState.profile.defaultBookSeriesId = e.target.value;
      await apiCall("/api/teacher/profile", "POST", TeacherState.profile);
      loadTextbooks();
      loadOverview();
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
  const btnApiSettings = document.getElementById("btn-api-settings");
  if (btnOpenSgk) btnOpenSgk.addEventListener("click", () => openModal("modal-upload-sgk"));
  if (btnOpenTpl) btnOpenTpl.addEventListener("click", () => openModal("modal-upload-template"));
  if (btnApiSettings) btnApiSettings.addEventListener("click", () => openModal("modal-api-settings"));

  // Quick sample schedule
  const btnSampleSch = document.getElementById("btn-load-sample-schedule");
  if (btnSampleSch) btnSampleSch.addEventListener("click", handleQuickLoadThuTrangSample);

  const btnGotoGen = document.getElementById("btn-goto-generate");
  if (btnGotoGen) btnGotoGen.addEventListener("click", () => switchTab("tab-generate"));

  // Select all / deselect all
  const btnSelectAll = document.getElementById("btn-select-all-items");
  const btnDeselectAll = document.getElementById("btn-deselect-all-items");
  if (btnSelectAll) {
    btnSelectAll.addEventListener("click", () => {
      document.querySelectorAll(".cb-item-generate").forEach(cb => {
        cb.checked = true;
        toggleItemGenerate(cb.getAttribute("data-id"), true);
      });
    });
  }
  if (btnDeselectAll) {
    btnDeselectAll.addEventListener("click", () => {
      document.querySelectorAll(".cb-item-generate").forEach(cb => {
        cb.checked = false;
        toggleItemGenerate(cb.getAttribute("data-id"), false);
      });
    });
  }

  // Submit Upload SGK
  const btnSubSgk = document.getElementById("btn-submit-upload-sgk");
  if (btnSubSgk) {
    btnSubSgk.addEventListener("click", async () => {
      const fileInput = document.getElementById("modal-sgk-file");
      const file = fileInput && fileInput.files && fileInput.files[0];
      const subject = document.getElementById("modal-sgk-subject").value;
      const series = document.getElementById("modal-sgk-series").value;
      const grade = document.getElementById("modal-sgk-grade").value;
      const vol = document.getElementById("modal-sgk-volume").value;
      const title = document.getElementById("modal-sgk-title").value;
      if (!subject) return alert("Vui lòng nhập môn học.");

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
          base64,
          filename
        });
        closeModal("modal-upload-sgk");
        loadTextbooks();
        loadOverview();
      } catch (err) {
        alert("Lỗi tải lên SGK: " + err.message);
      }
    });
  }

  // Submit Upload Template
  const btnSubTpl = document.getElementById("btn-submit-upload-template");
  if (btnSubTpl) {
    btnSubTpl.addEventListener("click", async () => {
      const fileInput = document.getElementById("modal-tpl-file");
      const file = fileInput && fileInput.files && fileInput.files[0];
      const subject = document.getElementById("modal-tpl-subject").value;
      const name = document.getElementById("modal-tpl-name").value;
      if (!subject) return alert("Vui lòng nhập môn học.");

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
        closeModal("modal-upload-template");
        loadSubjectTemplates();
        loadOverview();
      } catch (err) {
        alert("Lỗi tải lên mẫu: " + err.message);
      }
    });
  }

  // Load Initial Data
  loadOverview();
  loadBookSeries();
  loadTextbooks();
  loadSubjectTemplates();
  loadSchedules();
});

"use strict";

// --- Global Application State ---
const AppState = {
  currentStep: 1,
  currentProjectId: null,
  project: null,
  sources: [],
  sourcePages: [],
  lessonPlan: null,
  slideDeck: null,
  currentSlideIndex: 0,
  selectedElementId: null,
  saveTimeout: null,
  konvaStage: null,
  konvaLayer: null,
  trTransformer: null,
  undoStack: [],
  redoStack: [],
  activeJobId: null,
  isSaving: false,
  pendingSave: false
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
  if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
  return data;
}

function setSaveBadge(status, text) {
  const badge = document.getElementById("save-status-badge");
  if (!badge) return;
  if (AppState.activeJobId && status === "saved") return;
  badge.className = `status-pill status-${status}`;
  badge.textContent = text;
}

// Auto-save with 800ms debounce and revision synchronization
function triggerAutoSave() {
  if (!AppState.currentProjectId) return;
  setSaveBadge("saving", "Đang lưu...");
  clearTimeout(AppState.saveTimeout);
  AppState.saveTimeout = setTimeout(executeAutoSave, 800);
}

async function executeAutoSave() {
  if (!AppState.currentProjectId) return;
  if (AppState.isSaving) {
    AppState.pendingSave = true;
    return;
  }
  AppState.isSaving = true;
  AppState.pendingSave = false;

  try {
    if (AppState.project) {
      const res = await apiCall(`/api/teacher/projects/${AppState.currentProjectId}`, "PUT", {
        title: AppState.project.title,
        subject: AppState.project.subject,
        grade: AppState.project.grade,
        textbook: AppState.project.textbook,
        duration_minutes: AppState.project.duration_minutes,
        target_slides: AppState.project.target_slides,
        additional_goals: AppState.project.additional_goals,
        class_characteristics: AppState.project.class_characteristics,
        revision: AppState.project.revision
      });
      if (res && res.project) {
        AppState.project.revision = res.project.revision;
      }
    }
    if (AppState.lessonPlan) {
      await apiCall(`/api/teacher/projects/${AppState.currentProjectId}/plan`, "PUT", {
        content: AppState.lessonPlan
      });
    }
    if (AppState.slideDeck) {
      await apiCall(`/api/teacher/projects/${AppState.currentProjectId}/slides`, "PUT", {
        content: AppState.slideDeck
      });
    }
    setSaveBadge("saved", "✓ Đã lưu");
  } catch (err) {
    console.warn("Auto-save attempt failed:", err.message);
    if (err.message && err.message.includes("Xung đột phiên bản")) {
      try {
        const fresh = await apiCall(`/api/teacher/projects/${AppState.currentProjectId}`);
        if (fresh && fresh.project) {
          AppState.project.revision = fresh.project.revision;
          const retry = await apiCall(`/api/teacher/projects/${AppState.currentProjectId}`, "PUT", {
            title: AppState.project.title,
            subject: AppState.project.subject,
            grade: AppState.project.grade,
            textbook: AppState.project.textbook,
            duration_minutes: AppState.project.duration_minutes,
            target_slides: AppState.project.target_slides,
            additional_goals: AppState.project.additional_goals,
            class_characteristics: AppState.project.class_characteristics,
            revision: fresh.project.revision
          });
          if (retry && retry.project) {
            AppState.project.revision = retry.project.revision;
            setSaveBadge("saved", "✓ Đã lưu");
            return;
          }
        }
      } catch (recoverErr) {
        console.error("Auto-recovery error:", recoverErr);
      }
    }
    setSaveBadge("error", "Lỗi lưu");
  } finally {
    AppState.isSaving = false;
    if (AppState.pendingSave) {
      AppState.pendingSave = false;
      setTimeout(executeAutoSave, 300);
    }
  }
}

// --- Step Navigation ---
function goToStep(stepNumber) {
  AppState.currentStep = stepNumber;
  document.querySelectorAll(".step-item").forEach(item => {
    const s = Number(item.getAttribute("data-step"));
    item.classList.toggle("active", s === stepNumber);
    if (s < stepNumber) item.classList.add("completed");
  });

  document.querySelectorAll(".step-view").forEach(v => v.style.display = "none");
  const activeView = document.getElementById(`view-step-${stepNumber}`);
  if (activeView) activeView.style.display = "block";

  const isSlideStep = stepNumber === 4;
  const sidebarTitle = document.getElementById("sidebar-title");
  const projectListEl = document.getElementById("project-list");
  const slideThumbsEl = document.getElementById("slide-thumbnails");
  const rightPanel = document.getElementById("right-panel");

  if (isSlideStep) {
    sidebarTitle.textContent = "🎞️ Danh sách Slide";
    projectListEl.style.display = "none";
    if (rightPanel) rightPanel.style.display = "flex";
    renderSlideThumbnails();
    initKonvaStage();
    renderCurrentSlideOnCanvas();
  } else {
    sidebarTitle.textContent = "📁 Bài giảng đã lưu";
    projectListEl.style.display = "flex";
    slideThumbsEl.style.display = "none";
    if (rightPanel) rightPanel.style.display = "none";
  }

  if (stepNumber === 5) {
    initPresentationPlayer();
  }
}

// --- Project Management ---
async function loadProjects() {
  try {
    const data = await apiCall("/api/teacher/projects");
    const listEl = document.getElementById("project-list");
    listEl.innerHTML = "";
    (data.projects || []).forEach(p => {
      const li = document.createElement("li");
      li.className = `project-card ${p.id === AppState.currentProjectId ? "active" : ""}`;
      li.innerHTML = `
        <div class="project-card-title">${escapeHtml(p.title)}</div>
        <div class="project-card-sub">
          <span>${escapeHtml(p.grade || "")} - ${p.duration_minutes || 35}p</span>
          <span>v${p.revision || 1}</span>
        </div>
      `;
      li.onclick = () => selectProject(p.id);
      listEl.appendChild(li);
    });

    if (data.projects && data.projects.length > 0) {
      if (!AppState.currentProjectId) {
        selectProject(data.projects[0].id);
      }
    } else {
      const res = await apiCall("/api/teacher/projects", "POST", { title: "Bài giảng 1" });
      if (res && res.project) {
        AppState.currentProjectId = res.project.id;
        AppState.project = res.project;
        await loadProjects();
      }
    }
  } catch (err) {
    console.error("Load projects error:", err);
  }
}

async function selectProject(projectId) {
  AppState.currentProjectId = projectId;
  try {
    const data = await apiCall(`/api/teacher/projects/${projectId}`);
    AppState.project = data.project;
    AppState.lessonPlan = data.plan ? data.plan.content : null;
    AppState.slideDeck = data.slides ? data.slides.content : null;
    AppState.sources = data.sources || [];

    // Fill Step 2 Inputs
    document.getElementById("input-title").value = AppState.project.title || "";
    document.getElementById("input-subject").value = AppState.project.subject || "Toán học";
    document.getElementById("input-grade").value = AppState.project.grade || "Tiểu học";
    document.getElementById("input-textbook").value = AppState.project.textbook || "Kết nối tri thức";
    document.getElementById("input-duration").value = AppState.project.duration_minutes || 35;
    document.getElementById("input-target-slides").value = AppState.project.target_slides || 12;
    document.getElementById("input-goals").value = AppState.project.additional_goals || "";
    document.getElementById("input-class-chars").value = AppState.project.class_characteristics || "";

    await loadTemplates(AppState.project.template_id);
    await loadSourcePages(projectId);
    renderLessonPlan();
    loadProjects();
  } catch (err) {
    alert("Lỗi khi tải thông tin bài giảng: " + err.message);
  }
}

async function createNewProject(customTitle) {
  try {
    let title = typeof customTitle === "string" ? customTitle.trim() : null;
    if (!title) {
      try {
        title = prompt("Nhập tên bài giảng mới:", "Bài học mới");
      } catch (_) {
        title = null;
      }
    }
    if (!title) {
      const now = new Date();
      title = "Bài giảng mới " + now.getHours() + ":" + String(now.getMinutes()).padStart(2, "0");
    }
    const res = await apiCall("/api/teacher/projects", "POST", { title: title.trim() });
    await loadProjects();
    selectProject(res.project.id);
    goToStep(1);
  } catch (err) {
    alert("Không thể tạo bài giảng: " + err.message);
  }
}

// --- Source Files & Pages (Step 1) ---
async function loadSourcePages(projectId) {
  try {
    const data = await apiCall(`/api/teacher/projects/${projectId}/pages`);
    AppState.sourcePages = data.pages || [];
    renderPagesGrid();
  } catch (err) {
    console.error("Load pages error:", err);
  }
}

function renderPagesGrid() {
  const grid = document.getElementById("pages-grid");
  grid.innerHTML = "";
  let selectedCount = 0;

  AppState.sourcePages.forEach(p => {
    if (p.selected_for_lesson) selectedCount++;
    const tile = document.createElement("div");
    tile.className = `page-tile ${p.selected_for_lesson ? "selected" : ""}`;
    tile.innerHTML = `
      <input type="checkbox" class="page-checkbox" ${p.selected_for_lesson ? "checked" : ""} />
      <div class="page-preview">
        <div>${escapeHtml(p.text_content.slice(0, 150) || "[Trang ảnh scan]")}</div>
      </div>
      <div style="font-size: 12px; font-weight: 600; display: flex; justify-content: space-between;">
        <span>${escapeHtml(p.page_label)}</span>
        <span style="color: ${p.ocr_status === 'extracted' ? '#34d399' : '#fbbf24'}">
          ${p.ocr_status === 'extracted' ? 'Văn bản' : 'Cần kiểm tra'}
        </span>
      </div>
    `;

    const chk = tile.querySelector(".page-checkbox");
    chk.onchange = async (e) => {
      const isChecked = e.target.checked;
      tile.classList.toggle("selected", isChecked);
      p.selected_for_lesson = isChecked ? 1 : 0;
      await apiCall(`/api/teacher/projects/${AppState.currentProjectId}/pages/${p.id}`, "PATCH", { selected: isChecked });
      updateSelectedPagesCount();
    };

    grid.appendChild(tile);
  });

  updateSelectedPagesCount();
}

function updateSelectedPagesCount() {
  const count = AppState.sourcePages.filter(p => p.selected_for_lesson).length;
  document.getElementById("selected-pages-count").textContent = count;
}

function setupDropzone() {
  const dropzone = document.getElementById("source-dropzone");
  const fileInput = document.getElementById("source-file-input");
  if (!dropzone || !fileInput) return;

  ["dragenter", "dragover"].forEach(evt => {
    dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzone.style.borderColor = "var(--primary)";
      dropzone.style.background = "rgba(59, 130, 246, 0.1)";
    }, false);
  });

  ["dragleave", "drop"].forEach(evt => {
    dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      dropzone.style.borderColor = "#475569";
      dropzone.style.background = "rgba(30, 41, 59, 0.5)";
    }, false);
  });

  dropzone.addEventListener("drop", (e) => {
    const dt = e.dataTransfer;
    if (dt && dt.files && dt.files.length > 0) {
      uploadFile(dt.files[0]);
    }
  }, false);

  fileInput.onchange = (e) => {
    if (e.target.files && e.target.files.length > 0) {
      uploadFile(e.target.files[0]);
    }
  };
}

async function uploadFile(file) {
  if (!file) return;

  // 1. Tự động tạo bài giảng mới nếu chưa có bài nào được chọn
  if (!AppState.currentProjectId) {
    const rawTitle = file.name.replace(/\.[^/.]+$/, "").replace(/[_-]/g, " ").trim();
    const defaultTitle = rawTitle.charAt(0).toUpperCase() + rawTitle.slice(1) || "Bài giảng mới";
    try {
      setSaveBadge("generating", "Đang khởi tạo bài giảng...");
      const res = await apiCall("/api/teacher/projects", "POST", { title: defaultTitle });
      AppState.currentProjectId = res.project.id;
      AppState.project = res.project;
      await loadProjects();
    } catch (err) {
      setSaveBadge("error", "Lỗi tạo bài");
      alert("Không thể khởi tạo bài giảng: " + err.message);
      return;
    }
  }

  const progressBox = document.getElementById("sources-progress");
  const progressText = document.getElementById("sources-progress-text");
  progressBox.style.display = "block";
  progressText.textContent = `Đang tải và xử lý tệp ${file.name}... (Có thể mất vài giây)`;
  setSaveBadge("generating", "Đang đọc SGK...");

  const reader = new FileReader();
  reader.onerror = () => {
    progressBox.style.display = "none";
    setSaveBadge("error", "Lỗi đọc tệp");
    alert("Không thể đọc tệp từ máy tính. Vui lòng thử lại.");
  };

  reader.onload = async () => {
    try {
      const base64 = reader.result;
      await apiCall(`/api/teacher/projects/${AppState.currentProjectId}/sources`, "POST", {
        filename: file.name,
        fileType: file.type || "application/pdf",
        base64
      });
      progressBox.style.display = "none";
      setSaveBadge("saved", "✓ Đã nạp xong tài liệu");
      await loadSourcePages(AppState.currentProjectId);

      // Cập nhật tiêu đề bài nếu đang là mặc định
      const titleInput = document.getElementById("input-title");
      if (titleInput && (!titleInput.value || titleInput.value === "Bài học mới" || titleInput.value === "Bài giảng 1")) {
        const rawTitle = file.name.replace(/\.[^/.]+$/, "").replace(/[_-]/g, " ").trim();
        titleInput.value = rawTitle.charAt(0).toUpperCase() + rawTitle.slice(1);
        syncStep2Inputs();
      }
    } catch (err) {
      progressBox.style.display = "none";
      setSaveBadge("error", "Lỗi tải tệp");
      alert("Lỗi tải tệp lên: " + err.message);
    } finally {
      const fileInput = document.getElementById("source-file-input");
      if (fileInput) fileInput.value = "";
    }
  };
  reader.readAsDataURL(file);
}

// --- Template Management ---
async function loadTemplates(selectedId) {
  try {
    const res = await apiCall("/api/teacher/templates");
    const select = document.getElementById("select-template-id");
    if (!select) return;

    select.innerHTML = "";
    (res.templates || []).forEach(t => {
      const opt = document.createElement("option");
      opt.value = t.id;
      opt.textContent = (t.isBuiltin ? "📄 " : "⭐ ") + t.name;
      select.appendChild(opt);
    });

    const activeId = selectedId || (AppState.project && AppState.project.template_id) || "builtin-primary";
    select.value = activeId;
    updateTemplateBadge(activeId, res.templates || []);
  } catch (_) {}
}

function updateTemplateBadge(activeId, templates = []) {
  const badge = document.getElementById("template-info-badge");
  const text = document.getElementById("template-info-text");
  if (!badge || !text) return;

  if (activeId && !activeId.startsWith("builtin-")) {
    const tpl = templates.find(t => t.id === activeId);
    const countText = (tpl && tpl.mappings && tpl.mappings.paragraphCount) ? ` (${tpl.mappings.paragraphCount} đoạn văn, ${tpl.mappings.tableRowCount || 0} dòng bảng)` : "";
    text.textContent = `✓ Đang áp dụng mẫu: ${tpl ? tpl.name : "Tùy chỉnh"}${countText}`;
    badge.style.display = "flex";
  } else {
    badge.style.display = "none";
  }
}

// --- Step 2: Form Sync ---
function syncStep2Inputs() {
  if (!AppState.project) return;
  AppState.project.title = document.getElementById("input-title").value;
  AppState.project.subject = document.getElementById("input-subject").value;
  AppState.project.grade = document.getElementById("input-grade").value;
  AppState.project.textbook = document.getElementById("input-textbook").value;
  AppState.project.duration_minutes = Number(document.getElementById("input-duration").value);
  AppState.project.target_slides = Number(document.getElementById("input-target-slides").value);
  AppState.project.additional_goals = document.getElementById("input-goals").value;
  AppState.project.class_characteristics = document.getElementById("input-class-chars").value;
  const tplSelect = document.getElementById("select-template-id");
  if (tplSelect && tplSelect.value) {
    AppState.project.template_id = tplSelect.value;
  }
  triggerAutoSave();
}

// --- Step 3: Structured Lesson Plan ---
function renderLessonPlan() {
  const container = document.getElementById("plan-activities-list");
  const objView = document.getElementById("plan-objectives-view");
  if (!container || !objView) return;

  const plan = AppState.lessonPlan;
  if (!plan) {
    objView.innerHTML = "<p style='color: var(--text-muted);'>Chưa có giáo án. Hãy bấm 'Tạo giáo án chuẩn bằng AI' ở Bước 2.</p>";
    container.innerHTML = "";
    return;
  }

  // Objectives
  const objs = plan.objectives || {};
  objView.innerHTML = `
    <div style="font-size: 13px; line-height: 1.6;">
      <div><b>1. Về kiến thức:</b> ${(objs.knowledge || []).join("; ") || "Chưa có"}</div>
      <div><b>2. Về kỹ năng:</b> ${(objs.skills || []).join("; ") || "Chưa có"}</div>
      <div><b>3. Về phẩm chất:</b> ${(objs.qualities || []).join("; ") || "Chưa có"}</div>
    </div>
  `;

  // Activities
  container.innerHTML = "";
  (plan.activities || []).forEach((act, idx) => {
    const card = document.createElement("div");
    card.className = `activity-card ${act.isLocked ? "locked" : ""}`;
    card.innerHTML = `
      <div class="activity-header">
        <span class="activity-title">${escapeHtml(act.name)} (${act.durationMinutes} phút)</span>
        <div class="activity-actions">
          <button class="btn btn-outline btn-sm btn-lock" style="color: ${act.isLocked ? '#fbbf24' : '#94a3b8'}">
            ${act.isLocked ? "🔒 Đã khóa" : "🔓 Chưa khóa"}
          </button>
        </div>
      </div>
      ${act.isAiSupplemented ? '<div style="font-size: 11px; color: #60a5fa; font-style: italic;">[AI đề xuất bổ sung]</div>' : ''}
      <div style="font-size: 13px; line-height: 1.5; margin-top: 4px;">
        <div><b>Hoạt động của GV:</b> <span class="editable-act-gv" contenteditable="true">${escapeHtml(act.teacherActivity || "")}</span></div>
        <div style="margin-top: 4px;"><b>Hoạt động của HS:</b> <span class="editable-act-hs" contenteditable="true">${escapeHtml(act.studentActivity || "")}</span></div>
        ${act.questions && act.questions.length ? `<div style="margin-top: 4px; color: #93c5fd;"><b>Câu hỏi gợi ý:</b> ${act.questions.map(escapeHtml).join("; ")}</div>` : ''}
        ${act.sourceReferences && act.sourceReferences.length ? `<div style="margin-top: 4px; font-size: 11px; color: #34d399;">Nguồn SGK: ${act.sourceReferences.map(r => `Trang ${r.pageNumber}`).join(", ")}</div>` : ''}
      </div>
    `;

    // Lock toggle
    const lockBtn = card.querySelector(".btn-lock");
    lockBtn.onclick = () => {
      act.isLocked = !act.isLocked;
      renderLessonPlan();
      triggerAutoSave();
    };

    // Text edits
    card.querySelector(".editable-act-gv").onblur = (e) => {
      act.teacherActivity = e.target.innerText;
      triggerAutoSave();
    };
    card.querySelector(".editable-act-hs").onblur = (e) => {
      act.studentActivity = e.target.innerText;
      triggerAutoSave();
    };

    container.appendChild(card);
  });
}

// --- Step 4: Konva Slide Canvas ---
function initKonvaStage() {
  const container = document.getElementById("slide-stage");
  if (!container || AppState.konvaStage) return;

  AppState.konvaStage = new Konva.Stage({
    container: "slide-stage",
    width: 960,
    height: 540
  });

  AppState.konvaLayer = new Konva.Layer();
  AppState.konvaStage.add(AppState.konvaLayer);

  AppState.trTransformer = new Konva.Transformer({
    nodes: [],
    boundBoxFunc: (oldBox, newBox) => (newBox.width < 20 || newBox.height < 20 ? oldBox : newBox)
  });
  AppState.konvaLayer.add(AppState.trTransformer);

  // Click stage to deselect
  AppState.konvaStage.on("click tap", (e) => {
    if (e.target === AppState.konvaStage) {
      AppState.trTransformer.nodes([]);
      AppState.selectedElementId = null;
      AppState.konvaLayer.draw();
    }
  });
}

function renderSlideThumbnails() {
  const thumbsContainer = document.getElementById("slide-thumbnails");
  thumbsContainer.innerHTML = "";
  const slides = (AppState.slideDeck && AppState.slideDeck.slides) || [];

  document.getElementById("total-slides-num").textContent = slides.length;
  document.getElementById("current-slide-num").textContent = AppState.currentSlideIndex + 1;

  slides.forEach((s, idx) => {
    const card = document.createElement("li");
    card.className = `thumb-card ${idx === AppState.currentSlideIndex ? "active" : ""}`;
    card.innerHTML = `
      <div class="thumb-preview">
        <span>${escapeHtml(s.title || `Slide ${idx + 1}`)}</span>
      </div>
      <div class="thumb-meta">
        <span>#${idx + 1} (${s.layout})</span>
        <span style="color: #60a5fa;">${(s.transition && s.transition.type) || "fade"}</span>
      </div>
    `;
    card.onclick = () => {
      AppState.currentSlideIndex = idx;
      renderSlideThumbnails();
      renderCurrentSlideOnCanvas();
    };
    thumbsContainer.appendChild(card);
  });
}

function renderCurrentSlideOnCanvas() {
  if (!AppState.konvaLayer) return;
  AppState.konvaLayer.destroyChildren();
  AppState.trTransformer = new Konva.Transformer();
  AppState.konvaLayer.add(AppState.trTransformer);

  const slides = (AppState.slideDeck && AppState.slideDeck.slides) || [];
  const currentSlide = slides[AppState.currentSlideIndex];
  if (!currentSlide) return;

  // Update Right Property Panel
  const transSelect = document.getElementById("prop-slide-trans-type");
  const morphGroup = document.getElementById("morph-options-group");
  const notesText = document.getElementById("prop-slide-notes");

  if (transSelect) transSelect.value = (currentSlide.transition && currentSlide.transition.type) || "fade";
  if (morphGroup) morphGroup.style.display = (transSelect && transSelect.value === "morph") ? "flex" : "none";
  if (notesText) notesText.value = currentSlide.notes || "";

  // Background rect
  const bg = new Konva.Rect({
    x: 0, y: 0, width: 960, height: 540,
    fill: "#1e293b", listening: false
  });
  AppState.konvaLayer.add(bg);

  // Render elements
  const scale = 960 / 1280;
  (currentSlide.elements || []).forEach(el => {
    let node = null;
    if (el.type === "text") {
      node = new Konva.Text({
        id: el.id,
        x: el.x * scale,
        y: el.y * scale,
        width: el.w * scale,
        height: el.h * scale,
        text: el.text || "Văn bản",
        fontSize: (el.fontSize || 24) * scale,
        fontFamily: "Arial",
        fill: el.fontColor || "#ffffff",
        align: el.align || "left",
        draggable: true
      });
    } else if (el.type === "shape" || el.type === "latex") {
      node = new Konva.Rect({
        id: el.id,
        x: el.x * scale,
        y: el.y * scale,
        width: el.w * scale,
        height: el.h * scale,
        fill: el.fillColor || (el.type === "latex" ? "#f1f5f9" : "#3b82f6"),
        stroke: el.strokeColor || "#1d4ed8",
        strokeWidth: el.strokeWidth || 2,
        cornerRadius: el.shapeType === "roundRect" ? 8 : 0,
        draggable: true
      });
    }

    if (node) {
      node.on("click tap", () => {
        AppState.selectedElementId = el.id;
        AppState.trTransformer.nodes([node]);
        AppState.konvaLayer.draw();
        updateElementProps(el);
      });

      node.on("dragend", () => {
        el.x = node.x() / scale;
        el.y = node.y() / scale;
        triggerAutoSave();
      });

      AppState.konvaLayer.add(node);
    }
  });

  AppState.konvaLayer.draw();
}

function updateElementProps(el) {
  const effectSelect = document.getElementById("prop-anim-effect");
  const triggerSelect = document.getElementById("prop-anim-trigger");
  const stableIdInput = document.getElementById("prop-stable-id");

  if (effectSelect) effectSelect.value = (el.animation && el.animation.effect) || "fade";
  if (triggerSelect) triggerSelect.value = (el.animation && el.animation.trigger) || "onClick";
  if (stableIdInput) stableIdInput.value = el.stableId || "";
}

// --- Step 5: Presentation Simulator ---
function initPresentationPlayer() {
  const slides = (AppState.slideDeck && AppState.slideDeck.slides) || [];
  let playerIdx = 0;

  const screen = document.getElementById("player-screen");
  const indicator = document.getElementById("player-slide-indicator");

  function renderPlayerSlide() {
    const s = slides[playerIdx];
    if (!s) return;
    indicator.textContent = `${playerIdx + 1} / ${slides.length}`;

    // Simulate transition effect
    screen.style.transition = "all 0.5s ease";
    screen.style.opacity = "0";

    setTimeout(() => {
      screen.innerHTML = `
        <div style="padding: 30px; width: 100%; height: 100%; display: flex; flex-direction: column; justify-content: center; align-items: center; background: #0f172a;">
          <div style="font-size: 14px; color: #60a5fa; margin-bottom: 8px;">Hiệu ứng chuyển trang: <b>${(s.transition && s.transition.type) || "fade"}</b></div>
          <h1 style="color: #fff; font-size: 32px; margin-bottom: 20px; text-align: center;">${escapeHtml(s.title || `Slide ${playerIdx + 1}`)}</h1>
          <div style="display: flex; gap: 10px; flex-wrap: wrap; justify-content: center;">
            ${(s.elements || []).map(el => `<div style="padding: 10px 18px; background: rgba(59,130,246,0.2); border: 1px solid #3b82f6; border-radius: 6px; font-size: 16px;">${escapeHtml(el.text || el.type)}</div>`).join("")}
          </div>
          ${s.notes ? `<div style="margin-top: 30px; font-size: 13px; color: #94a3b8; font-style: italic;">Lời giảng: ${escapeHtml(s.notes)}</div>` : ''}
        </div>
      `;
      screen.style.opacity = "1";
    }, 150);
  }

  document.getElementById("btn-player-next").onclick = () => {
    if (playerIdx < slides.length - 1) {
      playerIdx++;
      renderPlayerSlide();
    }
  };
  document.getElementById("btn-player-prev").onclick = () => {
    if (playerIdx > 0) {
      playerIdx--;
      renderPlayerSlide();
    }
  };

  renderPlayerSlide();
}

// --- Helper Functions ---
function escapeHtml(str) {
  if (!str) return "";
  return String(str).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

// --- Wire Up Event Listeners ---
window.addEventListener("DOMContentLoaded", () => {
  // Tự động đồng bộ cấu hình AI từ Word/Excel/PowerPoint vào phiên làm việc
  (async function autoSyncOfficePreferences() {
    try {
      const raw = localStorage.getItem("gemini_office_preferences_v2");
      if (raw) {
        const pref = JSON.parse(raw);
        const provider = pref.provider || "google";
        const payload = {
          selectedProvider: provider,
          selectedModel: provider === "google" ? pref.googleModel : pref.routerModel
        };
        if (provider === "google" && pref.apiKey) payload.googleApiKey = pref.apiKey;
        if (provider === "9router" && pref.apiKey) payload.nineRouterApiKey = pref.apiKey;
        await apiCall("/api/teacher/provider-session", "POST", payload);
      }
    } catch (_) {}
  })();

  setupDropzone();
  loadProjects();

  // Navigation Items
  document.querySelectorAll(".step-item").forEach(item => {
    item.onclick = () => {
      const step = Number(item.getAttribute("data-step"));
      goToStep(step);
    };
  });

  // Back to Office Add-in button
  const btnBackAddin = document.getElementById("btn-back-to-addin");
  if (btnBackAddin) {
    btnBackAddin.onclick = () => {
      if (window.parent && window.parent !== window) {
        window.parent.postMessage({ action: "switchTab", tab: "tab-chat" }, "*");
      } else {
        window.location.href = "/taskpane.html";
      }
    };
  }

  // Page selection buttons in Step 1
  const btnSelectAll = document.getElementById("btn-select-all-pages");
  if (btnSelectAll) {
    btnSelectAll.onclick = async () => {
      if (!AppState.currentProjectId || !AppState.sourcePages || !AppState.sourcePages.length) return;
      for (let i = 0; i < AppState.sourcePages.length; i++) {
        AppState.sourcePages[i].selected_for_lesson = 1;
      }
      renderPagesGrid();
      await apiCall("/api/teacher/projects/" + AppState.currentProjectId + "/pages/select-all", "POST", { selectAll: true }).catch(function () {});
    };
  }

  const btnDeselectAll = document.getElementById("btn-deselect-all-pages");
  if (btnDeselectAll) {
    btnDeselectAll.onclick = async () => {
      if (!AppState.currentProjectId || !AppState.sourcePages || !AppState.sourcePages.length) return;
      for (let i = 0; i < AppState.sourcePages.length; i++) {
        AppState.sourcePages[i].selected_for_lesson = 0;
      }
      renderPagesGrid();
      await apiCall("/api/teacher/projects/" + AppState.currentProjectId + "/pages/select-all", "POST", { selectAll: false }).catch(function () {});
    };
  }

  // Buttons between steps (null-safe)
  const btnNewProj = document.getElementById("btn-new-project");
  if (btnNewProj) btnNewProj.onclick = createNewProject;
  const btnToStep2 = document.getElementById("btn-to-step-2");
  if (btnToStep2) btnToStep2.onclick = () => goToStep(2);
  const btnBackStep1 = document.getElementById("btn-back-to-step-1");
  if (btnBackStep1) btnBackStep1.onclick = () => goToStep(1);
  const btnBackStep2 = document.getElementById("btn-back-to-step-2");
  if (btnBackStep2) btnBackStep2.onclick = () => goToStep(2);
  const btnBackStep3 = document.getElementById("btn-back-to-step-3");
  if (btnBackStep3) btnBackStep3.onclick = () => goToStep(3);

  // Step 2 input listeners
  ["input-title", "input-subject", "input-grade", "input-textbook", "input-duration", "input-target-slides", "input-goals", "input-class-chars"].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.oninput = syncStep2Inputs;
  });

  // Step 2 Template Listeners
  const btnUploadTemplate = document.getElementById("btn-upload-template");
  const inputDocxTemplate = document.getElementById("input-docx-template");
  const selectTemplate = document.getElementById("select-template-id");
  const btnRemoveCustom = document.getElementById("btn-remove-custom-template");

  if (btnUploadTemplate && inputDocxTemplate) {
    btnUploadTemplate.onclick = () => inputDocxTemplate.click();
    inputDocxTemplate.onchange = async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      if (!file.name.toLowerCase().endsWith(".docx")) {
        alert("Vui lòng chọn tệp tài liệu Word (.docx).");
        return;
      }
      setSaveBadge("saving", "Đang tải và phân tích mẫu Word...");
      const reader = new FileReader();
      reader.onload = async () => {
        try {
          const res = await apiCall("/api/teacher/templates/upload", "POST", {
            filename: file.name,
            base64: reader.result,
            projectId: AppState.currentProjectId
          });
          setSaveBadge("saved", "✓ Đã tải mẫu Word");
          await loadTemplates(res.template.id);
          if (AppState.project) {
            AppState.project.template_id = res.template.id;
          }
          const count = (res.template.mappings && res.template.mappings.paragraphCount) ? res.template.mappings.paragraphCount : 0;
          alert(`✓ Đã tải mẫu Word "${res.template.name}" thành công!\nAI đã phân tích ${count} đoạn văn và sẽ tạo giáo án theo đúng mẫu này.`);
        } catch (err) {
          setSaveBadge("error", "Lỗi tải mẫu");
          alert("Lỗi tải mẫu Word: " + err.message);
        } finally {
          inputDocxTemplate.value = "";
        }
      };
      reader.readAsDataURL(file);
    };
  }

  if (selectTemplate) {
    selectTemplate.onchange = () => {
      syncStep2Inputs();
      apiCall("/api/teacher/templates").then(res => {
        updateTemplateBadge(selectTemplate.value, res.templates || []);
      });
    };
  }

  if (btnRemoveCustom) {
    btnRemoveCustom.onclick = () => {
      if (selectTemplate) {
        selectTemplate.value = "builtin-primary";
        syncStep2Inputs();
        updateTemplateBadge("builtin-primary");
      }
    };
  }

  // AI Generation triggers
  document.getElementById("btn-create-plan-ai").onclick = async () => {
    syncStep2Inputs();
    AppState.activeJobId = "plan_generate";
    setSaveBadge("generating", "AI đang soạn giáo án...");
    try {
      const res = await apiCall("/api/teacher/jobs", "POST", {
        projectId: AppState.currentProjectId,
        type: "plan_generate"
      });
      pollJob(res.job.id, (result) => {
        AppState.lessonPlan = result.plan;
        renderLessonPlan();
        setSaveBadge("saved", "✓ Giáo án đã tạo");
        goToStep(3);
      });
    } catch (err) {
      AppState.activeJobId = null;
      setSaveBadge("error", "Lỗi tạo giáo án");
      alert("Lỗi AI: " + err.message);
    }
  };

  document.getElementById("btn-regen-unlocked-plan").onclick = async () => {
    setSaveBadge("generating", "AI đang tạo lại phần chưa khóa...");
    try {
      const res = await apiCall("/api/teacher/jobs", "POST", {
        projectId: AppState.currentProjectId,
        type: "plan_generate"
      });
      pollJob(res.job.id, (result) => {
        AppState.lessonPlan = result.plan;
        renderLessonPlan();
        setSaveBadge("saved", "✓ Đã cập nhật giáo án");
      });
    } catch (err) {
      alert("Lỗi: " + err.message);
    }
  };

  document.getElementById("btn-to-step-4-create-slides").onclick = async () => {
    setSaveBadge("generating", "AI đang thiết kế Slide...");
    try {
      const res = await apiCall("/api/teacher/jobs", "POST", {
        projectId: AppState.currentProjectId,
        type: "slide_generate"
      });
      pollJob(res.job.id, (result) => {
        AppState.slideDeck = result.slides;
        setSaveBadge("saved", "✓ Slide đã tạo");
        goToStep(4);
      });
    } catch (err) {
      // Fallback directly to step 4 if slides already exist
      if (AppState.slideDeck) {
        goToStep(4);
      } else {
        alert("Lỗi tạo slide: " + err.message);
      }
    }
  };

  document.getElementById("btn-to-step-5").onclick = () => goToStep(5);

  // Export buttons
  document.getElementById("btn-export-word-direct").onclick = async () => {
    exportDocx();
  };
  document.getElementById("btn-export-docx").onclick = async () => {
    exportDocx();
  };
  document.getElementById("btn-export-pptx").onclick = async () => {
    exportPptx();
  };

  // AI Settings Modal & Synchronization
  function toggleTeacherProviderRows(provider) {
    const rowG = document.getElementById("row-google-key");
    const rowR = document.getElementById("row-router-key");
    const rowM = document.getElementById("row-router-model");
    if (rowG) rowG.style.display = provider === "google" ? "flex" : "none";
    if (rowR) rowR.style.display = provider === "google" ? "none" : "flex";
    if (rowM) rowM.style.display = provider === "google" ? "none" : "flex";
  }

  const providerSelect = document.getElementById("setting-provider");
  if (providerSelect) {
    providerSelect.onchange = () => toggleTeacherProviderRows(providerSelect.value);
  }

  async function loadTeacherSharedConfig() {
    try {
      const res = await fetch("/api/shared-config");
      if (res.ok) {
        const shared = await res.json();
        const provider = shared.provider || "9router";
        if (providerSelect) providerSelect.value = provider;
        if (shared.apiKey && !shared.apiKey.startsWith("sk-test-")) {
          if (provider === "google") {
            const gEl = document.getElementById("setting-google-key");
            if (gEl) gEl.value = shared.apiKey;
          } else {
            const rEl = document.getElementById("setting-router-key");
            if (rEl) rEl.value = shared.apiKey;
          }
        }
        if (shared.routerModel) {
          const mEl = document.getElementById("setting-router-model");
          if (mEl) mEl.value = shared.routerModel;
        }
        toggleTeacherProviderRows(provider);
      }
    } catch (_) {}
  }

  document.getElementById("btn-api-settings").onclick = async () => {
    const modal = document.getElementById("modal-settings");
    modal.style.display = "flex";
    await loadTeacherSharedConfig();
  };

  document.getElementById("btn-close-settings").onclick = () => {
    document.getElementById("modal-settings").style.display = "none";
  };

  document.getElementById("btn-save-settings").onclick = async () => {
    const provider = document.getElementById("setting-provider").value;
    const gKey = document.getElementById("setting-google-key").value.trim();
    const rKey = document.getElementById("setting-router-key").value.trim();
    const rModelEl = document.getElementById("setting-router-model");
    const rModel = rModelEl ? rModelEl.value.trim() : "ag/gemini-3.8-flash-high";
    const activeKey = provider === "google" ? gKey : rKey;
    if (activeKey && activeKey.startsWith("sk-test-")) {
      alert("Khóa API không hợp lệ.");
      return;
    }

    try {
      await fetch("/api/shared-config", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          provider: provider,
          apiKey: activeKey,
          routerModel: rModel || "ag/gemini-3.7-flash-high",
          googleModel: "gemini-2.5-flash"
        })
      });

      await apiCall("/api/teacher/provider-session", "POST", {
        selectedProvider: provider,
        googleApiKey: gKey,
        nineRouterApiKey: rKey,
        selectedModel: provider === "google" ? "gemini-2.5-flash" : rModel
      });

      try {
        const raw = localStorage.getItem("gemini_office_preferences_v2");
        const pref = raw ? JSON.parse(raw) : {
          provider: "9router",
          googleModel: "gemini-2.5-flash",
          routerModel: "ag/gemini-3.7-flash-high",
          temperature: 0.1,
          theme: "dark"
        };
        pref.provider = provider;
        if (activeKey) pref.apiKey = activeKey;
        if (rModel) pref.routerModel = rModel;
        localStorage.setItem("gemini_office_preferences_v2", JSON.stringify(pref));
      } catch (_) {}

      document.getElementById("modal-settings").style.display = "none";
      alert("Đã lưu và đồng bộ cấu hình AI cho cả Word, Excel, PowerPoint Add-in và Web Soạn bài!");
    } catch (err) {
      alert("Lỗi khi lưu cấu hình: " + err.message);
    }
  };

  // Nạp cấu hình AI chia sẻ ngay khi tải trang
  loadTeacherSharedConfig();

  // Canvas editing buttons
  document.getElementById("btn-add-slide").onclick = () => {
    if (!AppState.slideDeck) AppState.slideDeck = { projectId: AppState.currentProjectId, slides: [] };
    const newSlide = {
      id: `sld-${Date.now()}`,
      slideNumber: AppState.slideDeck.slides.length + 1,
      layout: "text_image",
      title: "Slide mới",
      transition: { type: "fade", durationMs: 500 },
      elements: [
        {
          id: `el-${Date.now()}`,
          type: "text",
          x: 100, y: 100, w: 600, h: 80,
          text: "Tiêu đề nội dung slide",
          fontSize: 32, fontColor: "#ffffff"
        }
      ]
    };
    AppState.slideDeck.slides.push(newSlide);
    AppState.currentSlideIndex = AppState.slideDeck.slides.length - 1;
    renderSlideThumbnails();
    renderCurrentSlideOnCanvas();
    triggerAutoSave();
  };

  document.getElementById("btn-add-text").onclick = () => {
    const slides = (AppState.slideDeck && AppState.slideDeck.slides) || [];
    const s = slides[AppState.currentSlideIndex];
    if (!s) return;
    s.elements.push({
      id: `el-${Date.now()}`,
      type: "text",
      x: 200, y: 200, w: 400, h: 60,
      text: "Nhập nội dung mới ở đây",
      fontSize: 20, fontColor: "#ffffff"
    });
    renderCurrentSlideOnCanvas();
    triggerAutoSave();
  };

  document.getElementById("btn-add-shape").onclick = () => {
    const slides = (AppState.slideDeck && AppState.slideDeck.slides) || [];
    const s = slides[AppState.currentSlideIndex];
    if (!s) return;
    s.elements.push({
      id: `el-${Date.now()}`,
      type: "shape",
      shapeType: "roundRect",
      x: 300, y: 200, w: 250, h: 150,
      fillColor: "#2563eb", strokeColor: "#1d4ed8", strokeWidth: 2,
      text: "Hộp kiến thức"
    });
    renderCurrentSlideOnCanvas();
    triggerAutoSave();
  };

  const btnDelSlide = document.getElementById("btn-del-slide");
  if (btnDelSlide) {
    btnDelSlide.onclick = () => {
      const slides = (AppState.slideDeck && AppState.slideDeck.slides) || [];
      if (slides.length <= 1) {
        alert("Bài giảng cần có ít nhất 1 slide.");
        return;
      }
      slides.splice(AppState.currentSlideIndex, 1);
      if (AppState.currentSlideIndex >= slides.length) {
        AppState.currentSlideIndex = slides.length - 1;
      }
      slides.forEach((s, i) => { s.slideNumber = i + 1; });
      renderSlideThumbnails();
      renderCurrentSlideOnCanvas();
      triggerAutoSave();
    };
  }

  const btnAddLatex = document.getElementById("btn-add-latex");
  if (btnAddLatex) {
    btnAddLatex.onclick = () => {
      const slides = (AppState.slideDeck && AppState.slideDeck.slides) || [];
      const s = slides[AppState.currentSlideIndex];
      if (!s) return;
      if (!s.elements) s.elements = [];
      s.elements.push({
        id: `el-${Date.now()}`,
        type: "latex",
        x: 250, y: 220, w: 350, h: 80,
        text: "E = mc^2",
        fontSize: 28, fontColor: "#ffffff",
        fillColor: "#1e293b", strokeColor: "#3b82f6", strokeWidth: 2
      });
      renderCurrentSlideOnCanvas();
      triggerAutoSave();
    };
  }

  const btnGenImg = document.getElementById("btn-gen-image-ai");
  if (btnGenImg) {
    btnGenImg.onclick = async () => {
      let promptText = null;
      try {
        promptText = prompt("Mô tả hình ảnh minh họa cần tạo bằng AI:", "Thí nghiệm khoa học trực quan cho học sinh");
      } catch (_) {
        promptText = "Thí nghiệm khoa học trực quan cho học sinh";
      }
      if (!promptText) return;
      setSaveBadge("generating", "Đang tạo ảnh AI...");
      try {
        const res = await apiCall("/api/generate-image", "POST", { prompt: promptText });
        const slides = (AppState.slideDeck && AppState.slideDeck.slides) || [];
        const s = slides[AppState.currentSlideIndex];
        if (s && res && res.imageUrl) {
          if (!s.elements) s.elements = [];
          s.elements.push({
            id: `el-${Date.now()}`,
            type: "image",
            x: 200, y: 150, w: 400, h: 250,
            src: res.imageUrl
          });
          renderCurrentSlideOnCanvas();
          triggerAutoSave();
          setSaveBadge("saved", "✓ Đã thêm ảnh AI");
        }
      } catch (err) {
        setSaveBadge("error", "Lỗi tạo ảnh");
        alert("Không thể tạo ảnh AI: " + err.message);
      }
    };
  }

  // Step 4 Inspector Field Listeners
  const transSelect = document.getElementById("prop-slide-trans-type");
  const morphGroup = document.getElementById("morph-options-group");
  const morphOptSelect = document.getElementById("prop-slide-morph-opt");
  const notesText = document.getElementById("prop-slide-notes");
  const effectSelect = document.getElementById("prop-anim-effect");
  const triggerSelect = document.getElementById("prop-anim-trigger");
  const stableIdInput = document.getElementById("prop-stable-id");

  if (transSelect) {
    transSelect.onchange = () => {
      const slides = (AppState.slideDeck && AppState.slideDeck.slides) || [];
      const s = slides[AppState.currentSlideIndex];
      if (s) {
        if (!s.transition) s.transition = { durationMs: 500 };
        s.transition.type = transSelect.value;
        if (morphGroup) morphGroup.style.display = transSelect.value === "morph" ? "flex" : "none";
        triggerAutoSave();
        renderSlideThumbnails();
      }
    };
  }

  if (morphOptSelect) {
    morphOptSelect.onchange = () => {
      const slides = (AppState.slideDeck && AppState.slideDeck.slides) || [];
      const s = slides[AppState.currentSlideIndex];
      if (s) {
        if (!s.transition) s.transition = { type: "morph", durationMs: 800 };
        s.transition.morphOption = morphOptSelect.value;
        triggerAutoSave();
      }
    };
  }

  if (notesText) {
    notesText.oninput = () => {
      const slides = (AppState.slideDeck && AppState.slideDeck.slides) || [];
      const s = slides[AppState.currentSlideIndex];
      if (s) {
        s.notes = notesText.value;
        triggerAutoSave();
      }
    };
  }

  function getSelectedElement() {
    if (!AppState.selectedElementId) return null;
    const slides = (AppState.slideDeck && AppState.slideDeck.slides) || [];
    const s = slides[AppState.currentSlideIndex];
    if (!s) return null;
    return (s.elements || []).find(el => el.id === AppState.selectedElementId);
  }

  if (effectSelect) {
    effectSelect.onchange = () => {
      const el = getSelectedElement();
      if (el) {
        if (!el.animation) el.animation = {};
        el.animation.effect = effectSelect.value;
        triggerAutoSave();
      }
    };
  }

  if (triggerSelect) {
    triggerSelect.onchange = () => {
      const el = getSelectedElement();
      if (el) {
        if (!el.animation) el.animation = {};
        el.animation.trigger = triggerSelect.value;
        triggerAutoSave();
      }
    };
  }

  if (stableIdInput) {
    stableIdInput.oninput = () => {
      const el = getSelectedElement();
      if (el) {
        el.stableId = stableIdInput.value.trim();
        triggerAutoSave();
      }
    };
  }
});

async function exportDocx() {
  setSaveBadge("generating", "Đang xuất Word...");
  try {
    const res = await apiCall("/api/teacher/jobs", "POST", {
      projectId: AppState.currentProjectId,
      type: "export_docx"
    });
    pollJob(res.job.id, (result) => {
      setSaveBadge("saved", "✓ Đã xuất Word");
      window.open(result.artifact.downloadUrl, "_blank");
    });
  } catch (err) {
    alert("Lỗi xuất Word: " + err.message);
  }
}

async function exportPptx() {
  setSaveBadge("generating", "Đang xuất PowerPoint...");
  try {
    const res = await apiCall("/api/teacher/jobs", "POST", {
      projectId: AppState.currentProjectId,
      type: "export_pptx"
    });
    pollJob(res.job.id, (result) => {
      setSaveBadge("saved", "✓ Đã xuất PowerPoint");
      window.open(result.artifact.downloadUrl, "_blank");
    });
  } catch (err) {
    alert("Lỗi xuất PowerPoint: " + err.message);
  }
}

function pollJob(jobId, onDone) {
  AppState.activeJobId = jobId;
  const timer = setInterval(async () => {
    try {
      const res = await apiCall(`/api/teacher/jobs/${jobId}`);
      if (res.job.status === "completed") {
        clearInterval(timer);
        AppState.activeJobId = null;
        onDone(res.job.result);
      } else if (res.job.status === "failed" || res.job.status === "cancelled" || res.job.status === "interrupted") {
        clearInterval(timer);
        AppState.activeJobId = null;
        setSaveBadge("error", "Lỗi tạo nội dung");
        alert(res.job.message || "Tác vụ thất bại");
      }
    } catch (_) {
      clearInterval(timer);
      AppState.activeJobId = null;
    }
  }, 1000);
}

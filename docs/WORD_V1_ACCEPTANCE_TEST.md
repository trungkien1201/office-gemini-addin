# Word Lesson Plan V1: Acceptance Test Manual Checklist

This document details the end-to-end acceptance testing procedures for real-world Vietnamese teachers and QA evaluators testing **Word Lesson Plan V1**.

---

## Pre-requisites & Environment

1. **Server Running**:
   ```bash
   npm start
   ```
   Confirm server is listening at `https://localhost:3000` (or configured host/port).
2. **Taskpane / Web UI**: Open `https://localhost:3000/teacher` in browser or sideload within Microsoft Word 2019/365.
3. **Test Assets Required**:
   - 1 genuine Ministry of Education (Bộ GD&ĐT) Textbook PDF (SGK Toán or Tiếng Việt lớp 4/5 - Kết nối tri thức or Cánh diều).
   - 1 genuine school weekly teaching schedule document (.docx or .pdf).
   - 1 genuine primary/secondary school lesson plan Word template (.docx) with school crest/logo, header/footer, and signature blocks.

---

## Acceptance Test Scenarios

### Scenario A: Upload Real SGK PDF
1. Navigate to **Thư viện Sách Giáo Khoa**.
2. Upload a genuine textbook PDF file (e.g. `Toan_4_Tap_1_KNTT.pdf`).
3. **Verify**:
   - Upload progress completes without network timeouts.
   - Background indexing job transitions: `queued` -> `processing` -> `completed`.
   - Table of contents and lesson index are parsed accurately.
   - Page count and indexed chunks match the physical textbook.

---

### Scenario B: Upload Real Weekly Teaching Plan
1. Navigate to **Kế hoạch giảng dạy tuần**.
2. Select and upload a weekly schedule document (`Ke_hoach_tuan_24.docx` or `.pdf`).
3. **Verify**:
   - File is accepted and stored in isolated storage (`schedules/`).
   - Parsing job starts automatically.

---

### Scenario C: Parse Schedule
1. Inspect the parsed schedule view.
2. **Verify**:
   - Days of the week (Thứ Hai to Thứ Sáu) and period numbers (Tiết 1 to Tiết 5) are extracted in chronological sequence.
   - Specialist subjects (Mỹ thuật, Âm nhạc, Thể dục, Tiếng Anh) are detected with `teacher_type: specialist` (GVBM).
   - Homeroom subjects (Toán, Tiếng Việt, Đạo đức, Tự nhiên & Xã hội) are identified for plan generation.
   - Schedule item count matches the source timetable.

---

### Scenario D: Resolve Textbook Lesson
1. Check automatic lesson candidate resolution for homeroom schedule items.
2. **Verify**:
   - Lesson titles in schedule are mapped to indexed textbook chapters/lessons.
   - Match confidence score (`high`, `medium`, `low`) is displayed clearly.
   - If confidence is below threshold, manual search/override dropdown allows selecting the correct lesson candidate.

---

### Scenario E: Generate Grounded Lesson Plan
1. Trigger generation for a resolved lesson plan item.
2. **Verify**:
   - AI generation completes following Công văn 2345 / Bộ GD&ĐT structure (Mục tiêu, Thiết bị dạy học, Tiến trình dạy học, Hoạt động học).
   - **Grounding Validation**: Content strictly references cited SGK pages and concepts with zero pedagogical hallucination.
   - **Duration Planner**: Total activity minutes sum exactly to standard period duration (35 or 45 mins).
   - Generated plan status shows `passed` or `review`.
   - If `review`, teacher review approval button functions and persists timestamp in database.

---

### Scenario F: Upload Real School Word Template
1. Navigate to **Mẫu giáo án Word (Templates)**.
2. Upload a school-specific `.docx` template.
3. **Verify**:
   - File is stored securely in `templates/` directory.
   - Analyzer decomposes document into sections, tables, paragraph styles, and run formatting.

---

### Scenario G: Analyze / Mapping Review
1. Open the Template Mapping Review modal.
2. **Verify**:
   - Activity table prototype row is correctly detected.
   - Teacher column (Hoạt động của giáo viên) and Student column (Hoạt động của học sinh) are correctly mapped.
   - Section headers (I. Yêu cầu cần đạt, II. Đồ dùng dạy học, III. Các hoạt động dạy học, IV. Điều chỉnh sau bài dạy) are detected.
   - Confirming or updating mapping persists cleanly in database without mutating the original template binary.

---

### Scenario H: Render Single Word Plan
1. In schedule item actions, click **Xuất Word**.
2. Wait for rendering to complete (sub-second execution without AI calls).
3. **Verify**:
   - Status transitions to `READY`.
   - Download link is generated.
   - Re-rendering with unchanged inputs returns cached artifact immediately.

---

### Scenario I: Open Rendered DOCX in Microsoft Word (Desktop/365)
Open the downloaded `.docx` document in Microsoft Word on Windows or macOS.

Conduct thorough visual and structural inspection:
- [ ] **Header & Footer**: School name, department, academic year, and page numbering match template.
- [ ] **Logo & Images**: School crest and embedded header graphics remain crisp with correct aspect ratio.
- [ ] **Fonts & Typestyles**: Times New Roman / Arial font families, sizes, bolding, and colors preserved.
- [ ] **Merged Cells**: Horizontal headers and complex table layouts do not break or misalign.
- [ ] **Table Borders**: Internal gridlines and outer borders render exactly as formatted in template.
- [ ] **Vietnamese Characters**: Full Unicode diacritics (ă, â, đ, ê, ô, ơ, ư and tone marks) render without font substitution or glyph corruption.
- [ ] **Page Breaks & Spacing**: Margins (Top, Bottom, Left, Right) and explicit section breaks conform to template rules.
- [ ] **Signature Rows**: Principal and Teacher signature blocks at the end of the document remain intact and properly positioned.

---

### Scenario J: Render Entire Week
1. Navigate to **Xuất giáo án tuần**.
2. Click **Tạo các Word còn thiếu**.
3. **Verify**:
   - Concurrency-bounded renderer processes all unrendered or stale lesson plans.
   - Execution is purely local OOXML manipulation with **zero AI/LLM calls**.
   - Specialist teacher items are skipped (`SKIPPED_SPECIALIST`) and do not fail the batch.
   - Progress indicators show real-time completion counts.

---

### Scenario K: Download Weekly ZIP
1. Click **Tạo bộ giáo án tuần** and download the ZIP file.
2. Extract the ZIP archive and inspect contents.
3. **Verify**:
   - Files are sorted chronologically: e.g. `01_ThuHai_Tiet1_Toan_Bai-1.docx`, `02_ThuHai_Tiet2_TiengViet_...`.
   - Manifest file (`manifest.json`) accurately reflects all included files, dates, subjects, and hashes.
   - Every `.docx` inside the archive opens cleanly in Word without error prompts.

---

### Scenario L: Partial Export
1. On a schedule with some ungenerated lessons or pending QA reviews, attempt export with `allowPartial: true`.
2. **Verify**:
   - System produces a partial ZIP containing all ready lessons.
   - Excluded items are documented in the manifest warnings with appropriate status codes (`PLAN_MISSING`, `PLAN_QA_REVIEW_REQUIRED`).
   - Downloading subsequent partial ZIP operates without `EXPORT_MODE_CHANGED` errors.

---

### Scenario M: Cancel / Retry Jobs
1. Start an asynchronous batch operation (e.g. bulk rendering or indexing) and click **Hủy bỏ (Cancel)**.
2. **Verify**:
   - Job is marked `cancelled` in queue and halts execution cleanly.
   - Retrying the job restarts from clean state without orphaned locks or temporary file leaks.
   - Existing valid artifacts are preserved and never overwritten by interrupted attempts.

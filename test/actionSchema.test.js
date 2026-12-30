"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const ActionSchema = require("../src/actionSchema");

test("ActionSchema - validateAction cho phép 5 loại hành động trong allowlist", () => {
  const a1 = ActionSchema.validateAction({ type: "replaceSelection", newText: "Văn bản mới", reason: "Sửa lỗi" });
  assert.equal(a1.type, "replaceSelection");
  assert.equal(a1.newText, "Văn bản mới");

  const a2 = ActionSchema.validateAction({ type: "insertAfterSelection", text: "Chèn thêm", reason: "Bổ sung" });
  assert.equal(a2.type, "insertAfterSelection");
  assert.equal(a2.text, "Chèn thêm");

  const a3 = ActionSchema.validateAction({ type: "replaceExactMatch", findText: "Cũ", replaceText: "Mới", occurrenceIndex: 1 });
  assert.equal(a3.type, "replaceExactMatch");
  assert.equal(a3.findText, "Cũ");
  assert.equal(a3.replaceText, "Mới");
  assert.equal(a3.occurrenceIndex, 1);

  const a4 = ActionSchema.validateAction({ type: "formatSelection", format: { bold: true, heading: "Heading2" } });
  assert.equal(a4.type, "formatSelection");
  assert.equal(a4.format.bold, true);
  assert.equal(a4.format.heading, "Heading2");

  const a5 = ActionSchema.validateAction({ type: "updateExcelRange", values: [[1, 2], [3, 4]], rangeAddress: "A1:B2" });
  assert.equal(a5.type, "updateExcelRange");
  assert.equal(a5.values.length, 2);
  assert.equal(a5.preserveFormulas, true);
});

test("ActionSchema - loại bỏ các hành động ngoài allowlist mà không crash", () => {
  assert.equal(ActionSchema.validateAction({ type: "deleteAll" }), null);
  assert.equal(ActionSchema.validateAction({ type: "executeMacro" }), null);

  const payload = ActionSchema.validateActionPayload({
    actions: [
      { type: "deleteAll" },
      { type: "replaceSelection", newText: "Văn bản chuẩn" }
    ]
  });
  assert.equal(payload.actions.length, 1);
  assert.equal(payload.actions[0].type, "replaceSelection");
});

test("ActionSchema - tự động giới hạn tối đa MAX_ACTIONS hành động một cách an toàn", () => {
  const many = [];
  for (let i = 0; i < 25; i++) {
    many.push({ type: "replaceSelection", newText: "text " + i });
  }
  const payload = ActionSchema.validateActionPayload({ actions: many });
  assert.equal(payload.actions.length, ActionSchema.MAX_ACTIONS);
});

test("ActionSchema - parseAIResponse xử lý văn bản thuần túy không có JSON", () => {
  const raw = "Chào bạn! Đây là câu trả lời giải thích thông thường không có hành động.";
  const res = ActionSchema.parseAIResponse(raw);
  assert.equal(res.hasActions, false);
  assert.equal(res.actions.length, 0);
  assert.equal(res.message, raw);
});

test("ActionSchema - parseAIResponse bóc tách JSON bọc trong markdown codeblock", () => {
  const raw = "Dưới đây là phương án sửa:\n```json\n{\n  \"message\": \"Đã sửa điều khoản 3\",\n  \"actions\": [\n    {\n      \"type\": \"replaceExactMatch\",\n      \"findText\": \"2025\",\n      \"replaceText\": \"2026\",\n      \"reason\": \"Cập nhật năm hiệu lực\"\n    }\n  ]\n}\n```\nBạn xem nhé.";
  const res = ActionSchema.parseAIResponse(raw);
  assert.equal(res.hasActions, true);
  assert.equal(res.actions.length, 1);
  assert.equal(res.actions[0].type, "replaceExactMatch");
  assert.equal(res.actions[0].findText, "2025");
  assert.equal(res.actions[0].replaceText, "2026");
  assert.equal(res.message, "Đã sửa điều khoản 3");
});

test("ActionSchema - validateSafeFormula chặn các công thức nguy hiểm và cho phép công thức an toàn", () => {
  // An toàn
  assert.equal(ActionSchema.validateSafeFormula("=RC[-2]*RC[-1]").isValid, true);
  assert.equal(ActionSchema.validateSafeFormula("=INDEX(Sheet2!C1:C10, MATCH(RC[-1], Sheet2!C2:C10, 0))").isValid, true);
  assert.equal(ActionSchema.validateSafeFormula("=SUM(A1:A10)").isValid, true);
  assert.equal(ActionSchema.validateSafeFormula("=IFERROR(RC[-1]/RC[-2], 0)").isValid, true);

  // Không an toàn hoặc sai quy chuẩn
  assert.equal(ActionSchema.validateSafeFormula("RC[-2]*RC[-1]").isValid, false); // Không bắt đầu bằng =
  assert.equal(ActionSchema.validateSafeFormula("=").isValid, false); // Rỗng
  assert.equal(ActionSchema.validateSafeFormula("=WEBSERVICE(\"http://evil.com\")").isValid, false);
  assert.equal(ActionSchema.validateSafeFormula("=FILTERXML(A1, \"//a\")").isValid, false);
  assert.equal(ActionSchema.validateSafeFormula("=HYPERLINK(\"http://evil.com\")").isValid, false);
  assert.equal(ActionSchema.validateSafeFormula("=CALL(\"kernel32\",\"WinExec\",\"J\")").isValid, false);
  assert.equal(ActionSchema.validateSafeFormula("=cmd|'/c calc'!A1").isValid, false);
  assert.equal(ActionSchema.validateSafeFormula("=[Book1.xlsx]Sheet1!A1").isValid, false);
  assert.equal(ActionSchema.validateSafeFormula("=LAMBDA(x, x*2)(5)").isValid, false); // Chặn Office 365 Dynamic Arrays / LAMBDA
  assert.equal(ActionSchema.validateSafeFormula("=LET(a, 1, a+1)").isValid, false);
  assert.equal(ActionSchema.validateSafeFormula("=XLOOKUP(A1, B:B, C:C)").isValid, false); // Chặn hàm không hỗ trợ trên Excel 2019
  assert.equal(ActionSchema.validateSafeFormula("=FILTER(A1:B10, A1:A10>0)").isValid, false);
});

test("ActionSchema - validateAction cho writeFormulaPlan và insertExcelColumn", () => {
  const fPlan = ActionSchema.validateAction({
    type: "writeFormulaPlan",
    sheetName: "DoanhThu",
    targetAddress: "C2:C10",
    formulasR1C1: "=RC[-2]*RC[-1]",
    targetFingerprint: "DoanhThu|A1:C10|10|3|SP01",
    oldFormulaPreview: "",
    newFormulaPreview: "=RC[-2]*RC[-1]",
    reason: "Tính thành tiền"
  });
  assert.ok(fPlan);
  assert.equal(fPlan.type, "writeFormulaPlan");
  assert.equal(fPlan.sheetName, "DoanhThu");
  assert.equal(fPlan.targetAddress, "C2:C10");
  assert.equal(fPlan.formulasR1C1, "=RC[-2]*RC[-1]");

  const insCol = ActionSchema.validateAction({
    type: "insertExcelColumn",
    sheetName: "BáoCáo",
    columnIndex: 3,
    headerTitle: "Thuế VAT",
    formulasR1C1: "=RC[-1]*0.1",
    targetFingerprint: "BáoCáo|A1:D20|20|4|Mã",
    reason: "Thêm cột thuế"
  });
  assert.ok(insCol);
  assert.equal(insCol.type, "insertExcelColumn");
  assert.equal(insCol.columnIndex, 3);
  assert.equal(insCol.headerTitle, "Thuế VAT");
  assert.equal(insCol.formulasR1C1, "=RC[-1]*0.1");
});

test("ActionSchema - updateExcelRange tự động escape công thức bắt đầu bằng =", () => {
  const updated = ActionSchema.validateAction({
    type: "updateExcelRange",
    rangeAddress: "A1:A2",
    values: [["=SUM(B1:B10)"], ["Chuỗi bình thường"]]
  });
  assert.ok(updated);
  assert.equal(updated.values[0][0], "'=SUM(B1:B10)");
  assert.equal(updated.values[1][0], "Chuỗi bình thường");
});

test("ActionSchema - validateAction cho setDataValidation", () => {
  // 1. Data Validation dạng danh sách Dropdown với nguồn là dải ô tham chiếu
  const dvRange = ActionSchema.validateAction({
    type: "setDataValidation",
    sheetName: "Sheet1",
    targetAddress: "D9:D100",
    validationType: "list",
    source: "=Sheet1!$N$9:$N$100",
    prompt: { title: "Chọn biển số", message: "Vui lòng chọn từ danh sách" },
    errorAlert: { style: "Stop", title: "Lỗi", message: "Biển số không hợp lệ" },
    reason: "Tạo danh sách Dropdown biển số xe"
  });
  assert.ok(dvRange);
  assert.equal(dvRange.type, "setDataValidation");
  assert.equal(dvRange.sheetName, "Sheet1");
  assert.equal(dvRange.targetAddress, "D9:D100");
  assert.equal(dvRange.validationType, "list");
  assert.equal(dvRange.source, "=Sheet1!$N$9:$N$100");
  assert.equal(dvRange.showDropdown, true);
  assert.equal(dvRange.prompt.title, "Chọn biển số");
  assert.equal(dvRange.errorAlert.style, "Stop");

  // 2. Data Validation dạng danh sách chuỗi giá trị cố định hoặc mảng
  const dvList = ActionSchema.validateAction({
    type: "setDataValidation",
    sheetName: "NhânSự",
    targetAddress: "B2:B50",
    validationType: "list",
    source: ["Nam", "Nữ", "Khác"]
  });
  assert.ok(dvList);
  assert.equal(dvList.source, "Nam, Nữ, Khác");

  // 3. Chặn mã độc hoặc DDE trong Data Validation
  const dvEvil = ActionSchema.validateAction({
    type: "setDataValidation",
    sheetName: "Sheet1",
    targetAddress: "A1",
    validationType: "list",
    source: "=WEBSERVICE(\"http://attacker.com\")"
  });
  assert.equal(dvEvil, null);

  const dvPipe = ActionSchema.validateAction({
    type: "setDataValidation",
    sheetName: "Sheet1",
    targetAddress: "A1",
    validationType: "list",
    source: "cmd|'/c calc'!A1"
  });
  assert.equal(dvPipe, null);

  // 4. Data Validation dạng số nguyên (wholeNumber)
  const dvNum = ActionSchema.validateAction({
    type: "setDataValidation",
    sheetName: "Kho",
    targetAddress: "C2:C100",
    validationType: "wholeNumber",
    operator: "Between",
    formula1: "1",
    formula2: "100"
  });
  assert.ok(dvNum);
  assert.equal(dvNum.validationType, "wholeNumber");
  assert.equal(dvNum.operator, "Between");
  assert.equal(dvNum.formula1, "1");
  assert.equal(dvNum.formula2, "100");

  // 5. Data Validation chỉ có thông báo gợi ý nhập liệu (Input Message / prompt) không bắt buộc rule
  const dvPromptOnly = ActionSchema.validateAction({
    type: "setDataValidation",
    sheetName: "Sheet1",
    targetAddress: "D2:D100",
    validationType: "none",
    prompt: { title: "Gợi ý nhập liệu", message: "Vui lòng nhập đúng định dạng biển số xe." }
  });
  assert.ok(dvPromptOnly);
  assert.equal(dvPromptOnly.validationType, "none");
  assert.equal(dvPromptOnly.prompt.title, "Gợi ý nhập liệu");
  assert.equal(dvPromptOnly.prompt.message, "Vui lòng nhập đúng định dạng biển số xe.");
});

test("ActionSchema - validateAction cho standardizeFormatting trên Word và Excel", () => {
  const wordAction = ActionSchema.validateAction({
    type: "standardizeFormatting",
    host: "Word",
    fontName: "Times New Roman",
    scope: "document",
    lineSpacing: 1.25,
    cleanSpaces: true,
    autofit: true
  });
  assert.ok(wordAction);
  assert.equal(wordAction.type, "standardizeFormatting");
  assert.equal(wordAction.host, "Word");
  assert.equal(wordAction.fontName, "Times New Roman");
  assert.equal(wordAction.scope, "document");
  assert.equal(wordAction.lineSpacing, 1.25);
  assert.equal(wordAction.cleanSpaces, true);
  assert.equal(wordAction.autofit, true);

  const excelAction = ActionSchema.validateAction({
    type: "standardizeFormatting",
    host: "Excel",
    fontName: "Aptos"
  });
  assert.ok(excelAction);
  assert.equal(excelAction.type, "standardizeFormatting");
  assert.equal(excelAction.host, "Excel");
  assert.equal(excelAction.fontName, "Aptos");
  assert.equal(excelAction.scope, "usedRange");
});

test("ActionSchema - validateAction cho insertProcessDiagram với mảng steps chuẩn hóa", () => {
  const diag = ActionSchema.validateAction({
    type: "insertProcessDiagram",
    reason: "Vẽ sơ đồ quy trình đề xuất sửa xe",
    title: "QUY TRÌNH ĐỀ XUẤT VÀ PHÊ DUYỆT SỬA CHỮA XE",
    orientation: "vertical",
    steps: [
      { step: "Bước 1", title: "Tiếp nhận & Báo cáo", actor: "Lái xe / Anh Sử", action: "Kiểm tra hiện trạng xe và báo Anh Thắng", outcome: "Biên bản sự cố", badgeColor: "#1e40af" },
      { step: "Bước 2", title: "Lập tờ trình", actor: "Anh Thắng", action: "Lập tờ trình xin chủ trương", outcome: "Tờ trình gửi TGĐ", badgeColor: "#0369a1" },
      { step: "Bước 3", title: "Phê duyệt chủ trương", actor: "Tổng Giám đốc", action: "Ký duyệt cho phép lấy báo giá", outcome: "Chủ trương đã duyệt", badgeColor: "#0f766e" }
    ]
  });

  assert.ok(diag);
  assert.equal(diag.type, "insertProcessDiagram");
  assert.equal(diag.title, "QUY TRÌNH ĐỀ XUẤT VÀ PHÊ DUYỆT SỬA CHỮA XE");
  assert.equal(diag.orientation, "vertical");
  assert.equal(diag.steps.length, 3);
  assert.equal(diag.steps[0].step, "Bước 1");
  assert.equal(diag.steps[0].actor, "Lái xe / Anh Sử");
  assert.equal(diag.steps[0].badgeColor, "#1e40af");
  assert.equal(diag.steps[2].actor, "Tổng Giám đốc");
});

test("ActionSchema - parseAIResponse bóc tách insertProcessDiagram từ phản hồi của AI", () => {
  const rawAI = JSON.stringify({
    message: "Đã tạo sơ đồ quy trình đề xuất sửa chữa xe",
    actions: [
      {
        type: "insertProcessDiagram",
        title: "QUY TRÌNH SỬA CHỮA",
        orientation: "horizontal",
        steps: [
          { step: "Bước 1", title: "Báo hỏng", actor: "Lái xe", action: "Báo cáo sự cố" },
          { step: "Bước 2", title: "Duyệt", actor: "TGĐ", action: "Phê duyệt" }
        ]
      }
    ]
  });

  const parsed = ActionSchema.parseAIResponse(rawAI);
  assert.equal(parsed.hasActions, true);
  assert.equal(parsed.actions.length, 1);
  assert.equal(parsed.actions[0].type, "insertProcessDiagram");
  assert.equal(parsed.actions[0].orientation, "horizontal");
  assert.equal(parsed.actions[0].steps.length, 2);
});

test("ActionSchema - validateAction cho insertMermaidDiagram và insertProcessDiagram kèm mermaidCode", () => {
  const mAction = ActionSchema.validateAction({
    type: "insertMermaidDiagram",
    title: "Sơ đồ phân vai sửa xe",
    mermaidCode: "flowchart TD\n  subgraph L1 [Lái xe]\n  A[Báo hỏng]\n  end"
  });
  assert.ok(mAction);
  assert.equal(mAction.type, "insertMermaidDiagram");
  assert.equal(mAction.title, "Sơ đồ phân vai sửa xe");
  assert.ok(mAction.mermaidCode.includes("flowchart TD"));

  const diagWithMermaid = ActionSchema.validateAction({
    type: "insertProcessDiagram",
    title: "Quy trình phân vai làn bơi",
    orientation: "swimlane",
    mermaidCode: "flowchart TD\n  subgraph L1 [Lái xe]\n  A --> B\n  end",
    steps: [{ step: "B1", title: "Khởi tạo" }]
  });
  assert.ok(diagWithMermaid);
  assert.equal(diagWithMermaid.type, "insertProcessDiagram");
  assert.equal(diagWithMermaid.orientation, "swimlane");
  assert.ok(diagWithMermaid.mermaidCode.includes("subgraph L1"));
  assert.equal(diagWithMermaid.steps.length, 1);

  const imgAction = ActionSchema.validateAction({
    type: "insertImage",
    title: "Biểu đồ kết quả",
    imageBase64: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="
  });
  assert.ok(imgAction);
  assert.equal(imgAction.type, "insertImage");
  assert.equal(imgAction.title, "Biểu đồ kết quả");
  assert.ok(imgAction.imageBase64.startsWith("iVBORw"));
});
test("ActionSchema - validateAction trích xuất đúng alias text/content/replaceText cho replaceSelection và loại bỏ rỗng", () => {
  const aText = ActionSchema.validateAction({ type: "replaceSelection", text: "Nội dung giáo án tuần 1" });
  assert.ok(aText);
  assert.equal(aText.newText, "Nội dung giáo án tuần 1");

  const aContent = ActionSchema.validateAction({ type: "replaceSelection", content: "Kế hoạch bài dạy chi tiết" });
  assert.ok(aContent);
  assert.equal(aContent.newText, "Kế hoạch bài dạy chi tiết");

  const aArray = ActionSchema.validateAction({ type: "replaceSelection", newText: ["Dòng 1", "Dòng 2"] });
  assert.ok(aArray);
  assert.equal(aArray.newText, "Dòng 1\nDòng 2");

  const aEmpty1 = ActionSchema.validateAction({ type: "replaceSelection", newText: "" });
  assert.equal(aEmpty1, null);

  const aEmpty2 = ActionSchema.validateAction({ type: "replaceSelection", text: "   " });
  assert.equal(aEmpty2, null);
});

test("ActionSchema - validateAction trích xuất alias cho insertAfterSelection và replaceExactMatch", () => {
  const insAlias = ActionSchema.validateAction({ type: "insertAfterSelection", newText: "Nội dung chèn thêm" });
  assert.ok(insAlias);
  assert.equal(insAlias.text, "Nội dung chèn thêm");

  const insEmpty = ActionSchema.validateAction({ type: "insertAfterSelection", text: "" });
  assert.equal(insEmpty, null);

  const repExact = ActionSchema.validateAction({ type: "replaceExactMatch", search: "từ cũ", replacement: "từ mới" });
  assert.ok(repExact);
  assert.equal(repExact.findText, "từ cũ");
  assert.equal(repExact.replaceText, "từ mới");
});

test("ActionSchema - ACTION_TYPE_ALIASES chuẩn hóa các tên type linh hoạt về replaceSelection", () => {
  const aDoc = ActionSchema.validateAction({ type: "insertDocument", content: "Văn bản Word" });
  assert.ok(aDoc);
  assert.equal(aDoc.type, "replaceSelection");
  assert.equal(aDoc.newText, "Văn bản Word");

  const aPlan = ActionSchema.validateAction({ type: "insertLessonPlan", lessonPlan: "Giáo án Hạt thóc" });
  assert.ok(aPlan);
  assert.equal(aPlan.type, "replaceSelection");
  assert.equal(aPlan.newText, "Giáo án Hạt thóc");

  const aSnake = ActionSchema.validateAction({ type: "replace_selection", newText: "Nội dung chuẩn" });
  assert.ok(aSnake);
  assert.equal(aSnake.type, "replaceSelection");
});

test("ActionSchema - parseAIResponse tự động xử lý unescaped newline trong chuỗi JSON mà không bị lỗi", () => {
  // Chuỗi JSON chứa ký tự xuống dòng thô \n trong string literal
  const rawJsonWithNewlines = '{\n  "message": "Đã soạn giáo án xong",\n  "actions": [\n    {\n      "type": "replaceSelection",\n      "newText": "TUẦN 22\nThứ hai ngày 10/02/2025\nTIẾNG VIỆT\n| Hoạt động GV | Hoạt động HS |"\n    }\n  ]\n}';

  const res = ActionSchema.parseAIResponse(rawJsonWithNewlines);
  assert.equal(res.hasActions, true);
  assert.equal(res.actions.length, 1);
  assert.equal(res.actions[0].type, "replaceSelection");
  assert.ok(res.actions[0].newText.includes("TUẦN 22"));
  assert.ok(res.actions[0].newText.includes("| Hoạt động GV |"));
});

test("ActionSchema - validateActionPayload fallback tạo action khi payload có trường lessonPlan hoặc document", () => {
  const payload = {
    message: "Đã soạn hoàn chỉnh giáo án bài Hạt thóc",
    lessonPlan: "TUẦN 22\nBÀI 1: HẠT THÓC\n| Hoạt động GV | Hoạt động HS |"
  };

  const res = ActionSchema.validateActionPayload(payload);
  assert.equal(res.hasActions, true);
  assert.equal(res.actions.length, 1);
  assert.equal(res.actions[0].type, "replaceSelection");
  assert.ok(res.actions[0].newText.includes("BÀI 1: HẠT THÓC"));
});

test("ActionSchema - validateAction tách biệt rebuild_formatted_document và edit_document_content", () => {
  const rebuildAct = ActionSchema.validateAction({
    type: "rebuild_formatted_document",
    reason: "Chuẩn hóa biểu mẫu theo Nghị định 30",
    blocks: [
      { type: "header_table", quocHieu: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", tieuNgu: "Độc lập - Tự do - Hạnh phúc" },
      { type: "title", text: "ĐƠN KHIẾU NẠI" },
      { type: "form_field", label: "Tôi là:" }
    ]
  });
  assert.ok(rebuildAct);
  assert.equal(rebuildAct.type, "rebuild_formatted_document");
  assert.equal(rebuildAct.blocks.length, 3);

  const editExact = ActionSchema.validateAction({
    type: "edit_document_content",
    editMode: "replaceExactMatch",
    findText: "sai chính tả",
    replaceText: "đúng chính tả"
  });
  assert.ok(editExact);
  assert.equal(editExact.type, "edit_document_content");
  assert.equal(editExact.editMode, "replaceExactMatch");
  assert.equal(editExact.findText, "sai chính tả");
  assert.equal(editExact.replaceText, "đúng chính tả");

  const editAppend = ActionSchema.validateAction({
    type: "edit_document_content",
    editMode: "insertAfterSelection",
    text: "Đoạn văn bổ sung mới."
  });
  assert.ok(editAppend);
  assert.equal(editAppend.editMode, "insertAfterSelection");
  assert.equal(editAppend.text, "Đoạn văn bổ sung mới.");

  assert.equal(ActionSchema.validateAction({ type: "rebuild_formatted_document", blocks: [] }), null);
});

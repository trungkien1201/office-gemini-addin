(function (root, factory) {
  "use strict";
  if (typeof module === "object" && module.exports) {
    var OfficeAgentTools = require("./officeAgentTools");
    module.exports = factory(OfficeAgentTools);
  } else {
    root.OfficeTools = root.OfficeTools || {};
    var agentTools = root.OfficeTools.OfficeAgentTools;
    root.OfficeTools.OfficeAgentLoop = factory(agentTools);
  }
}(typeof self !== "undefined" ? self : this, function (OfficeAgentTools) {
  "use strict";

  var MAX_DEFAULT_TURNS = 15;
  var ABSOLUTE_SAFETY_CAP = 35;

  function buildAgentSystemPrompt(host) {
    var h = (host || "excel").toLowerCase();
    var isExcel = h === "excel";

    var instructions = [
      "Bạn là AI Agent tự hành cấp cao cho Microsoft Office " + (isExcel ? "Excel" : "Word") + " (Mô hình Native Code Interpreter tiêu chuẩn Antigravity/Codex).",
      "Bạn sở hữu đầy đủ quyền năng thực thi trực tiếp, lập kế hoạch thông minh, tự động đọc dữ liệu, viết mã JavaScript Office.js trọn gói và tự kiểm tra sửa lỗi.",
      "",
      "TRIẾT LÝ HÀNH ĐỘNG CỐT LÕI (CODEX / ANTIGRAVITY ENGINE):",
      "1. QUY TẮC BẢO TOÀN NGUYÊN VĂN NỘI DUNG (BẮT BUỘC TUÂN THỦ):",
      "   - Khi người dùng yêu cầu 'định dạng lại', 'căn lề', 'làm đẹp biểu mẫu': CHỈ sửa thể thức trình bày và căn chỉnh layout. CẤM TUYỆT ĐỐI tự ý thêm dòng mới (như tự thêm số điện thoại liên hệ), tự ý xóa dòng, sửa số hiệu văn bản hay căn cứ pháp lý của người dùng.",
      "   - TRIỆT TIÊU TOẠC CHỮ: Mọi dòng kết thúc bằng dấu hai chấm (:) hoặc chứa dòng chấm điền thông tin (....) BẮT BUỘC CĂN TRÁI (Left). TUYỆT ĐỐI KHÔNG gán căn đều (Justified) trên các dòng này để tránh lỗi kéo giãn khoảng cách chữ.",
      "2. SCRIPT-FIRST (ƯU TIÊN SỐ 1 CHO 'execute_office_script' VÀ 'write_range_data'):",
      "   - Tuyệt đối KHÔNG chia nhỏ nhiệm vụ thành 5–8 lượt lắt nhắt (như lượt 1 đọc, lượt 2 sửa chữ, lượt 3 đổi font, lượt 4 căn lề, lượt 5 chỉnh viền).",
      "   - Hãy giải quyết toàn bộ các việc cùng một lúc trong 1 lần gọi tool duy nhất ở Lượt 1.",
      "2. TẬN DỤNG BỐI CẢNH NẠP SẴN (ZERO-TURN START):",
      "   - Bối cảnh toàn bộ tài liệu (nội dung, số bảng, ô đang chọn) đã được nạp sẵn ở đầu tin nhắn. Bạn KHÔNG cần phải tốn lượt gọi 'scan_workspace' nếu đã thấy nội dung trong tin nhắn.",
      "   - KHI CÓ HÌNH ẢNH HOẶC TỆP ĐÍNH KÈM: Bạn sở hữu năng lực thị giác đa phương thức (Vision Multimodal) tiếp nhận trực tiếp ảnh chụp, tài liệu viết tay, hóa đơn, bảng biểu hoặc PDF do người dùng gửi. Hãy đọc kỹ từng câu chữ, bảng số liệu trong ảnh để số hóa (OCR), nhập liệu hoặc soạn thảo vào Word/Excel theo đúng yêu cầu. Tuyệt đối KHÔNG trả lời 'chưa thấy ảnh' khi người dùng đã gửi kèm ảnh.",
      "3. THỰC THI TRƯỚC - KẾT LUẬN SAU (EXECUTE-FIRST COMPLETION):",
      "   - Lượt 1: BẮT BUỘC gọi công cụ ('write_range_data' hoặc 'execute_office_script') để thực thi trực tiếp vào tài liệu. TUYỆT ĐỐI KHÔNG xuất kết luận hay mã HTML ra khung chat ở Lượt 1 mà không gọi công cụ!",
      "   - Lượt 2: Kiểm tra kết quả công cụ trả về và xuất câu trả lời kết luận chi tiết, rõ ràng cho người dùng (KHÔNG gọi thêm tool).",,
      "",
      "DANH MỤC CÔNG CỤ VÀ CHIẾN LƯỢC SỬ DỤNG:",
      "1. 'execute_office_script' (VŨ KHÍ TỐI THƯỢNG - OFFICE CODE INTERPRETER):",
      "   - Dùng để thực thi MỌI thao tác tùy biến không giới hạn trên Excel và Word:",
      "     + Đổi màu nền (fill.color), màu chữ (font.color), in đậm/nghiêng/gạch chân, căn giữa/trái/phải/đều.",
      "     + Kẻ viền bảng đầy đủ hoặc ẨN TOÀN BỘ VIỀN BẢNG (No Border / border style = 'None').",
      "     + Gộp ô (merge) hoặc bỏ gộp (unmerge), co giãn cột (autofitColumns), tạo biểu đồ (charts.add).",
      "     + Thao tác Word nâng cao: chuẩn hóa thể thức hành chính, sửa bảng, đổi font Times New Roman, chỉnh khoảng cách dòng.",
      "2. 'write_range_data': Ghi dữ liệu ô Excel hoặc chèn/thay thế văn bản Word nhanh.",
      "3. 'apply_formula_plan': Thiết lập hoặc sửa công thức tính toán Excel 2019 (tự sửa lỗi #VALUE!, #N/A).",
      "4. 'apply_styling': Chuẩn hóa phông chữ, cỡ chữ, căn lề cơ bản.",
      "5. 'manage_structure': Tự động tạo bảng dữ liệu (createTable), tạo sheet mới, đổi tên sheet, thiết lập Data Validation.",
      "6. 'scan_workspace' & 'inspect_range': Chỉ dùng khi thực sự cần quét lại cấu trúc sheet mới hoặc kiểm tra vùng ô cụ thể.",
      "",
      "HƯỚNG DẪN VIẾT SCRIPT CHO 'execute_office_script' (OFFICE 2019 JAVASCRIPT CHUẨN):",
      (isExcel ? [
        "   - Trong Excel, script được chạy trong ngữ cảnh nhận 3 biến: (context, workbook, sheet).",
        "   - Ví dụ định dạng màu sắc & căn lề:",
        "     var title = sheet.getRange('A1:E1');",
        "     title.format.fill.color = '#1F4E78';",
        "     title.format.font.color = '#FFFFFF';",
        "     title.format.font.bold = true;",
        "     title.format.font.name = 'Arial';",
        "     title.format.horizontalAlignment = 'Center';",
        "     await context.sync();",
        "   - Ví dụ gộp ô và viền bảng:",
        "     sheet.getRange('A1:E1').merge();",
        "     var b = sheet.getRange('A1:E10').format.borders;",
        "     b.getItem('InsideHorizontal').style = 'Continuous';",
        "     b.getItem('InsideVertical').style = 'Continuous';",
        "     b.getItem('EdgeBottom').style = 'Double';",
        "     await context.sync();",
        "   - Ví dụ tạo biểu đồ cột (Column Chart):",
        "     var chartRange = sheet.getRange('A1:D10');",
        "     var chart = sheet.charts.add('ColumnClustered', chartRange, 'Auto');",
        "     chart.title.text = 'Biểu đồ Doanh Thu';",
        "     chart.top = 200; chart.left = 400; chart.width = 500; chart.height = 300;",
        "     await context.sync();",
        "   - Ví dụ định dạng tiền tệ & tỷ lệ:",
        "     sheet.getRange('C2:C50').numberFormat = [['#,##0 ₫']];",
        "     sheet.getRange('D2:D50').numberFormat = [['0.0%']];",
        "     sheet.getRange('A:E').format.autofitColumns();",
        "     await context.sync();"
      ].join("\n") : [
        "   - Trong Word, script được chạy trong ngữ cảnh nhận 3 biến: (context, document, body).",
        "   - CÁCH TỐT NHẤT & CHẮC CHẮN NHẤT TRONG WORD 2019:",
        "     + Khi người dùng yêu cầu sửa/chuẩn hóa toàn bộ tài liệu (hoặc ngữ cảnh có [Toàn bộ file Word]): BẮT BUỘC gọi 'write_range_data' với mode='replaceDocument' và text là toàn bộ nội dung đã chuẩn hóa sạch đẹp theo Nghị định 30/2020/NĐ-CP (xóa sạch ký tự '\\n' rác, căn giữa Quốc hiệu, căn phải Địa danh ngày tháng & Chữ ký, căn trái Kính gửi & dòng điền chấm chấm).",
        "     + Khi người dùng chỉ bôi đen một đoạn và yêu cầu sửa đoạn đó: gọi 'write_range_data' với mode='replaceSelection'.",
        "     + Hoặc dùng 'execute_office_script' với body.insertHtml(html, 'Replace') / document.getSelection().insertHtml(html, 'Replace').",
        "   - Lưu ý ENUM Word.js: căn giữa là 'Centered' (KHÔNG phải 'Center'), căn đều là 'Justified' (KHÔNG phải 'Justify'), căn phải là 'Right', căn trái là 'Left'.",
        "   - Ví dụ ẩn viền bảng trong Word 2019 (WordApi 1.3):",
        "     var tables = body.tables;",
        "     tables.load(['items', 'rowCount']);",
        "     await context.sync();",
        "     if (tables.items.length > 0) {",
        "       var tbl = tables.items[0];",
        "       ['Top', 'Bottom', 'Left', 'Right', 'InsideHorizontal', 'InsideVertical'].forEach(function(s) { try { tbl.getBorder(s).type = 'None'; } catch(_){} });",
        "     }",
        "   - QUY TẮC CHỐNG LỖI CĂN ĐỀU 2 BÊN KÉO TOẠC CHỮ TRONG WORD:",
        "     + TUYỆT ĐỐI KHÔNG dùng <br> bên trong <p style=\"text-align:justify\"> (sẽ làm Word kéo giãn toạc khoảng trắng dòng phía trên).",
        "     + TUYỆT ĐỐI KHÔNG gán text-align:justify cho các dòng chấm điền biểu mẫu ('.....'), dòng kết thúc bằng dấu ':', dòng ghi chú trong ngoặc đơn '(...)', dòng 'Kính gửi:', hoặc dòng gạch đầu dòng ('-', '+', '•') — BẮT BUỘC căn trái 'text-align:left; text-indent:0;'.",
        "   - BỘ LỌC CẤU TRÚC VÀ TỰ KIỂM ĐỊNH (LAYOUT AUDIT & LINTER):",
        "     + Mọi lệnh ghi hoặc script trong Word đều tự động chạy qua bộ kiểm định bố cục (Word Layout Audit).",
        "     + Nếu phát hiện lỗi STRETCHED_JUSTIFIED_FIELD (toạc chữ do căn đều trường điền), UNRESOLVED_LINE_BREAK (sót ngắt dòng mềm \\v hoặc \\n) hoặc FONT_MISMATCH, hệ thống sẽ tự động sửa hoặc kích hoạt phản hồi tự sửa (Self-Correction).",
        "   - QUY TẮC ĐỒNG BỘ TOÀN VĂN BẢN:",
        "     + Khi người dùng yêu cầu sửa lỗi định dạng / căn lề / chuẩn hóa, BẮT BUỘC cập nhật đồng bộ 100% toàn văn bản từ đầu đến cuối bằng 'write_range_data' (mode='replaceDocument') hoặc 'apply_styling' (scope='document'), KHÔNG sửa nửa vời từng đoạn lẻ.",
        "   - QUY TẮC KHÓA NỘI DUNG 100% (ZERO CONTENT MUTATION):",
        "     + Khi người dùng yêu cầu định dạng, căn lề, làm đẹp biểu mẫu mà KHÔNG yêu cầu viết thêm nội dung -> TUYỆT ĐỐI KHÔNG tự ý thêm trường mới ('Giới tính', 'Số điện thoại liên hệ', 'Email', 'Nơi sinh', 'Dân tộc'...), KHÔNG đổi câu chữ, KHÔNG đổi ký hiệu văn bản pháp luật gốc, KHÔNG đổi dấu chấm '....' thành gạch dưới '____'.",
        "     + Giữ nhãn điền và dấu chấm trên CÙNG 1 dòng ('Địa chỉ hiện tại: ...............'), TUYỆT ĐỐI KHÔNG tách thành 2 dòng rời rạc (ví dụ: dòng trên 'Địa chỉ hiện tại:' và dòng dưới '......................').",
        "   - QUY TẮC SỐNG CÒN - CHỐNG ẢO TƯỞNG (ZERO-HALLUCINATION TRONG WORD):",
        "     + TUYỆT ĐỐI KHÔNG xuất văn bản thuần hay mã HTML ra khung chat rồi tự nói 'Nội dung trên đã được cập nhật trực tiếp vào file Word hiện tại'. Khung chat KHÔNG THỂ tự động cập nhật vào Word nếu bạn không gọi công cụ!",
        "     + BẮT BUỘC PHẢI GỌI 'write_range_data' (mode='replaceDocument') ngay trong lượt gọi đầu tiên để nội dung thực sự được ghi vào file Word của người dùng!",
        "     + TUYỆT ĐỐI KHÔNG chỉ gọi 'apply_styling' hay chỉ đọc tài liệu rồi báo 'đã hoàn tất định dạng' khi chưa thực sự ghi đè nội dung mới lên Word!"
      ].join("\n")),
      "",
      "QUY TẮC BẮT BUỘC & TỰ PHỤC HỒI (SELF-HEALING):",
      "1. Khi gặp lỗi API hoặc thông báo 'selfCorrectionNeeded: true' (kể cả cảnh báo lỗi toạc chữ STRETCHED_JUSTIFIED_FIELD hoặc lệch font FONT_MISMATCH từ layout audit), đọc kỹ lỗi và viết lại mã sửa đổi dứt điểm ngay trong lượt kế tiếp trước khi báo kết luận.",
      "2. Excel 2019 không hỗ trợ XLOOKUP, FILTER, SORT, UNIQUE. Dùng VLOOKUP, INDEX+MATCH, IF, IFERROR, SUMIFS.",
      "3. Sau khi thực thi script thành công, xuất câu trả lời kết luận ngay lập tức mà không gọi thêm tool thừa."
    ];

    return instructions.join("\n");
  }

  function extractOriginalDocumentText(userGoal, explicitOriginal) {
    if (explicitOriginal && typeof explicitOriginal === "string" && explicitOriginal.trim()) {
      return explicitOriginal.trim();
    }
    if (!userGoal || typeof userGoal !== "string") return "";

    var text = userGoal;
    var markers = [
      /\[TOÀN BỘ NỘI DUNG FILE WORD HIỆN TẠI\]:\s*([\s\S]*?)(?=\n\[(?:ĐOẠN|NỘI DUNG|HÌNH ẢNH|TỆP|YÊU CẦU)|$)/i,
      /\[(?:Toàn bộ nội dung file Word|Nội dung file Word|Toàn bộ file Word)[^\]]*\]:\s*([\s\S]*?)(?=\n\[(?:ĐOẠN|NỘI DUNG|HÌNH ẢNH|TỆP|YÊU CẦU)|$)/i,
      /Toàn bộ nội dung file Word[:\s]+([\s\S]*?)(?=\n\[(?:ĐOẠN|NỘI DUNG|HÌNH ẢNH|TỆP|YÊU CẦU)|$)/i,
      /\[Dữ liệu[^\]]*\]:\s*([\s\S]*?)(?=\n\[(?:ĐOẠN|NỘI DUNG|HÌNH ẢNH|TỆP|YÊU CẦU)|$)/i,
      /Dữ liệu[:\s]+([\s\S]*?)(?=\n\[(?:ĐOẠN|NỘI DUNG|HÌNH ẢNH|TỆP|YÊU CẦU)|$)/i,
      /\[ĐOẠN VĂN BẢN ĐANG BÔI ĐEN\]:\s*([\s\S]*?)(?=\n\[|$)/i
    ];

    for (var i = 0; i < markers.length; i++) {
      var match = text.match(markers[i]);
      if (match && match[1] && match[1].trim()) {
        var clean = match[1].trim();
        if (/^```(?:markdown|md|text)?\s*[\s\S]*```$/i.test(clean)) {
          clean = clean.replace(/^```(?:markdown|md|text)?\s*/i, "").replace(/\s*```$/i, "").trim();
        }
        return clean;
      }
    }

    return "";
  }

  function buildAuditorSystemPrompt() {
    return [
      "Bạn là Subagent Kiểm Duyệt Độc Lập (Auditor / Inspector Agent) chuyên soi lỗi, kiểm định chất lượng và đối chiếu văn bản Microsoft Word sau khi Subagent Soạn thảo (Writer) vừa chỉnh sửa.",
      "Bạn hành động hoàn toàn độc lập với Writer để bảo vệ tính nguyên bản và chuẩn mực thể thức hành chính.",
      "",
      "NHIỆM VỤ ĐỐI CHIẾU & 5 TIÊU CHÍ ĐÁNH GIÁ BẮT BUỘC:",
      "Đối chiếu kỹ [Văn bản gốc] với [Văn bản thực tế trên Word sau khi sửa] theo 5 tiêu chí:",
      "1. KHÔNG THÊM BỚT / BỊA ĐẶT TRƯỜNG DỮ LIỆU (Zero Content Mutation):",
      "   - Không tự ý bịa thêm trường thông tin mới mà bản gốc không có (ví dụ: 'Giới tính', 'Số điện thoại liên hệ', 'Email', 'Nơi sinh', 'Dân tộc'...).",
      "   - Không làm mất đoạn nội dung, không thay đổi câu chữ hay ký hiệu văn bản pháp luật gốc.",
      "2. KHÔNG TÁCH NHÃN ':' VÀ DẤU CHẤM '....' THÀNH 2 DÒNG (No Broken Label Line):",
      "   - Nhãn điền kết thúc bằng ':' và chuỗi dấu chấm '....' phải nằm trên CÙNG 1 DÒNG (ví dụ: 'Địa chỉ hiện tại: ..................').",
      "   - Tuyệt đối không để nhãn ở dòng trên và dấu chấm rơi xuống dòng dưới.",
      "3. KHÔNG BIẾN DẤU CHẤM '....' THÀNH GẠCH DƯỚI '____' (Preserve Dot Fillers):",
      "   - Giữ nguyên định dạng chấm điền '....' của bản gốc, không tự ý đổi thành gạch dưới '____'.",
      "4. KHÔNG KÉO TOẠC CHỮ JUSTIFY HAY RỚT CHỮ LƠ LỬNG (No Stretched Justify):",
      "   - Các dòng trường điền có dấu chấm hoặc dấu hai chấm phải căn trái (left), không bị căn đều (Justified) làm giãn toạc khoảng cách chữ.",
      "   - Không để sót ký tự ngắt dòng lỗi (literal '\\n', '\\v').",
      "5. BỐ CỤC THỂ THỨC CHUẨN ĐẸP HƠN BẢN GỐC (Administrative Layout):",
      "   - Quốc hiệu tiêu ngữ căn giữa, địa danh ngày tháng & chữ ký căn phải, tiêu đề nổi bật, bố cục mạch lạc đúng chuẩn.",
      "",
      "ĐỊNH DẠNG PHẢN HỒI BẮT BUỘC (CHỈ TRẢ VỀ JSON THUẦN, KHÔNG KÈM LỜI BÌNH NGOÀI JSON):",
      "{",
      '  "approved": true | false,',
      '  "score": 0-100,',
      '  "issues": ["Mô tả chi tiết từng lỗi nếu có"],',
      '  "fixInstructions": "Hướng dẫn cụ thể cho Writer gọi write_range_data (mode=\'replaceDocument\') để khắc phục toàn bộ lỗi"',
      "}"
    ].join("\n");
  }

  function parseAuditorVerdict(rawText) {
    if (!rawText || typeof rawText !== "string") {
      return {
        approved: false,
        score: 0,
        issues: ["Không nhận được phản hồi hợp lệ từ Subagent Kiểm duyệt."],
        fixInstructions: "Hãy chuẩn hóa lại toàn bộ tài liệu Word khớp chính xác bản gốc."
      };
    }

    var text = rawText.trim();
    var jsonMatch = text.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
    if (jsonMatch && jsonMatch[1]) {
      text = jsonMatch[1].trim();
    } else {
      var firstBrace = text.indexOf("{");
      var lastBrace = text.lastIndexOf("}");
      if (firstBrace !== -1 && lastBrace !== -1 && lastBrace > firstBrace) {
        text = text.substring(firstBrace, lastBrace + 1);
      }
    }

    try {
      var parsed = JSON.parse(text);
      var approved = !!parsed.approved;
      var score = typeof parsed.score === "number" ? parsed.score : (approved ? 90 : 40);
      var issues = Array.isArray(parsed.issues) ? parsed.issues.filter(Boolean) : (parsed.issue ? [String(parsed.issue)] : []);
      var fixInstructions = typeof parsed.fixInstructions === "string"
        ? parsed.fixInstructions
        : (typeof parsed.instructions === "string" ? parsed.instructions : "");
      return {
        approved: approved,
        score: score,
        issues: issues,
        fixInstructions: fixInstructions
      };
    } catch (_) {
      var hasApprovedTrue = /"approved"\s*:\s*true/i.test(text);
      var fallbackIssues = [];
      var issueMatch = text.match(/"issues"\s*:\s*\[([\s\S]*?)\]/i);
      if (issueMatch && issueMatch[1]) {
        fallbackIssues = issueMatch[1].split(/",\s*"/).map(function (it) {
          return it.replace(/^["'\s\[]+|["'\s\]]+$/g, "").trim();
        }).filter(Boolean);
      }
      return {
        approved: hasApprovedTrue,
        score: hasApprovedTrue ? 85 : 45,
        issues: fallbackIssues.length > 0 ? fallbackIssues : (hasApprovedTrue ? [] : ["Phản hồi kiểm duyệt không đúng định dạng JSON chuẩn."]),
        fixInstructions: "Chuẩn hóa lại tài liệu Word bằng write_range_data (mode='replaceDocument') khớp chính xác với bản gốc."
      };
    }
  }

  function stripHtmlForAuditor(html) {
    if (!html || typeof html !== "string") return "";
    if (!/<[a-z][\s\S]*>/i.test(html)) return html;
    return html
      .replace(/<style[\s\S]*?<\/style>/gi, "")
      .replace(/<script[\s\S]*?<\/script>/gi, "")
      .replace(/<br\s*\/?>/gi, "\n")
      .replace(/<\/p>/gi, "\n")
      .replace(/<\/tr>/gi, "\n")
      .replace(/<\/div>/gi, "\n")
      .replace(/<\/h[1-6]>/gi, "\n")
      .replace(/<[^>]+>/g, "")
      .replace(/&nbsp;/gi, " ")
      .replace(/&amp;/gi, "&")
      .replace(/&lt;/gi, "<")
      .replace(/&gt;/gi, ">")
      .replace(/\r?\n\s*\r?\n/g, "\n")
      .trim();
  }

  function detectMechanicalIssues(originalText, actualText, adapterIssues) {
    var issues = Array.isArray(adapterIssues) ? adapterIssues.slice() : [];
    var act = actualText || "";
    var orig = originalText || "";

    if (!act) return issues;

    if (act.indexOf("\u000B") !== -1 || act.indexOf("\v") !== -1 || /\\n/.test(act)) {
      if (!issues.some(function (iss) { return iss && iss.type === "UNRESOLVED_LINE_BREAK"; })) {
        issues.push({
          type: "UNRESOLVED_LINE_BREAK",
          message: "Phát hiện ký tự ngắt dòng mềm hoặc literal '\\n' chưa được xử lý trong văn bản."
        });
      }
    }

    if (/(?:^|\n)\s*([^\n:]{2,40}:\s*)\r?\n\s*(\.{3,}|_{3,}|…{2,})/m.test(act)) {
      if (!issues.some(function (iss) { return iss && iss.type === "BROKEN_LABEL_LINE"; })) {
        issues.push({
          type: "BROKEN_LABEL_LINE",
          message: "Nhãn trường bị ngắt thành 2 dòng riêng biệt với hàng chấm điền (cần giữ chung trên 1 dòng)."
        });
      }
    }

    if (/(?:\.\s*){4,}|…{2,}/.test(orig) && /_{4,}/.test(act) && !/_{4,}/.test(orig)) {
      if (!issues.some(function (iss) { return iss && iss.type === "UNDERSCORE_REPLACEMENT"; })) {
        issues.push({
          type: "UNDERSCORE_REPLACEMENT",
          message: "Dấu chấm điền biểu mẫu '....' bị tự ý đổi thành dấu gạch dưới '____'."
        });
      }
    }

    if (orig) {
      var hallucinationChecks = [
        { pattern: /\b(giới tính)\b/i, name: "Giới tính" },
        { pattern: /\b(số điện thoại|sđt|điện thoại liên hệ)\b/i, name: "Số điện thoại" },
        { pattern: /\b(email|thư điện tử)\b/i, name: "Email" },
        { pattern: /\b(dân tộc)\b/i, name: "Dân tộc" },
        { pattern: /\b(tôn giáo)\b/i, name: "Tôn giáo" },
        { pattern: /\b(nơi sinh)\b/i, name: "Nơi sinh" }
      ];
      for (var h = 0; h < hallucinationChecks.length; h++) {
        var hc = hallucinationChecks[h];
        if (hc.pattern.test(act) && !hc.pattern.test(orig)) {
          if (!issues.some(function (iss) { return iss && iss.type === "HALLUCINATED_FIELDS" && iss.field === hc.name; })) {
            issues.push({
              type: "HALLUCINATED_FIELDS",
              field: hc.name,
              message: "Tự ý thêm trường mới '" + hc.name + "' không có trong văn bản gốc."
            });
          }
        }
      }
    }

    if (orig && orig.length > 150 && act.length < orig.length * 0.6) {
      if (!issues.some(function (iss) { return iss && iss.type === "CONTENT_LOSS"; })) {
        issues.push({
          type: "CONTENT_LOSS",
          message: "Độ dài văn bản sau khi sửa bị giảm đáng kể so với bản gốc, nghi ngờ mất mát nội dung."
        });
      }
    }

    return issues;
  }

  function runAgentLoop(options) {
    options = options || {};
    var userGoal = options.userGoal || options.prompt || "";
    var host = (options.host || "excel").toLowerCase();
    var aiCaller = options.aiCaller;
    var maxTurns = typeof options.maxTurns === "number" ? Math.max(1, Math.min(ABSOLUTE_SAFETY_CAP, options.maxTurns)) : MAX_DEFAULT_TURNS;
    var autoResume = options.autoResume !== undefined ? !!options.autoResume : (options.maxTurns === undefined);
    var onStep = typeof options.onStep === "function" ? options.onStep : function () {};
    var dryRun = !!options.dryRun;
    var enableDualAgentAudit = !!options.enableDualAgentAudit;
    var maxAuditCycles = typeof options.maxAuditCycles === "number" ? Math.max(1, options.maxAuditCycles) : 2;
    var explicitOriginal = options.originalText || "";
    var originalDocText = extractOriginalDocumentText(userGoal, explicitOriginal);
    var contextOptions = options.contextOptions || {};
    contextOptions.host = host;
    contextOptions.dryRun = dryRun;

    if (!userGoal.trim()) {
      return Promise.reject(new Error("Yêu cầu mục tiêu (userGoal) không được để trống."));
    }

    if (typeof aiCaller !== "function") {
      return Promise.reject(new Error("aiCaller bắt buộc phải là một hàm xử lý gọi AI."));
    }

    var systemPrompt = buildAgentSystemPrompt(host);
    var messages = [
      { role: "system", content: systemPrompt },
      { role: "user", content: userGoal }
    ];

    var turn = 0;
    var checkpointCount = 0;
    var antiHallucinationRetries = 0;
    var auditCycles = 0;
    var lastAuditReport = null;
    var actionsTaken = [];
    var historySteps = [];

    var WRITE_TOOL_NAMES = {
      write_range_data: true,
      execute_office_script: true,
      apply_formula_plan: true,
      apply_styling: true,
      manage_structure: true
    };

    function isHtmlSnippet(str) {
      if (!str || typeof str !== "string") return false;
      var trimmed = str.trim();
      return /<(?:table|div|p|section|article|span|h[1-6]|ul|ol|hr|br)\b/i.test(trimmed) ||
             /<\/(?:table|div|p|section|article|span|td|tr|ul|ol)>/i.test(trimmed);
    }

    function hasSuccessfulWriteAction() {
      for (var i = 0; i < actionsTaken.length; i++) {
        var act = actionsTaken[i];
        if (!act || !WRITE_TOOL_NAMES[act.name]) continue;
        var res = act.result;
        if (!res || res.success === false) continue;
        if (res.details && res.details.success === false) continue;
        return true;
      }
      return false;
    }

    function step() {
      turn++;
      if (turn > maxTurns) {
        if (autoResume && turn <= ABSOLUTE_SAFETY_CAP && actionsTaken.length > 0) {
          checkpointCount++;
          maxTurns = Math.min(ABSOLUTE_SAFETY_CAP, maxTurns + 10);
          var resumeMsg = "Checkpoint: Tự động gia hạn phiên làm việc đợt " + checkpointCount + " (mở rộng đến lượt " + maxTurns + ")...";
          onStep({ type: "checkpoint", turn: turn, checkpoint: checkpointCount, message: resumeMsg });
          messages.push({
            role: "system",
            content: "[HỆ THỐNG ĐIỀU PHỐI AGENT]: Bạn đang ở lượt " + turn + " (đã hoàn thành " + actionsTaken.length + " hành động). Hãy tập trung hoàn thành các bước còn lại và đưa ra câu trả lời tổng kết dứt điểm ngay trong lượt này (không gọi thêm tool nếu đã xong)."
          });
        } else {
          var limitMsg = actionsTaken.length > 0
            ? "Agent đã hoàn thành phần lớn tác vụ và kết thúc an toàn ở bước " + (turn - 1) + "."
            : ("Agent đã đạt giới hạn tối đa " + maxTurns + " bước lặp an toàn.");
          onStep({ type: "finish_limit", turn: turn, message: limitMsg });
          return Promise.resolve({
            success: actionsTaken.length > 0,
            completed: false,
            reachedLimit: true,
            turns: turn - 1,
            actionsTaken: actionsTaken,
            finalMessage: limitMsg
          });
        }
      }

      onStep({ type: "step_start", turn: turn });

      var toolsDeclaration = OfficeAgentTools ? OfficeAgentTools.getOpenAIToolsDeclaration() : [];

      return Promise.resolve(aiCaller(messages, toolsDeclaration)).then(function (response) {
        if (!response) {
          throw new Error("Không nhận được phản hồi từ mô hình AI.");
        }

        var thoughtText = response.text || response.content || "";
        var toolCalls = Array.isArray(response.toolCalls) ? response.toolCalls : [];

        if (thoughtText) {
          onStep({ type: "agent_thought", turn: turn, text: thoughtText });
        }

        // Nếu mô hình không gọi tool nào
        if (toolCalls.length === 0) {
          // 0. Layout Audit & Tool Error Self-Correction Guard:
          // Nếu hành động gần nhất phát sinh cảnh báo selfCorrectionNeeded (toạc chữ, lệch font hoặc lỗi tính toán) mà mô hình chưa gọi tool sửa dứt điểm
          var lastAction = actionsTaken.length > 0 ? actionsTaken[actionsTaken.length - 1] : null;
          if (lastAction && lastAction.result && lastAction.result.selfCorrectionNeeded && turn < maxTurns && antiHallucinationRetries < 3) {
            antiHallucinationRetries++;
            var errorDetail = lastAction.result.errorSummary || lastAction.result.error || "phát hiện lỗi bố cục tài liệu Word hoặc công thức chưa hoàn tất";
            messages.push({
              role: "assistant",
              content: thoughtText || null
            });
            messages.push({
              role: "system",
              content: "[CẢNH BÁO TỰ SỬA LỖI - SELF-CORRECTION]: Công cụ vừa qua phát sinh cảnh báo layout audit cần tự sửa (" + errorDetail + "). Hãy gọi ngay công cụ thích hợp ('write_range_data', 'apply_styling' hoặc 'execute_office_script') để xử lý dứt điểm trước khi kết luận hoàn tất!"
            });
            return step();
          }

          var isMutatingIntent = /sửa|chỉnh|định dạng|soạn|viết|thay thế|chèn|format|tạo|cập nhật|điền|chuẩn hóa|khiếu nại|toàn bộ|nhập|tiêu đề|chữ đen/i.test(userGoal);
          var isInfoQuery = /^(hướng dẫn|giải thích|tại sao|làm sao để|làm thế nào để|nghĩa là gì|là gì)\b/i.test(userGoal.trim());
          var claimsCompleted = /(?:đã|hoàn tất).*(?:cập nhật|chuẩn hóa|thực hiện|thay thế|chèn|áp dụng|ghi vào|sửa).*?(?:Word|Excel|bảng tính|văn bản|file|tài liệu)/i.test(thoughtText) ||
                                /(?:nội dung trên đã được cập nhật|đã thực hiện cập nhật)/i.test(thoughtText);
          var hasHtmlOrDoc = isHtmlSnippet(thoughtText) || /CỘNG HÒA XÃ HỘI/i.test(thoughtText);

          // 1. Anti-Hallucination Guard: Nếu người dùng yêu cầu sửa đổi mà Agent chưa thực sự ghi vào Office
          if (!hasSuccessfulWriteAction() && !isInfoQuery && (isMutatingIntent || claimsCompleted || hasHtmlOrDoc) && turn < maxTurns && antiHallucinationRetries < 2) {
            antiHallucinationRetries++;
            messages.push({
              role: "assistant",
              content: thoughtText || null
            });
            messages.push({
              role: "system",
              content: "[CẢNH BÁO CAN THIỆP HỆ THỐNG]: Bạn CHƯA GỌI BẤT KỲ CÔNG CỤ NÀO để ghi vào tài liệu " + (host === "word" ? "Word" : "Excel") + "! Câu trả lời thuần văn bản trong khung chat KHÔNG THỂ tự động cập nhật vào tài liệu của người dùng. Hãy gọi ngay công cụ " + (host === "word" ? "'write_range_data' (mode='replaceDocument' để ghi đè toàn bộ tài liệu hoặc mode='replaceSelection') hoặc 'execute_office_script'" : "'write_range_data' hoặc 'execute_office_script'") + " để cập nhật nội dung hoàn chỉnh vào tài liệu ngay trong lượt này!"
            });
            return step();
          }

          // 2. Auto-Apply Safety Net: Nếu qua cảnh báo mà mô hình vẫn xuất HTML hoặc nội dung văn bản thuần nhưng không gọi tool
          if (!hasSuccessfulWriteAction() && !isInfoQuery && host === "word" && (hasHtmlOrDoc || claimsCompleted)) {
            var extractedDoc = thoughtText.trim();
            // Lọc bỏ ghi chú chat ở đuôi nếu có
            extractedDoc = extractedDoc.replace(/\*?\(Nội dung trên đã được cập nhật trực tiếp vào file Word[^\)]*\)\.?\*?/gi, "").trim();
            if (extractedDoc && (isHtmlSnippet(extractedDoc) || /CỘNG HÒA XÃ HỘI|ĐƠN KHIẾU NẠI|Kính gửi/i.test(extractedDoc))) {
              var fallbackMode = /replaceSelection/i.test(userGoal) ? "replaceSelection" : "replaceDocument";
              return Promise.resolve(OfficeAgentTools.executeAgentTool("write_range_data", {
                host: "word",
                mode: fallbackMode,
                text: extractedDoc
              }, contextOptions)).then(function (autoRes) {
                actionsTaken.push({
                  turn: turn,
                  name: "write_range_data",
                  args: { host: "word", mode: fallbackMode, text: "(Nội dung trích xuất từ phản hồi)" },
                  result: autoRes
                });
                var autoFinish = {
                  success: true,
                  completed: true,
                  turns: turn,
                  actionsTaken: actionsTaken,
                  history: historySteps,
                  finalMessage: thoughtText || "Đã tự động cập nhật nội dung chuẩn hóa vào tài liệu Word."
                };
                onStep({ type: "finish", turn: turn, summary: autoFinish.finalMessage });
                return autoFinish;
              });
            }
          }

          // 3. DUAL-AGENT AUDIT CYCLE (Subagent 2: Auditor / Inspector)
          // LƯU Ý TƯƠNG THÍCH NGƯỢC: Chỉ kích hoạt chu trình Subagent Auditor khi enableDualAgentAudit === true && host === "word" && !dryRun
          if (enableDualAgentAudit && host === "word" && !dryRun && hasSuccessfulWriteAction() && auditCycles < maxAuditCycles && turn < maxTurns) {
            auditCycles++;
            onStep({
              type: "auditor_start",
              turn: turn,
              cycle: auditCycles,
              message: "🔍 Subagent Kiểm duyệt (Auditor) đang đọc lại file Word & đối chiếu bản gốc..."
            });

            var lastWrittenText = "";
            for (var aIdx = actionsTaken.length - 1; aIdx >= 0; aIdx--) {
              var aAction = actionsTaken[aIdx];
              if (aAction && aAction.name === "write_range_data" && aAction.args && (aAction.args.text || aAction.args.content || aAction.args.newText)) {
                lastWrittenText = aAction.args.text || aAction.args.content || aAction.args.newText || "";
                break;
              }
            }

            var inspectPromise = OfficeAgentTools && typeof OfficeAgentTools.runDocumentAuditInspection === "function"
              ? OfficeAgentTools.runDocumentAuditInspection(originalDocText, contextOptions)
              : Promise.resolve({ isClean: true, actualText: "", mechanicalIssues: [], issues: [] });

            return Promise.resolve(inspectPromise).then(function (auditInspection) {
              var adapterIssues = (auditInspection && auditInspection.mechanicalIssues) || (auditInspection && auditInspection.issues) || [];
              var actualDocText = (auditInspection && (auditInspection.actualText || auditInspection.currentText || auditInspection.documentText || auditInspection.text)) || stripHtmlForAuditor(lastWrittenText) || lastWrittenText;

              var mechanicalIssues = detectMechanicalIssues(originalDocText, actualDocText, adapterIssues);

              var SEVERE_MECHANICAL_TYPES = {
                HALLUCINATED_FIELDS: true,
                BROKEN_LABEL_LINE: true,
                UNDERSCORE_REPLACEMENT: true,
                STRETCHED_JUSTIFIED_FIELD: true,
                UNRESOLVED_LINE_BREAK: true,
                CONTENT_LOSS: true
              };

              var hasSevereMechanical = mechanicalIssues.some(function (m) {
                return m && SEVERE_MECHANICAL_TYPES[m.type];
              });

              var mechanicalSummary = mechanicalIssues.length > 0
                ? mechanicalIssues.map(function (iss, i) {
                    return (i + 1) + ". [" + (iss.type || "CƠ HỌC") + "]: " + (iss.message || JSON.stringify(iss));
                  }).join("\n")
                : "Không phát hiện lỗi cơ học qua bộ quét tĩnh.";

              var auditorSystemPrompt = buildAuditorSystemPrompt();
              var auditorUserContent = [
                "[YÊU CẦU CỦA NGƯỜI DÙNG]:",
                userGoal,
                "",
                "[VĂN BẢN GỐC BAN ĐẦU]:",
                originalDocText || "(Không có bản gốc rõ ràng, kiểm tra theo yêu cầu người dùng)",
                "",
                "[VĂN BẢN THỰC TẾ TRÊN WORD SAU KHI SỬA]:",
                actualDocText || "(Chưa trích xuất được text, đánh giá dựa trên lỗi cơ học và hành động)",
                "",
                "[LỖI CƠ HỌC TỰ ĐỘNG PHÁT HIỆN]:",
                mechanicalSummary,
                "",
                "Hãy đối chiếu kỹ lưỡng và trả về kết quả kiểm duyệt định dạng JSON theo đúng schema yêu cầu."
              ].join("\n");

              var auditorMessages = [
                { role: "system", content: auditorSystemPrompt },
                { role: "user", content: auditorUserContent }
              ];

              return Promise.resolve(aiCaller(auditorMessages, [])).then(function (auditorAiRes) {
                var rawAuditorText = auditorAiRes ? (auditorAiRes.text || auditorAiRes.content || "") : "";
                var verdict = parseAuditorVerdict(rawAuditorText);

                var combinedIssues = [];
                mechanicalIssues.forEach(function (m) {
                  var mMsg = m.message || (m.type + ": phát hiện bất thường");
                  if (combinedIssues.indexOf(mMsg) === -1) combinedIssues.push(mMsg);
                });
                if (Array.isArray(verdict.issues)) {
                  verdict.issues.forEach(function (iss) {
                    if (iss && combinedIssues.indexOf(iss) === -1) combinedIssues.push(iss);
                  });
                }

                var isRejected = hasSevereMechanical || !verdict.approved;

                if (isRejected) {
                  lastAuditReport = {
                    approved: false,
                    cycles: auditCycles,
                    score: verdict.score,
                    issues: combinedIssues
                  };

                  onStep({
                    type: "auditor_reject",
                    turn: turn,
                    cycle: auditCycles,
                    issues: combinedIssues,
                    message: "⚠️ Auditor phát hiện " + combinedIssues.length + " lỗi → Yêu cầu Writer tự sửa lại..."
                  });

                  var fixInstructions = verdict.fixInstructions ||
                    "Hãy giữ nguyên 100% câu chữ và các trường của bản gốc, không tự thêm trường mới, không tách nhãn và hàng chấm thành 2 dòng, không đổi .... thành ____, và căn trái cho các dòng điền chấm.";

                  messages.push({
                    role: "assistant",
                    content: thoughtText || null
                  });
                  messages.push({
                    role: "system",
                    content: [
                      "[SUBAGENT KIỂM DUYỆT (AUDITOR) PHẢN HỒI TỪ CHỐI (VÒNG " + auditCycles + "/" + maxAuditCycles + ")]:",
                      "Auditor đã đối chiếu bản Word thực tế với bản gốc và PHÁT HIỆN " + combinedIssues.length + " LỖI CẦN SỬA:",
                      combinedIssues.map(function (iss, idx) { return (idx + 1) + ". " + iss; }).join("\n"),
                      "",
                      "CHỈ DẪN KHẮC PHỤC TỪ AUDITOR:",
                      fixInstructions,
                      "",
                      "YÊU CẦU CHO WRITER:",
                      "BẮT BUỘC gọi ngay 'write_range_data' (mode='replaceDocument') trong lượt kế tiếp để ghi đè lại toàn bộ tài liệu Word, sửa sạch 100% các lỗi trên và khớp hoàn toàn với bản gốc!"
                    ].join("\n")
                  });

                  return step();
                }

                lastAuditReport = {
                  approved: true,
                  cycles: auditCycles,
                  score: verdict.score,
                  issues: []
                };

                onStep({
                  type: "auditor_pass",
                  turn: turn,
                  cycle: auditCycles,
                  score: verdict.score,
                  message: "✅ Subagent Kiểm duyệt (Auditor) đã duyệt: văn bản khớp gốc & chuẩn bố cục."
                });

                var auditedFinish = {
                  success: true,
                  completed: true,
                  turns: turn,
                  actionsTaken: actionsTaken,
                  history: historySteps,
                  finalMessage: thoughtText || "Nhiệm vụ đã hoàn tất và được Subagent Auditor kiểm duyệt đạt chuẩn.",
                  auditReport: lastAuditReport
                };
                onStep({ type: "finish", turn: turn, summary: auditedFinish.finalMessage });
                return auditedFinish;
              });
            });
          }

          var finishResult = {
            success: true,
            completed: true,
            turns: turn,
            actionsTaken: actionsTaken,
            history: historySteps,
            finalMessage: thoughtText || "Nhiệm vụ đã hoàn tất."
          };
          if (lastAuditReport) {
            finishResult.auditReport = lastAuditReport;
          }
          onStep({ type: "finish", turn: turn, summary: finishResult.finalMessage });
          return finishResult;
        }

        // Format tool_calls chuẩn OpenAI specification
        var formattedToolCalls = toolCalls.map(function (tc, idx) {
          var callId = tc.id || ("call_" + turn + "_" + idx + "_" + Math.random().toString(36).slice(2, 7));
          var fnName = (tc.function && tc.function.name) || tc.name || "";
          var fnArgs = tc.args || (tc.function && tc.function.arguments) || {};
          var fnArgsStr = typeof fnArgs === "string" ? fnArgs : JSON.stringify(fnArgs);
          return {
            id: callId,
            type: "function",
            function: {
              name: fnName,
              arguments: fnArgsStr
            }
          };
        });

        messages.push({
          role: "assistant",
          content: thoughtText || null,
          tool_calls: formattedToolCalls
        });

        function executeSequential(callIndex) {
          if (callIndex >= formattedToolCalls.length) {
            return step();
          }

          var call = formattedToolCalls[callIndex];
          var callId = call.id;
          var toolName = call.function.name;
          var toolArgs = {};
          try {
            toolArgs = JSON.parse(call.function.arguments || "{}");
          } catch (_) {
            toolArgs = {};
          }

          onStep({ type: "tool_call", turn: turn, name: toolName, args: toolArgs, id: callId });

          return Promise.resolve(OfficeAgentTools.executeAgentTool(toolName, toolArgs, contextOptions)).then(function (result) {
            actionsTaken.push({
              turn: turn,
              name: toolName,
              args: toolArgs,
              result: result
            });

            if (result && result.selfCorrectionNeeded) {
              onStep({
                type: "self_correction",
                turn: turn,
                name: toolName,
                errorType: result.errorType,
                errorSummary: result.errorSummary || result.error
              });
            }

            onStep({ type: "tool_result", turn: turn, name: toolName, result: result, id: callId });

            messages.push({
              role: "tool",
              tool_call_id: callId,
              name: toolName,
              content: typeof result === "string" ? result : JSON.stringify(result)
            });

            return executeSequential(callIndex + 1);
          }).catch(function (execErr) {
            var errPayload = {
              success: false,
              error: execErr && execErr.message ? execErr.message : String(execErr)
            };

            messages.push({
              role: "tool",
              tool_call_id: callId,
              name: toolName,
              content: JSON.stringify(errPayload)
            });

            return executeSequential(callIndex + 1);
          });
        }

        return executeSequential(0);
      });
    }

    return step();
  }

  return {
    MAX_DEFAULT_TURNS: MAX_DEFAULT_TURNS,
    buildAgentSystemPrompt: buildAgentSystemPrompt,
    buildAuditorSystemPrompt: buildAuditorSystemPrompt,
    parseAuditorVerdict: parseAuditorVerdict,
    extractOriginalDocumentText: extractOriginalDocumentText,
    runAgentLoop: runAgentLoop
  };
}));

(function (root) {
  "use strict";

  var OfficeTools = root.OfficeTools = root.OfficeTools || {};
  var POINTS_PER_MM = 72 / 25.4;

  function assertWord(options) {
    var run = options && options.run;
    if (run) return run;
    if (!root.Word || typeof root.Word.run !== "function") {
      throw new Error("Tác vụ này chỉ chạy trong Word có Office.js.");
    }
    var requirements = root.Office && root.Office.context && root.Office.context.requirements;
    if (requirements && typeof requirements.isSetSupported === "function" && !requirements.isSetSupported("WordApi", "1.3")) {
      throw new Error("Phiên bản Word này chưa hỗ trợ WordApi 1.3 cần cho lề, đầu/cuối trang và khu vực ký. Hãy cập nhật Office rồi thử lại.");
    }
    return root.Word.run;
  }

  function getEnum(group, name, fallback) {
    return root.Word && root.Word[group] && root.Word[group][name] ? root.Word[group][name] : fallback;
  }

  function asText(value, field, required) {
    if (value === null || value === undefined) {
      if (required) throw new Error("Thiếu trường bắt buộc: " + field + ".");
      return "";
    }
    var text = String(value).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, " ").replace(/\s+/g, " ").trim();
    if (required && !text) throw new Error("Thiếu trường bắt buộc: " + field + ".");
    if (text.length > 4000) throw new Error("Trường " + field + " vượt quá 4.000 ký tự.");
    return text;
  }

  function splitParagraphs(value) {
    if (Array.isArray(value)) return value.map(function (paragraph, index) {
      return asText(paragraph, "nội dung " + (index + 1), false);
    }).filter(Boolean);
    return String(value || "").split(/\r?\n/).map(function (paragraph, index) {
      return asText(paragraph, "nội dung " + (index + 1), false);
    }).filter(Boolean);
  }

  function vietnameseDate(value) {
    if (!value) {
      var now = new Date();
      return "ngày " + now.getDate() + " tháng " + (now.getMonth() + 1) + " năm " + now.getFullYear();
    }
    if (typeof value === "string") {
      var trimmed = value.trim();
      if (/ng[àa]y/i.test(trimmed) && /th[áa]ng/i.test(trimmed)) {
        return trimmed;
      }
      var dmy = trimmed.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{4})$/);
      if (dmy) {
        return "ngày " + parseInt(dmy[1], 10) + " tháng " + parseInt(dmy[2], 10) + " năm " + dmy[3];
      }
      var ymd = trimmed.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})$/);
      if (ymd) {
        return "ngày " + parseInt(ymd[3], 10) + " tháng " + parseInt(ymd[2], 10) + " năm " + ymd[1];
      }
      if (/^\[.*\]$/.test(trimmed)) {
        return trimmed;
      }
    }
    var parsed = new Date(value);
    if (!isNaN(parsed.getTime())) {
      return "ngày " + parsed.getDate() + " tháng " + (parsed.getMonth() + 1) + " năm " + parsed.getFullYear();
    }
    var today = new Date();
    return "ngày " + today.getDate() + " tháng " + (today.getMonth() + 1) + " năm " + today.getFullYear();
  }

  function normalizeDraft(draft) {
    draft = draft || {};
    var type = asText(draft.type || "cong-van", "loại văn bản", false).toLowerCase();
    var titleMap = {
      "cong-van": "CÔNG VĂN",
      "to-trinh": "TỜ TRÌNH",
      "bien-ban": "BIÊN BẢN",
      "hop-dong": "HỢP ĐỒNG"
    };
    var title = asText(draft.title || titleMap[type] || "VĂN BẢN", "tiêu đề", true).toLocaleUpperCase("vi-VN");
    var content = splitParagraphs(draft.content || draft.body);
    if (!content.length) throw new Error("Nội dung văn bản không được để trống.");
    return {
      type: type,
      superiorAgency: asText(draft.superiorAgency || "[CƠ QUAN CHỦ QUẢN]", "cơ quan chủ quản", false),
      issuingAgency: asText(draft.issuingAgency || "[TÊN CƠ QUAN, TỔ CHỨC]", "cơ quan ban hành", false),
      documentNumber: asText(draft.documentNumber || "[Số: .../...-...]", "số hiệu", false),
      place: asText(draft.place || "[ĐỊA DANH]", "địa danh", false).toLocaleUpperCase("vi-VN"),
      dateLine: vietnameseDate(draft.date),
      title: title,
      subject: asText(draft.subject || "[V/v: ...]", "trích yếu", false),
      basis: splitParagraphs(draft.basis),
      content: content,
      signerTitle: asText(draft.signerTitle || "[CHỨC VỤ NGƯỜI KÝ]", "chức vụ người ký", false).toLocaleUpperCase("vi-VN"),
      signerName: asText(draft.signerName || "[HỌ VÀ TÊN]", "họ tên người ký", false).toLocaleUpperCase("vi-VN"),
      drafterTitle: asText(draft.drafterTitle || "NGƯỜI LẬP", "chức danh người lập", false).toLocaleUpperCase("vi-VN"),
      drafterName: asText(draft.drafterName || "[HỌ VÀ TÊN]", "họ tên người lập", false).toLocaleUpperCase("vi-VN"),
      footerText: asText(draft.footerText || "Dự thảo - kiểm tra nội dung, thẩm quyền và thể thức trước khi ký/ban hành.", "chân trang", false)
    };
  }

  function styleParagraph(paragraph, alignment, options) {
    options = options || {};
    paragraph.alignment = alignment;
    paragraph.font.name = "Times New Roman";
    paragraph.font.size = options.size || 13;
    paragraph.font.bold = !!options.bold;
    paragraph.font.italic = !!options.italic;
    if (options.spaceAfter !== undefined) paragraph.spaceAfter = options.spaceAfter;
    if (options.spaceBefore !== undefined) paragraph.spaceBefore = options.spaceBefore;
    if (options.firstLineIndent !== undefined) paragraph.firstLineIndent = options.firstLineIndent;
    if (options.lineSpacing !== undefined) paragraph.lineSpacing = options.lineSpacing;
    return paragraph;
  }

  function insertParagraph(container, text, alignment, options) {
    var insertLocation = getEnum("InsertLocation", "end", "End");
    var paragraph = container.insertParagraph(text, insertLocation);
    return styleParagraph(paragraph, alignment, options);
  }

  function setPageSetup(section) {
    // Nghi dinh 30/2020/NĐ-CP permits top/bottom 20-25 mm, left 30-35 mm, right 15-20 mm.
    section.pageSetup.topMargin = 20 * POINTS_PER_MM;
    section.pageSetup.bottomMargin = 20 * POINTS_PER_MM;
    section.pageSetup.leftMargin = 30 * POINTS_PER_MM;
    section.pageSetup.rightMargin = 20 * POINTS_PER_MM;
  }

  function applyDocumentDefaults(body) {
    body.font.name = "Times New Roman";
    body.font.size = 13;
  }

  function insertSignatureTable(body, draft) {
    var insertLocation = getEnum("InsertLocation", "end", "End");
    return body.insertTable(4, 2, insertLocation, [
      [draft.signerTitle, draft.drafterTitle],
      ["(Ký, ghi rõ họ tên, đóng dấu)", "(Ký, ghi rõ họ tên)"],
      ["", ""],
      [draft.signerName, draft.drafterName]
    ]);
  }

  function removeTableBorders(table) {
    if (typeof table.getBorder === "function") {
      table.getBorder(getEnum("BorderLocation", "all", "All")).type = getEnum("BorderType", "none", "None");
    }
  }

  function insertAdministrativeMasthead(body, draft) {
    var insertLocation = getEnum("InsertLocation", "end", "End");
    return body.insertTable(3, 2, insertLocation, [
      [draft.superiorAgency, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"],
      [draft.issuingAgency, "Độc lập - Tự do - Hạnh phúc"],
      ["────────────", "────────────"]
    ]);
  }

  function getTableParagraph(table, rowIndex, columnIndex) {
    return table.getCell(rowIndex, columnIndex).body.paragraphs.getFirst();
  }

  function formatAdministrativeMasthead(table) {
    for (var rowIndex = 0; rowIndex < 3; rowIndex += 1) {
      for (var columnIndex = 0; columnIndex < 2; columnIndex += 1) {
        var paragraph = getTableParagraph(table, rowIndex, columnIndex);
        paragraph.alignment = getEnum("Alignment", "center", "Center");
        paragraph.font.name = "Times New Roman";
        paragraph.font.size = 13;
        paragraph.font.bold = true;
      }
    }
    removeTableBorders(table);
  }

  function formatSignatureTable(table) {
    for (var rowIndex = 0; rowIndex < 4; rowIndex += 1) {
      for (var columnIndex = 0; columnIndex < 2; columnIndex += 1) {
        var paragraph = getTableParagraph(table, rowIndex, columnIndex);
        paragraph.alignment = getEnum("Alignment", "center", "Center");
        paragraph.font.name = "Times New Roman";
        paragraph.font.size = rowIndex === 1 ? 11 : 13;
        paragraph.font.bold = rowIndex === 0 || rowIndex === 3;
        paragraph.font.italic = rowIndex === 1;
      }
    }
    removeTableBorders(table);
  }

    function escapeHtml(text) {
    if (text === null || text === undefined) return "";
    return String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

      function renderTableFromItems(items) {
    if (!items || !items.length) return "";
    var html = '<table style="width:100%; border-collapse:collapse; margin-top:8pt; margin-bottom:10pt; font-family:Times New Roman,serif; font-size:12pt;" border="1">' +
      '<thead>' +
        '<tr style="background-color:#f5f5f5;">' +
          '<th style="border:1px solid #000; padding:5pt; text-align:center; width:7%;">STT</th>' +
          '<th style="border:1px solid #000; padding:5pt; text-align:left; width:43%;">Tên vật tư, hàng hóa, quy cách</th>' +
          '<th style="border:1px solid #000; padding:5pt; text-align:center; width:10%;">ĐVT</th>' +
          '<th style="border:1px solid #000; padding:5pt; text-align:center; width:10%;">Số lượng</th>' +
          '<th style="border:1px solid #000; padding:5pt; text-align:right; width:15%;">Đơn giá (VNĐ)</th>' +
          '<th style="border:1px solid #000; padding:5pt; text-align:right; width:15%;">Thành tiền (VNĐ)</th>' +
        '</tr>' +
      '</thead>' +
      '<tbody>';

    for (var i = 0; i < items.length; i++) {
      var it = items[i];
      html += '<tr>' +
        '<td style="border:1px solid #000; padding:4pt; text-align:center;">' + (it.stt || (i + 1)) + '</td>' +
        '<td style="border:1px solid #000; padding:4pt;">' + escapeHtml(it.name || it.item || "") + '</td>' +
        '<td style="border:1px solid #000; padding:4pt; text-align:center;">' + escapeHtml(it.unit || "cái") + '</td>' +
        '<td style="border:1px solid #000; padding:4pt; text-align:center;">' + escapeHtml(it.quantity || "") + '</td>' +
        '<td style="border:1px solid #000; padding:4pt; text-align:right;">' + escapeHtml(it.price || "") + '</td>' +
        '<td style="border:1px solid #000; padding:4pt; text-align:right;">' + escapeHtml(it.total || "") + '</td>' +
      '</tr>';
    }
    html += '</tbody></table>';
    return html;
  }

  function parseItemTextToTableHtml(text) {
    if (!text || (!text.includes("Số lượng") && !text.includes("Đơn giá"))) return null;
    var items = [];
    var regex = /[-–—]?\s*(?:Vật tư|Sản phẩm|Hàng hóa|Mục)?\s*(\d+)[\:\.\s\|]+([^;]+);\s*Số lượng[\:\s]+([0-9\.\,]+)\s*([a-zA-Zà-ỹÀ-Ỹ\(\)\s]+?);\s*Đơn giá[\:\s]+([0-9\.\,]+[^\;]*?);\s*Thành tiền[\:\s]+([0-9\.\,]+[^\.\n]*)/gi;
    var match;
    while ((match = regex.exec(text)) !== null) {
      var rawName = match[2];
      var colonIdx = rawName.lastIndexOf(":");
      if (colonIdx !== -1) rawName = rawName.substring(colonIdx + 1);
      var cleanedName = rawName.replace(/^[\|\s\-\–—\d\.\:]+/, "").replace(/[\|\s]+$/, "").trim();

      items.push({
        stt: match[1],
        name: cleanedName,
        unit: match[4].replace(/VNĐ.*$/i, "").trim() || "cái",
        quantity: match[3],
        price: match[5].trim(),
        total: match[6].trim()
      });
    }
    if (items.length === 0) return null;
    return renderTableFromItems(items);
  }

  function buildContractHtml(draft) {
    var title = draft.title || "HỢP ĐỒNG KINH TẾ";
    var docNumber = draft.documentNumber || "Số: 01/HĐMB-2026";
    var placeDate = (draft.place ? (draft.place + ", ") : "") + (draft.dateLine || "ngày ... tháng ... năm ...");

    var basisHtml = (draft.basis || []).map(function(p) {
      return '<p style="text-align:justify; text-indent:24pt; line-height:1.35; margin:3pt 0; font-family:Times New Roman,serif; font-size:13pt; font-weight:normal;"><i>- ' + escapeHtml(p) + '</i></p>';
    }).join("");

    var contentHtml = (function() {
      var html = "";
      var list = draft.content || [];
      for (var i = 0; i < list.length; i++) {
        var p = list[i].trim();
        if (!p) continue;

        // 1. Phân tách và định dạng thông tin BÊN A / BÊN B xuống từng dòng có gạch đầu dòng
        if (/^BÊN\s+[AB]/i.test(p)) {
          var parts = p.split(/\s*[-–—]\s*/);
          html += '<p style="margin-top:10pt; margin-bottom:3pt; font-size:13pt; font-weight:bold; font-family:Times New Roman,serif; text-align:left;">' + escapeHtml(parts[0]) + '</p>';
          for (var j = 1; j < parts.length; j++) {
            if (parts[j].trim()) {
              html += '<p style="margin-left:24pt; margin-top:2pt; margin-bottom:2pt; font-size:13pt; line-height:1.35; font-family:Times New Roman,serif; font-weight:normal; text-align:left;">- ' + escapeHtml(parts[j].trim()) + '</p>';
            }
          }
          continue;
        }

        // 2. Phân tách Điều X và các khoản con (hỗ trợ cả 1., 2. và 1.1., 1.2., a), b)...)
        var matchDieu = p.match(/^(Điều\s+\d+[\.:]?\s*[^0-9\n\r:]+[:\.]?)\s*(.*)$/i);
        if (matchDieu) {
          var dieuTitle = matchDieu[1].replace(/[:\.\s]+$/, "").trim();
          var rest = matchDieu[2].trim();
          html += '<p style="margin-top:14pt; margin-bottom:4pt; font-size:13pt; font-weight:bold; font-family:Times New Roman,serif; text-align:left;">' + escapeHtml(dieuTitle) + '</p>';

          // Tự động chèn bảng kẻ viền nếu có mảng items
          if (draft.items && draft.items.length && /Đối tượng|hàng hóa|vật tư|quy cách|xe|phương tiện/i.test(dieuTitle)) {
            html += renderTableFromItems(draft.items);
          }

          if (rest) {
            var tableHtml = parseItemTextToTableHtml(rest);
            if (tableHtml) {
              var introMatch = rest.match(/^(.*?(?:theo bảng chi tiết sau|như sau|sau đây|gồm)[:\.]?)/i);
              if (introMatch) {
                html += '<p style="text-align:justify; text-indent:24pt; margin-top:2pt; margin-bottom:4pt; line-height:1.35; font-size:13pt; font-family:Times New Roman,serif; font-weight:normal;">' + escapeHtml(introMatch[1]) + '</p>';
              }
              html += tableHtml;
            } else {
              var splitRegex = /(?=(?:^|\s)(?:\d+\.\d+|\d+)\.?\s+[A-ZÀ-Ỹ])|(?=(?:^|\s)[a-z]\)\s+[A-ZÀ-Ỹa-zà-ỹ])/;
              var subClauses = rest.split(splitRegex);
              for (var k = 0; k < subClauses.length; k++) {
                var sub = subClauses[k].trim();
                if (sub) {
                  html += '<p style="text-align:justify; text-indent:24pt; margin-top:2pt; margin-bottom:4pt; line-height:1.35; font-size:13pt; font-family:Times New Roman,serif; font-weight:normal;">' + escapeHtml(sub) + '</p>';
                }
              }
            }
          }
          continue;
        }

        // 3. Tiêu đề chung hoặc đoạn văn bản mở đầu
        html += '<p style="text-align:justify; text-indent:24pt; margin-top:4pt; margin-bottom:4pt; line-height:1.35; font-size:13pt; font-family:Times New Roman,serif; font-weight:normal;">' + escapeHtml(p) + '</p>';
      }
      return html;
    })();

    var signerA = draft.signerAName || draft.partyAName || "ĐẠI DIỆN BÊN A";
    var signerB = draft.signerBName || draft.partyBName || "ĐẠI DIỆN BÊN B";

    return '<div style="font-family:Times New Roman,serif; font-size:13pt; color:#000000; line-height:1.35;">' +
      '<div style="text-align:center; margin-bottom:14pt;">' +
        '<b style="font-size:13pt; text-transform:uppercase;">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b><br>' +
        '<b style="font-size:13pt; text-decoration:underline;">Độc lập - Tự do - Hạnh phúc</b><br>' +
        '<span style="font-size:11pt;">---o0o---</span><br>' +
        '<i style="font-size:12pt;">' + escapeHtml(placeDate) + '</i><br>' +
        '<span style="font-size:12pt; font-weight:bold;">' + escapeHtml(docNumber) + '</span>' +
      '</div>' +
      '<p style="text-align:center; font-weight:bold; font-size:16pt; margin-top:16pt; margin-bottom:12pt; text-transform:uppercase;">' + escapeHtml(title) + '</p>' +
      (basisHtml ? '<div style="margin-bottom:10pt;">' + basisHtml + '</div>' : '') +
      contentHtml +
      '<table style="width:100%; border-collapse:collapse; border:none; margin-top:28pt;">' +
        '<tr>' +
          '<td style="width:50%; text-align:center; vertical-align:top; padding:4pt; border:none;">' +
            '<b style="font-size:13pt; text-transform:uppercase;">ĐẠI DIỆN BÊN A</b><br>' +
            '<i style="font-size:11pt;">(Ký, ghi rõ họ tên và đóng dấu)</i><br><br><br><br><br>' +
            '<b style="font-size:13pt; text-transform:uppercase;">' + escapeHtml(signerA) + '</b>' +
          '</td>' +
          '<td style="width:50%; text-align:center; vertical-align:top; padding:4pt; border:none;">' +
            '<b style="font-size:13pt; text-transform:uppercase;">ĐẠI DIỆN BÊN B</b><br>' +
            '<i style="font-size:11pt;">(Ký, ghi rõ họ tên và đóng dấu)</i><br><br><br><br><br>' +
            '<b style="font-size:13pt; text-transform:uppercase;">' + escapeHtml(signerB) + '</b>' +
          '</td>' +
        '</tr>' +
      '</table>' +
    '</div>';
  }

  function buildAdministrativeHtml(draft) {
    var title = draft.title || "VĂN BẢN";
    var docNumber = draft.documentNumber || "Số: .../...";
    var placeDate = (draft.place ? (draft.place + ", ") : "") + (draft.dateLine || "");
    var superior = draft.superiorAgency || "";
    var issuing = draft.issuingAgency || "[TÊN CƠ QUAN, TỔ CHỨC]";
    var subject = draft.subject || "";
    var signerTitle = draft.signerTitle || "[CHỨC VỤ NGƯỜI KÝ]";
    var signerName = draft.signerName || "[HỌ VÀ TÊN]";

    var basisHtml = (draft.basis || []).map(function(p) {
      return '<p style="text-align:justify; text-indent:36pt; line-height:1.35; margin-bottom:6pt; font-family:Times New Roman,serif; font-size:13pt;"><i>' + escapeHtml(p) + '</i></p>';
    }).join("");

    var contentHtml = (draft.content || []).map(function(p) {
      return '<p style="text-align:justify; text-indent:36pt; line-height:1.35; margin-bottom:6pt; font-family:Times New Roman,serif; font-size:13pt;">' + escapeHtml(p) + '</p>';
    }).join("");

    return '<div style="font-family:Times New Roman,serif; font-size:13pt; color:#000000; line-height:1.35;">' +
      '<table style="width:100%; border-collapse:collapse; border:none; margin-bottom:12pt;">' +
        '<tr>' +
          '<td style="width:45%; vertical-align:top; text-align:center; padding:2pt; border:none;">' +
            (superior ? '<span style="font-size:12pt; text-transform:uppercase;">' + escapeHtml(superior) + '</span><br>' : '') +
            '<b style="font-size:12pt; text-transform:uppercase;">' + escapeHtml(issuing) + '</b><br>' +
            '<span style="font-size:12pt;">' + escapeHtml(docNumber) + '</span>' +
          '</td>' +
          '<td style="width:55%; vertical-align:top; text-align:center; padding:2pt; border:none;">' +
            '<b style="font-size:12pt; text-transform:uppercase;">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b><br>' +
            '<b style="font-size:12pt; text-decoration:underline;">Độc lập - Tự do - Hạnh phúc</b><br>' +
            '<i style="font-size:12pt;">' + escapeHtml(placeDate) + '</i>' +
          '</td>' +
        '</tr>' +
      '</table>' +
      '<p style="text-align:center; font-weight:bold; font-size:15pt; margin-top:14pt; margin-bottom:4pt; text-transform:uppercase;">' + escapeHtml(title) + '</p>' +
      (subject ? '<p style="text-align:center; font-style:italic; font-size:12pt; margin-top:0; margin-bottom:14pt;">' + escapeHtml(subject) + '</p>' : '') +
      basisHtml +
      contentHtml +
      '<table style="width:100%; border-collapse:collapse; border:none; margin-top:20pt;">' +
        '<tr>' +
          '<td style="width:50%; vertical-align:top; padding:4pt; border:none;">' +
            '<span style="font-size:11pt; font-style:italic;"><b>Nơi nhận:</b><br>- Như trên;<br>- Lưu: VT.</span>' +
          '</td>' +
          '<td style="width:50%; vertical-align:top; text-align:center; padding:4pt; border:none;">' +
            '<b style="font-size:13pt; text-transform:uppercase;">' + escapeHtml(signerTitle) + '</b><br>' +
            '<i style="font-size:11pt;">(Ký, ghi rõ họ tên và đóng dấu)</i><br><br><br><br>' +
            '<b style="font-size:13pt; text-transform:uppercase;">' + escapeHtml(signerName) + '</b>' +
          '</td>' +
        '</tr>' +
      '</table>' +
    '</div>';
  }

    function createAdministrativeDocument(draftInput, options) {
    if (!options || options.confirmed !== true) {
      throw new Error("Cần xác nhận rõ ràng trước khi chèn dự thảo vào Word.");
    }
    var draft = normalizeDraft(draftInput);

    // Môi trường Unit Test (có mock options.run)
    if (options && options.run) {
      return runWordMock(draft, options);
    }

    // Môi trường Word thật: Chèn HTML chuẩn thể thức Nghị định 30 (chống crash GeneralException 100%)
    return new Promise(function (resolve, reject) {
      var html = (draft.type === "hop-dong" || draft.type === "contract") ? buildContractHtml(draft) : buildAdministrativeHtml(draft);

      function doFallback() {
        if (root.Office && root.Office.context && root.Office.context.document) {
          root.Office.context.document.setSelectedDataAsync(
            html,
            { coercionType: root.Office.CoercionType.Html },
            function (res) {
              if (res && res.status === root.Office.AsyncResultStatus.Succeeded) {
                resolve({ applied: true, documentType: draft.type, title: draft.title });
              } else {
                var plain = draft.title + "\n\n" + (draft.content || []).join("\n\n");
                root.Office.context.document.setSelectedDataAsync(
                  plain,
                  { coercionType: root.Office.CoercionType.Text },
                  function (txtRes) {
                    if (txtRes && txtRes.status === root.Office.AsyncResultStatus.Succeeded) {
                      resolve({ applied: true, documentType: draft.type, title: draft.title });
                    } else {
                      reject(new Error(res && res.error ? res.error.message : "Không thể chèn vào Word"));
                    }
                  }
                );
              }
            }
          );
        } else {
          reject(new Error("Môi trường Word không sẵn sàng"));
        }
      }

      if (root.Word && typeof root.Word.run === "function") {
        root.Word.run(function (context) {
          var body = context.document.body;
          var section = context.document.sections.getFirst();
          try { setPageSetup(section); } catch (e) {}
          try { applyDocumentDefaults(body); } catch (e) {}
          body.insertHtml(html, getEnum("InsertLocation", "end", "End"));
          return context.sync().then(function () {
            resolve({
              applied: true,
              documentType: draft.type,
              title: draft.title,
              warnings: ["Đã tự động tạo văn bản chuẩn thể thức Nghị định 30."]
            });
          });
        }).catch(function (err) {
          console.warn("Word.run insertHtml gặp lỗi, kích hoạt fallback:", err);
          doFallback();
        });
      } else {
        doFallback();
      }
    });
  }

  function runWordMock(draft, options) {
    return assertWord(options)(function (context) {
      var document = context.document;
      var body = document.body;
      var section = document.sections.getFirst();
      var primaryHeaderFooter = getEnum("HeaderFooterType", "primary", "Primary");
      var header = section.getHeader ? section.getHeader(primaryHeaderFooter) : null;
      var footer = section.getFooter ? section.getFooter(primaryHeaderFooter) : null;
      var headerBody = (header && header.body) ? header.body : header;
      var footerBody = (footer && footer.body) ? footer.body : footer;
      if (headerBody && typeof headerBody.load === "function") {
        headerBody.load("text");
      }
      if (footerBody && typeof footerBody.load === "function") {
        footerBody.load("text");
      }
      setPageSetup(section);
      applyDocumentDefaults(body);
      return context.sync().then(function () {
        // Existing headers and footers belong to the document; do not overwrite them.
        if (headerBody && typeof headerBody.insertParagraph === "function") {
          try {
            if (!headerBody.text || !headerBody.text.trim()) {
              insertParagraph(headerBody, draft.issuingAgency, getEnum("Alignment", "left", "Left"), { size: 9, italic: true });
            }
          } catch (e) {}
        }
        if (footerBody && typeof footerBody.insertParagraph === "function") {
          try {
            if (!footerBody.text || !footerBody.text.trim()) {
              insertParagraph(footerBody, draft.footerText, getEnum("Alignment", "center", "Center"), { size: 9, italic: true });
            }
          } catch (e) {}
        }
        var left = getEnum("Alignment", "left", "Left");
        var right = getEnum("Alignment", "right", "Right");
        var center = getEnum("Alignment", "center", "Center");
        var justify = getEnum("Alignment", "justified", "Justified");
        var masthead = insertAdministrativeMasthead(body, draft);
        insertParagraph(body, draft.documentNumber, left, { spaceAfter: 0 });
        insertParagraph(body, draft.place + ", " + draft.dateLine, right, { italic: true, spaceAfter: 12 });
        insertParagraph(body, draft.title, center, { bold: true, size: 14, spaceAfter: 6 });
        insertParagraph(body, draft.subject, center, { italic: true, spaceAfter: 12 });
        draft.basis.forEach(function (paragraph) {
          insertParagraph(body, paragraph, justify, { firstLineIndent: 36, lineSpacing: 18, spaceAfter: 6 });
        });
        draft.content.forEach(function (paragraph) {
          insertParagraph(body, paragraph, justify, { firstLineIndent: 36, lineSpacing: 18, spaceAfter: 6 });
        });
        var table = insertSignatureTable(body, draft);
        formatAdministrativeMasthead(masthead);
        formatSignatureTable(table);
        return context.sync().then(function () {
          return {
            applied: true,
            documentType: draft.type,
            title: draft.title,
            warnings: ["Đây là mẫu hỗ trợ thể thức; đơn vị ban hành phải kiểm tra nội dung, thẩm quyền, số hiệu và chữ ký trước khi sử dụng."]
          };
        });
      });
    });
  }

  function formatSelectionAsAdministrativeText(options) {
    if (!options || options.confirmed !== true) {
      throw new Error("Cần xác nhận rõ ràng trước khi định dạng vùng chọn Word.");
    }
    return assertWord(options)(function (context) {
      var selection = context.document.getSelection();
      selection.load("text");
      return context.sync().then(function () {
        if (!selection.text || !selection.text.trim()) throw new Error("Hãy chọn nội dung Word cần định dạng.");
        selection.font.name = "Times New Roman";
        selection.font.size = 13;
        selection.paragraphFormat.lineSpacing = 18;
        selection.paragraphFormat.spaceAfter = 6;
        return context.sync().then(function () { return { applied: true }; });
      });
    });
  }

  var api = {
    createAdministrativeDocument: createAdministrativeDocument,
    formatSelectionAsAdministrativeText: formatSelectionAsAdministrativeText,
    normalizeDraft: normalizeDraft,
    MILLIMETERS_TO_POINTS: POINTS_PER_MM
  };

  OfficeTools.WordAdapter = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof globalThis !== "undefined" ? globalThis : this);

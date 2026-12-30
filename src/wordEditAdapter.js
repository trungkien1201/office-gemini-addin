(function (root) {
  "use strict";

  var OfficeTools = root.OfficeTools = root.OfficeTools || {};

  function assertWord(options) {
    var run = options && options.run;
    if (run) return run;
    if (!root.Word || typeof root.Word.run !== "function") {
      throw new Error("Tác vụ này chỉ chạy trong Word có Office.js.");
    }
    return root.Word.run;
  }

  function formatInlineText(str) {
    if (!str) return "";
    var underscores = [];
    var safe = String(str)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/_{3,}/g, function (m) {
        var idx = underscores.length;
        underscores.push(m);
        return "\u0000UFILL" + idx + "\u0000";
      })
      .replace(/\*\*\*([^*]+)\*\*\*/g, "<b><i>$1</i></b>")
      .replace(/\*\*([^*]+)\*\*/g, "<b>$1</b>")
      .replace(/__([^_]+)__/g, "<b>$1</b>")
      .replace(/\*([^*]+)\*/g, "<i>$1</i>")
      .replace(/_([^_]+)_/g, "<i>$1</i>")
      .replace(/`([^`]+)`/g, "<code>$1</code>")
      .replace(/&lt;br\s*\/?&gt;/gi, "<br />");
    if (underscores.length) {
      safe = safe.replace(/\u0000UFILL(\d+)\u0000/g, function (_, idx) {
        return underscores[Number(idx)];
      });
    }
    return safe;
  }

  function replaceUnderscoreFillWithDots(str, minLen) {
    if (!str) return "";
    var threshold = minLen || 5;
    var re = new RegExp("_{" + threshold + ",}", "g");
    return String(str).replace(re, function (m) {
      return new Array(m.length + 1).join(".");
    });
  }

  function isDecoratorLine(str) {
    if (!str || typeof str !== "string") return false;
    var t = str.trim();
    if (!t) return false;
    // Bắt triệt để các dạng dòng trang trí o0o: ---o0o---, --- o0o ---, — o0o —, – o0o –, o0o
    if (/^[\-\–\—\―\─\═\*\=_~\s]*o\s*0\s*o[\-\–\—\―\─\═\*\=_~\s]*$/i.test(t)) {
      return true;
    }
    // Bắt các đường kẻ phân cách rác dài >= 5 ký tự (không chứa chữ hoặc dấu chấm điền biểu mẫu)
    if (/^[\-\–\—\―\─\═\*\=_~o0\s]{5,}$/i.test(t)) {
      return true;
    }
    return false;
  }

  function mergeBrokenLabelParagraphsInHtml(html) {
    var pRegex = /<p\b[^>]*>([\s\S]*?)<\/p>/gi;
    var matches = [];
    var m;
    while ((m = pRegex.exec(html)) !== null) {
      matches.push({
        start: m.index,
        end: m.index + m[0].length,
        full: m[0],
        body: m[1]
      });
    }
    if (matches.length < 2) return html;
    var out = "";
    var cursor = 0;
    for (var idx = 0; idx < matches.length; idx++) {
      var cur = matches[idx];
      if (idx + 1 < matches.length) {
        var nxt = matches[idx + 1];
        var between = html.slice(cur.end, nxt.start);
        if (/^\s*$/.test(between)) {
          var curPlain = cur.body.replace(/<[^>]+>/g, "").replace(/&nbsp;/gi, " ").trim();
          var nxtPlain = nxt.body.replace(/<[^>]+>/g, "").replace(/&nbsp;/gi, " ").trim();
          if (curPlain.length > 0 && curPlain.length < 90 && /:\s*$/.test(curPlain) &&
              nxtPlain.length >= 5 && /^[\.\s_…\-]+$/.test(nxtPlain)) {
            var normDots = replaceUnderscoreFillWithDots(nxtPlain, 5);
            out += html.slice(cursor, cur.start);
            out += '<p style="font-family:&quot;Times New Roman&quot;, Times, serif; font-size:13pt; line-height:1.35; color:#000000; margin-top:4pt; margin-bottom:4pt; text-align:left; text-indent:0;">' +
              cur.body.replace(/\s+$/, "") + " " + normDots + "</p>";
            cursor = nxt.end;
            idx++;
            continue;
          }
        }
      }
      out += html.slice(cursor, cur.end);
      cursor = cur.end;
    }
    out += html.slice(cursor);
    return out;
  }

  function cleanListPrefix(text) {
    return String(text || "").trim().replace(/^[a-z0-9]+[\.\)]\s*/i, "");
  }

  function isHtmlContent(str) {
    if (!str || typeof str !== "string") return false;
    var trimmed = str.trim();
    return /^<(?:table|div|p|section|article|span|h[1-6]|ul|ol|hr)\b/i.test(trimmed) ||
           /<\/(?:table|div|p|section|article|span|td|tr|ul|ol)>/i.test(trimmed);
  }

  function unescapeNewlines(str) {
    if (!str || typeof str !== "string") return "";
    return str.replace(/\\r\\n/g, "\n").replace(/\\n/g, "\n").replace(/\\t/g, "\t");
  }

  function isInlineSnippet(text) {
    if (!text || typeof text !== "string") return true;
    var trimmed = text.trim();
    if (trimmed.length > 120) return false;
    if (trimmed.indexOf("\n") !== -1 || trimmed.indexOf("\\n") !== -1) return false;
    if (/^\|.*\|$/.test(trimmed)) return false;
    if (/^#{1,6}\s/.test(trimmed)) return false;
    if (isHtmlContent(trimmed)) return false;
    return true;
  }

  function sanitizeWordHtml(html) {
    if (!html || typeof html !== "string") return "";
    var sanitized = html.replace(/[\u000B\v]/g, "\n");

    // 1. Chuyển các thẻ <br> / <br /> nằm bên trong <p ...>...</p> thành ngắt đoạn chuẩn
    var paraBreak = '</p><p style="font-family:&quot;Times New Roman&quot;, Times, serif; font-size:13pt; line-height:1.35; color:#000000; margin-top:4pt; margin-bottom:4pt; text-align:left; text-indent:0;">';
    sanitized = sanitized.replace(/(<p\b[^>]*>)([\s\S]*?)(<\/p>)/gi, function (match, pOpen, pBody, pClose) {
      var bodyReplaced = pBody.replace(/<br\s*\/?>/gi, paraBreak);
      return pOpen + bodyReplaced + pClose;
    });

    // 1b. Gộp các đoạn nhãn bị tách rời trong HTML (BROKEN_LABEL_LINE) trước khi lọc decorator
    sanitized = mergeBrokenLabelParagraphsInHtml(sanitized);

    // 1c. Xóa các đoạn chỉ chứa decorator o0o hoặc dòng kẻ rác
    sanitized = sanitized.replace(/(<p\b[^>]*>)([\s\S]*?)(<\/p>)/gi, function (match, pOpen, pBody, pClose) {
      var plain = pBody.replace(/<[^>]+>/g, "").replace(/&nbsp;/gi, " ").trim();
      if (plain && isDecoratorLine(plain)) {
        return "";
      }
      return match;
    });

    // 2. Chuẩn hóa từng thẻ <p ...>...</p> tránh lỗi kéo toạc lề 2 bên và chuẩn hóa gạch dưới dài _{8,}
    sanitized = sanitized.replace(/(<p\b)([^>]*)(>)([\s\S]*?)(<\/p>)/gi, function (match, pStart, pAttrs, pCloseTag, pContent, pEnd) {
      var plainText = pContent.replace(/<[^>]+>/g, "").replace(/&nbsp;/gi, " ").trim();
      if (/[^\s_]/.test(plainText) && /_{8,}/.test(plainText)) {
        pContent = pContent.replace(/(^|>)([^<]+)/g, function (_, prefix, txt) {
          return prefix + replaceUnderscoreFillWithDots(txt, 8);
        });
        plainText = pContent.replace(/<[^>]+>/g, "").replace(/&nbsp;/gi, " ").trim();
      }
      var hasFormDots = /(?:\.\s*){3,}|_{3,}|…{2,}/.test(plainText);
      var hasLongDots = /(?:\.\s*){5,}/.test(plainText);
      var hasColonWithDots = /:\s*(?:(?:\.\s*){2,}|-{5,})/.test(plainText);
      var endsWithColon = /:\s*$/.test(plainText);
      var isParenNote = /^\([^)]+\):?$/.test(plainText);
      var isKinhGui = /^Kính\s+gửi/i.test(plainText);

      if (hasFormDots || hasLongDots || hasColonWithDots || endsWithColon || isParenNote || isKinhGui) {
        var newAttrs = pAttrs;
        // Xóa thuộc tính align="justify" nếu có
        newAttrs = newAttrs.replace(/\balign\s*=\s*["']?justify["']?/gi, 'align="left"');
        if (/style\s*=\s*["'][^"']*["']/i.test(newAttrs)) {
          newAttrs = newAttrs.replace(/style\s*=\s*(["'])([^"']*)(["'])/i, function (sMatch, q1, sVal, q2) {
            var updatedStyle = sVal;
            if (/text-align\s*:\s*justify/i.test(updatedStyle)) {
              updatedStyle = updatedStyle.replace(/text-align\s*:\s*justify/gi, "text-align:left");
            } else if (!/text-align\s*:\s*/i.test(updatedStyle)) {
              updatedStyle += "; text-align:left";
            }
            if (/text-indent\s*:\s*[^;"]+/i.test(updatedStyle)) {
              updatedStyle = updatedStyle.replace(/text-indent\s*:\s*[^;"]+/gi, "text-indent:0");
            } else {
              updatedStyle += "; text-indent:0";
            }
            return 'style=' + q1 + updatedStyle + q2;
          });
        } else {
          newAttrs += ' style="text-align:left; text-indent:0;"';
        }
        return pStart + newAttrs + pCloseTag + pContent + pEnd;
      }
      return pStart + pAttrs + pCloseTag + pContent + pEnd;
    });

    // 3. Bọc bằng <div> với text-align:left; color:#000000; (TUYỆT ĐỐI KHÔNG để text-align:justify; trên wrapper <div>)
    sanitized = sanitized.replace(/(<div\b[^>]*style\s*=\s*["'][^"']*)text-align\s*:\s*justify;?/gi, "$1text-align:left;");

    var trimmed = sanitized.trim();
    if (!/<div style="font-family/i.test(trimmed)) {
      return '<div style="font-family:&quot;Times New Roman&quot;, Times, serif; mso-ascii-font-family:&quot;Times New Roman&quot;; mso-hansi-font-family:&quot;Times New Roman&quot;; font-size:13pt; line-height:1.35; color:#000000; text-align:left;">' + trimmed + '</div>';
    }
    return trimmed;
  }

  function textToWordHtml(raw) {
    if (!raw) return "";
    raw = unescapeNewlines(raw);
    if (isHtmlContent(raw)) {
      return sanitizeWordHtml(raw);
    }
    // Bảo vệ <br> trong dòng bảng Markdown | ... | để không làm vỡ cấu trúc bảng
    var protectedRaw = String(raw).replace(/^(\|.*\|)$/gm, function (tblLine) {
      return tblLine.replace(/<br\s*\/?>/gi, "__MD_TABLE_BR__");
    });
    protectedRaw = protectedRaw.replace(/[\u000B\v]/g, "\n").replace(/<br\s*\/?>/gi, "\n");
    var rawLines = protectedRaw.split(/\r?\n/);
    var lines = [];

    for (var lIdx = 0; lIdx < rawLines.length; lIdx++) {
      var curL = rawLines[lIdx];
      var curTrim = curL.trim();

      // Bỏ dòng trang trí rác o0o
      if (isDecoratorLine(curTrim)) {
        continue;
      }

      // Gộp dòng nhãn bị tách rời (BROKEN_LABEL_LINE)
      // nếu dòng i kết thúc bằng dấu : (ngắn < 90 ký tự) VÀ dòng kế tiếp i + 1 CHỈ chứa toàn dấu chấm/gạch dưới/khoảng trắng (^[\.\s_…\-]+$ dài >= 5 ký tự)
      if (curTrim.length > 0 && curTrim.length < 90 && /:\s*$/.test(curTrim) && lIdx + 1 < rawLines.length) {
        var nextImmediate = rawLines[lIdx + 1].trim();
        var mergedIdx = -1;
        if (nextImmediate.length >= 5 && /^[\.\s_…\-]+$/.test(nextImmediate)) {
          mergedIdx = lIdx + 1;
        } else if (!nextImmediate) {
          var nIdx = lIdx + 2;
          while (nIdx < rawLines.length && !rawLines[nIdx].trim()) {
            nIdx++;
          }
          if (nIdx < rawLines.length) {
            var nextNonEmpty = rawLines[nIdx].trim();
            if (nextNonEmpty.length >= 5 && /^[\.\s_…]+$/.test(nextNonEmpty)) {
              mergedIdx = nIdx;
            }
          }
        }
        if (mergedIdx !== -1) {
          var normDots = replaceUnderscoreFillWithDots(rawLines[mergedIdx].trim(), 5);
          curL = curTrim + " " + normDots;
          lIdx = mergedIdx;
        }
      }

      // Chuẩn hóa dòng chỉ có gạch dưới dài _{8,} kèm nhãn, giữ nguyên dấu chấm của bản gốc
      if (/[^\s_]/.test(curL) && /_{8,}/.test(curL)) {
        curL = replaceUnderscoreFillWithDots(curL, 8);
      }

      lines.push(curL);
    }

    var html = '<div style="font-family:&quot;Times New Roman&quot;, Times, serif; mso-ascii-font-family:&quot;Times New Roman&quot;; mso-hansi-font-family:&quot;Times New Roman&quot;; font-size:13pt; line-height:1.35; color:#000000; text-align:left;">';
    var tableRows = [];
    var pFontBase = 'font-family:&quot;Times New Roman&quot;, Times, serif; color:#000000; ';

    function flushTable() {
      if (!tableRows.length) return "";
      var colCount = tableRows[0] ? tableRows[0].length : 0;
      var t = '<table style="width:100%; border-collapse:collapse; margin:10pt 0; font-family:&quot;Times New Roman&quot;, Times, serif; mso-ascii-font-family:&quot;Times New Roman&quot;; mso-hansi-font-family:&quot;Times New Roman&quot;; font-size:13pt; border:1px solid #000000;" border="1">';
      for (var r = 0; r < tableRows.length; r++) {
        var row = tableRows[r];
        var isHeader = (r === 0);
        t += '<tr' + (isHeader ? ' style="background-color:#f2f2f2; font-weight:bold;"' : '') + '>';
        for (var c = 0; c < row.length; c++) {
          var tag = isHeader ? 'th' : 'td';
          var align = isHeader ? 'center' : 'left';
          var widthStyle = '';
          if (colCount === 2) {
            widthStyle = c === 0 ? 'width:55%;' : 'width:45%;';
          }
          t += '<' + tag + ' style="border:1px solid #000000; padding:6pt 8pt; text-align:' + align + '; vertical-align:top; font-size:13pt; line-height:1.35; font-family:&quot;Times New Roman&quot;, Times, serif; mso-ascii-font-family:&quot;Times New Roman&quot;; mso-hansi-font-family:&quot;Times New Roman&quot;; ' + widthStyle + '">' + formatInlineText(row[c]) + '</' + tag + '>';
        }
        t += '</tr>';
      }
      t += '</table>';
      tableRows = [];
      return t;
    }

    for (var i = 0; i < lines.length; i++) {
      var line = lines[i].trim();

      if (/^\|.*\|$/.test(line)) {
        var cleanTableLine = line.replace(/__MD_TABLE_BR__/g, "<br />");
        var cells = cleanTableLine.split("|").slice(1, -1);
        for (var cIdx = 0; cIdx < cells.length; cIdx++) cells[cIdx] = cells[cIdx].trim();
        var isSep = true;
        for (var k = 0; k < cells.length; k++) {
          if (!/^[\-:\s]+$/.test(cells[k])) { isSep = false; break; }
        }
        if (isSep) continue;
        tableRows.push(cells);
        continue;
      } else {
        if (tableRows.length) html += flushTable();
      }

      if (!line) continue;

      // 1. Quốc hiệu (Nghị định 30/2020/NĐ-CP: Cỡ 12-13pt, in hoa, in đậm, căn giữa)
      if (/^CỘNG\s+HÒA\s+XÃ\s+HỘI\s+CHỦ\s+NGHĨA\s+VIỆT\s+NAM/i.test(line)) {
        html += '<p style="' + pFontBase + 'font-size:12pt; font-weight:bold; text-align:center; margin-top:2pt; margin-bottom:2pt; letter-spacing:0.3pt;"><b>' + formatInlineText(line) + '</b></p>';
        continue;
      }

      // 2. Tiêu ngữ (Nghị định 30/2020/NĐ-CP: Cỡ 13-14pt, in đậm, căn giữa, có gạch nối phân cách)
      if (/^Độc\s+lập\s+[–\-—]\s*Tự\s+do\s+[–\-—]\s*Hạnh\s+phúc/i.test(line)) {
        html += '<p style="' + pFontBase + 'font-size:13pt; font-weight:bold; text-align:center; margin-top:2pt; margin-bottom:4pt;"><b>' + formatInlineText(line) + '</b></p>';
        html += '<p style="' + pFontBase + 'text-align:center; margin-top:0pt; margin-bottom:8pt; font-size:10pt;"><u>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</u></p>';
        continue;
      }

      // 3. Đường kẻ trang trí hoặc phân cách rác: ----------o0o----------, — o0o —, o0o, v.v.
      if (isDecoratorLine(line)) {
        continue;
      }

      // 4. Địa danh và ngày tháng (Nghị định 30: in nghiêng, căn phải)
      if (/^(?:[A-Za-zÀ-ỹ\s\.\,]+,\s*)?ngày\s+\d+\s+tháng\s+\d+\s+năm\s+\d+/i.test(line) ||
          /^(?:[A-Za-zÀ-ỹ\s\.\,]+,\s*)?ngày\s+\.{2,}\s*tháng\s+\.{2,}\s*năm\s+\.{2,}/i.test(line)) {
        html += '<p style="' + pFontBase + 'font-size:13pt; font-style:italic; text-align:right; margin-top:6pt; margin-bottom:12pt; padding-right:15pt;"><em>' + formatInlineText(line) + '</em></p>';
        continue;
      }

      // 5. Tiêu đề văn bản: ĐƠN KHIẾU NẠI, ĐƠN XIN..., TỜ TRÌNH, QUYẾT ĐỊNH, BÁO CÁO... (in hoa đậm, 14-16pt, căn giữa)
      var isDocTitle = /^(ĐƠN\s+[A-ZÀ-Ỹ\s]+|TỜ\s+TRÌNH|QUYẾT\s+ĐỊNH|BÁO\s+CÁO|BIÊN\s+BẢN|GIẤY\s+[A-ZÀ-Ỹ\s]+|THÔNG\s+BÁO|BẢN\s+CAM\s+KẾT|GIẤY\s+XÁC\s+NHẬN)\b/i.test(line);
      if (isDocTitle && line.length < 100) {
        html += '<p style="' + pFontBase + 'font-size:15pt; font-weight:bold; text-align:center; margin-top:14pt; margin-bottom:4pt; text-transform:uppercase;"><b>' + formatInlineText(line) + '</b></p>';
        continue;
      }

      // 6. Trích yếu: (Về việc: ...) (in nghiêng, căn giữa)
      if (/^\(Về\s+việc:?[^\)]+\)/i.test(line)) {
        html += '<p style="' + pFontBase + 'font-size:12pt; font-style:italic; text-align:center; margin-top:0pt; margin-bottom:12pt;"><em>' + formatInlineText(line) + '</em></p>';
        continue;
      }

      // 7. Kính gửi: (in đậm, căn trái, thụt lề nhẹ)
      if (/^Kính\s+gửi\s*:?/i.test(line)) {
        var kgMatch = line.match(/^Kính\s+gửi\s*:?\s*([–\-—]\s*.+)$/i);
        if (kgMatch) {
          html += '<p style="' + pFontBase + 'font-size:13pt; font-weight:bold; text-align:left; text-indent:0; margin-top:8pt; margin-bottom:3pt; padding-left:15pt;"><b>Kính gửi:</b></p>';
          html += '<p style="' + pFontBase + 'margin-top:2pt; margin-bottom:2pt; margin-left:30pt; text-align:left; text-indent:0;">– ' + formatInlineText(kgMatch[1].replace(/^[–\-—]\s*/, "")) + '</p>';
        } else {
          html += '<p style="' + pFontBase + 'font-size:13pt; font-weight:bold; text-align:left; text-indent:0; margin-top:8pt; margin-bottom:4pt; padding-left:15pt;"><b>' + formatInlineText(line) + '</b></p>';
        }
        continue;
      }

      // 8. Chữ ký cuối đơn (Người làm đơn, Thủ trưởng... căn phải)
      if (/^(Người\s+làm\s+đơn|Người\s+viết\s+đơn|Người\s+khiếu\s+nại|Người\s+cam\s+đoan|Thủ\s+trưởng\s+đơn\s+vị|Giám\s+đốc|Hiệu\s+trưởng|Xác\s+nhận\s+của)\b/i.test(line)) {
        html += '<p style="' + pFontBase + 'font-size:13pt; font-weight:bold; text-align:right; margin-top:14pt; margin-bottom:2pt; padding-right:25pt;"><b>' + formatInlineText(line) + '</b></p>';
        continue;
      }
      if (/^\(Ký(?:\s+tên)?(?:,\s*ghi\s+rõ\s+họ\s+tên)?\)/i.test(line) || /^\(Ký\s+và\s+ghi\s+rõ\s+họ\s+tên\)/i.test(line)) {
        html += '<p style="' + pFontBase + 'font-size:11pt; font-style:italic; text-align:right; margin-top:2pt; margin-bottom:30pt; padding-right:15pt;"><em>' + formatInlineText(line) + '</em></p>';
        continue;
      }

      // Chú thích trong ngoặc đơn (sau Về việc và Ký): căn trái, nghiêng, không thụt lề
      if (/^\([^\)]+\):?$/.test(line)) {
        html += '<p style="' + pFontBase + 'font-size:12pt; font-style:italic; text-align:left; text-indent:0; margin-top:2pt; margin-bottom:4pt;"><em>' + formatInlineText(line) + '</em></p>';
        continue;
      }

      // 9. Dòng điền thông tin biểu mẫu có dấu chấm chấm / gạch chân / chuỗi chấm dài dính liền sau câu (căn trái thẳng hàng, không thụt lề)
      // VD: "Kết quả khám sức khỏe của tôi như sau: ...................." hoặc "quân sự tại: ...................."
      var hasFormDots = /(?:\.\s*){3,}|_{3,}|…{2,}/.test(line);
      var hasLongDots = /(?:\.\s*){5,}/.test(line);
      var hasColonWithDots = /:\s*(?:(?:\.\s*){2,}|-{5,})/.test(line);
      if (hasLongDots || hasFormDots || hasColonWithDots) {
        html += '<p style="text-align:left; text-indent:0; font-family:\'Times New Roman\', Times, serif; font-size:13pt; line-height:1.4; color:#000000; margin-top:4pt; margin-bottom:4pt;">' + formatInlineText(line) + '</p>';
        continue;
      }

      if (/^(\-{3,}|\*{3,}|_{3,})$/.test(line)) {
        html += '<hr style="border:0; border-top:1px solid #999; margin:8pt 0;" />';
        continue;
      }

      // Nhận diện dòng tiêu đề giáo án: TUẦN 22, Thứ Hai ngày..., TIẾNG VIỆT, BÀI 7: TIẾT 1+2...
      var isLessonTitle = /^TUẦN\s+\d+/i.test(line) ||
                          /^Thứ\s+[A-Za-zÀ-ỹ\s]+ngày\s+\d+/i.test(line) ||
                          /^(TIẾNG VIỆT|TOÁN|TỰ NHIÊN VÀ XÃ HỘI|ĐẠO ĐỨC|HOẠT ĐỘNG TRẢI NGHIỆM|LỊCH SỬ VÀ ĐỊA LÍ|KHOA HỌC|TIN HỌC|CÔNG NGHỆ|MĨ THUẬT|ÂM NHẠC|GIÁO DỤC THỂ CHẤT)\b/i.test(line) ||
                          /^(BÀI\s+\d+:?|TIẾT\s+\d+:?|KẾ HOẠCH BÀI DẠY|KẾ HOẠCH DẠY HỌC|GIÁO ÁN)/i.test(line);

      if (isLessonTitle) {
        var isSubject = /^(TIẾNG VIỆT|TOÁN|TỰ NHIÊN VÀ XÃ HỘI|ĐẠO ĐỨC|HOẠT ĐỘNG TRẢI NGHIỆM|LỊCH SỬ VÀ ĐỊA LÍ|KHOA HỌC|TIN HỌC|CÔNG NGHỆ|MĨ THUẬT|ÂM NHẠC|GIÁO DỤC THỂ CHẤT)\b/i.test(line);
        var uStyle = isSubject ? " text-decoration:underline;" : "";
        html += '<p style="' + pFontBase + 'font-size:13pt; font-weight:bold; text-align:center; margin-top:3pt; margin-bottom:3pt;' + uStyle + '"><b>' + formatInlineText(line) + '</b></p>';
        continue;
      }

      // Nhận diện mục La Mã: I. Yêu cầu cần đạt, II. Đồ dùng dạy học, III. Các hoạt động dạy và học chủ yếu
      var romanMatch = line.match(/^([IVXLCDM]+)\.\s*(.+)$/i);
      if (romanMatch) {
        html += '<p style="' + pFontBase + 'font-size:13pt; font-weight:bold; margin-top:10pt; margin-bottom:4pt; text-align:left; text-indent:0;"><b>' + formatInlineText(line) + '</b></p>';
        continue;
      }

      var hMatch = line.match(/^(#{1,6})\s+(.+)$/);
      if (hMatch) {
        var hLevel = hMatch[1].length;
        var fSize = hLevel === 1 ? "14pt" : (hLevel === 2 ? "13pt" : "12pt");
        html += '<p style="' + pFontBase + 'font-size:' + fSize + '; font-weight:bold; margin-top:10pt; margin-bottom:4pt; text-align:left; text-indent:0;"><b>' + formatInlineText(hMatch[2]) + '</b></p>';
        continue;
      }

      // Nhận diện mục đánh số / tiêu đề điều khoản / bước hoạt động: "1. HĐ Khởi động:", "2. Tiêu đề:"
      var numItemMatch = line.match(/^(\d+\.|\bĐiều\s+\d+:?|[a-z]\))\s*(.+)$/i);
      if (numItemMatch) {
        var prefix = numItemMatch[1];
        var rest = numItemMatch[2];
        if (/^[^:]+:/.test(rest)) {
          html += '<p style="' + pFontBase + 'margin-top:6pt; margin-bottom:4pt; text-align:left; text-indent:0; font-weight:bold;"><b>' + prefix + ' ' + formatInlineText(rest) + '</b></p>';
        } else {
          html += '<p style="' + pFontBase + 'margin-top:4pt; margin-bottom:4pt; text-align:left; text-indent:0;"><b>' + prefix + '</b> ' + formatInlineText(rest) + '</p>';
        }
        continue;
      }

      // Nhận diện gạch đầu dòng (hỗ trợ cả gạch nối -, en-dash –, em-dash — và dấu chấm tròn •)
      var bulletMatch = line.match(/^[\*\-\+•–—]\s*(.+)$/);
      if (bulletMatch) {
        html += '<p style="' + pFontBase + 'margin-top:2pt; margin-bottom:2pt; margin-left:30pt; text-align:left; text-indent:0;">– ' + formatInlineText(bulletMatch[1]) + '</p>';
        continue;
      }

      // Dòng giới thiệu ngắn kết thúc bằng dấu hai chấm (tránh căn đều kéo giãn khoảng trắng)
      if (line.length < 180 && /:\s*$/.test(line)) {
        html += '<p style="' + pFontBase + 'margin-top:4pt; margin-bottom:4pt; text-align:left; text-indent:0; font-size:13pt; line-height:1.35;">' + formatInlineText(line) + '</p>';
        continue;
      }

      // Đoạn văn thông thường: chỉ gán justify nếu >= 60 ký tự và tuyệt đối không chứa chuỗi chấm dài/dấu kết hai chấm; < 60 ký tự căn trái
      if (line.length >= 60) {
        if (/(?:\.\s*){5,}|(?:\.\s*){3,}|_{3,}|…{2,}/.test(line) || /:\s*$/.test(line) || /^\([^\)]+\):?$/.test(line)) {
          html += '<p style="text-align:left; text-indent:0; font-family:\'Times New Roman\', Times, serif; font-size:13pt; line-height:1.4; color:#000000; margin-top:4pt; margin-bottom:4pt;">' + formatInlineText(line) + '</p>';
        } else {
          html += '<p style="' + pFontBase + 'margin-top:4pt; margin-bottom:6pt; text-align:justify; text-indent:0.3in; font-size:13pt; line-height:1.35;">' + formatInlineText(line) + '</p>';
        }
      } else {
        html += '<p style="' + pFontBase + 'margin-top:4pt; margin-bottom:6pt; text-align:left; text-indent:0.3in; font-size:13pt; line-height:1.35;">' + formatInlineText(line) + '</p>';
      }
    }

    if (tableRows.length) html += flushTable();
    html += '</div>';
    return html;
  }

  function applyReplaceSelection(newText, options) {
    if (!newText || !String(newText).trim()) {
      return Promise.reject(new Error("Nội dung thay thế không được để trống."));
    }
    newText = unescapeNewlines(newText);
    var run = assertWord(options);
    return run(function (context) {
      var selection = context.document.getSelection();
      var paragraphs = selection.paragraphs;
      var canCheckList = true;
      var canLoadFont = false;
      try {
        paragraphs.load(["isListItem", "text"]);
      } catch (_) {
        try {
          paragraphs.load(["text"]);
        } catch (_) {
          canCheckList = false;
        }
      }
      if (selection.font && typeof selection.font.load === "function") {
        try {
          selection.font.load(["name", "size", "bold", "italic", "color"]);
          canLoadFont = true;
        } catch (_) {}
      }

      return context.sync().then(function () {
        var isList = canCheckList && paragraphs.items && paragraphs.items.length > 0 && !!paragraphs.items[0].isListItem;
        var insertLoc = root.Word && root.Word.InsertLocation ? root.Word.InsertLocation.replace : "Replace";

        var origFontName = (canLoadFont && selection.font && selection.font.name) ? selection.font.name : "Times New Roman";
        var origFontSize = (canLoadFont && selection.font && typeof selection.font.size === "number" && selection.font.size > 0) ? selection.font.size : 13;
        var origBold = canLoadFont && selection.font && selection.font.bold;
        var origItalic = canLoadFont && selection.font && selection.font.italic;
        var origColor = (canLoadFont && selection.font && selection.font.color) ? selection.font.color : "#000000";

        var isInline = isInlineSnippet(newText);
        var insertedRange = null;
        if (isList || isInline) {
          // Đoạn văn dạng danh sách hoặc cụm từ inline trong câu/ô bảng:
          // Chèn dưới dạng inline span (KHÔNG chèn thẻ khối <p> hay <div>)
          var cleanText = isList ? cleanListPrefix(newText) : newText;
          var inlineHtml = '<span style="font-family:&quot;' + origFontName + '&quot;, Times, serif; mso-ascii-font-family:&quot;' + origFontName + '&quot;; mso-hansi-font-family:&quot;' + origFontName + '&quot;; mso-bidi-font-family:&quot;' + origFontName + '&quot;; font-size:' + origFontSize + 'pt; color:' + origColor + ';' + (origItalic ? ' font-style:italic;' : '') + (origBold ? ' font-weight:bold;' : '') + '">' + formatInlineText(cleanText) + '</span>';

          if (typeof selection.insertHtml === "function") {
            try {
              insertedRange = selection.insertHtml(inlineHtml, insertLoc);
            } catch (_) {
              insertedRange = selection.insertText(cleanText, insertLoc);
            }
          } else {
            insertedRange = selection.insertText(cleanText, insertLoc);
          }
        } else {
          // Đoạn văn bình thường dạng khối / bảng biểu: dùng định dạng Rich Text đầy đủ
          var html = textToWordHtml(newText);
          if (typeof selection.insertHtml === "function") {
            try {
              insertedRange = selection.insertHtml(html, insertLoc);
            } catch (_) {
              insertedRange = selection.insertText(newText, insertLoc);
            }
          } else {
            insertedRange = selection.insertText(newText, insertLoc);
          }
        }

        if (isList || isInline) {
          if (insertedRange && insertedRange.font) {
            try {
              insertedRange.font.name = origFontName;
              insertedRange.font.size = origFontSize;
              if (origItalic) insertedRange.font.italic = true;
            } catch (_) {}
          } else if (selection.font) {
            try {
              selection.font.name = origFontName;
              selection.font.size = origFontSize;
              if (origItalic) selection.font.italic = true;
            } catch (_) {}
          }
        }

        return context.sync().catch(function (syncErr) {
          // Tự động fallback sang insertText nếu Office.js Word ném lỗi InvalidArgument do định dạng HTML
          if (syncErr && (syncErr.code === "InvalidArgument" || /InvalidArgument/i.test(syncErr.message || ""))) {
            var fallbackText = isList ? cleanListPrefix(newText) : newText;
            selection.insertText(fallbackText, insertLoc);
            if (selection.font) {
              try {
                selection.font.name = origFontName;
                selection.font.size = origFontSize;
              } catch (_) {}
            }
            return context.sync();
          }
          throw syncErr;
        }).then(function () {
          return { success: true, action: "replaceSelection", isListPreserved: isList };
        });
      }).catch(function (err) {
        // Nếu load ban đầu hoặc sync gặp lỗi InvalidArgument do môi trường Word, ghi đè trực tiếp an toàn
        if (err && (err.code === "InvalidArgument" || /InvalidArgument/i.test(err.message || ""))) {
          var insertLocFallback = root.Word && root.Word.InsertLocation ? root.Word.InsertLocation.replace : "Replace";
          selection.insertText(newText, insertLocFallback);
          return context.sync().then(function () {
            return { success: true, action: "replaceSelection", isListPreserved: false };
          });
        }
        throw err;
      });
    });
  }

  function applyInsertAfterSelection(text, options) {
    if (!text || !String(text).trim()) {
      return Promise.reject(new Error("Nội dung chèn không được để trống."));
    }
    text = unescapeNewlines(text);
    var html = textToWordHtml(text);
    var run = assertWord(options);
    return run(function (context) {
      var selection = context.document.getSelection();
      var insertLoc = root.Word && root.Word.InsertLocation ? root.Word.InsertLocation.after : "After";
      
      if (typeof selection.insertHtml === "function") {
        try {
          selection.insertHtml(html, insertLoc);
        } catch (_) {
          selection.insertText(text, insertLoc);
        }
      } else {
        selection.insertText(text, insertLoc);
      }

      return context.sync().catch(function (syncErr) {
        if (syncErr && (syncErr.code === "InvalidArgument" || /InvalidArgument/i.test(syncErr.message || ""))) {
          selection.insertText(text, insertLoc);
          return context.sync();
        }
        throw syncErr;
      }).then(function () {
        return { success: true, action: "insertAfterSelection", htmlApplied: true };
      });
    });
  }

  var lastDocumentSnapshot = null;

  function applyReplaceDocument(newText, options) {
    if (!newText || !String(newText).trim()) {
      return Promise.reject(new Error("Nội dung thay thế không được để trống."));
    }
    newText = unescapeNewlines(newText);
    var html = textToWordHtml(newText);
    var run = assertWord(options);
    return run(function (context) {
      var body = context.document.body;
      try {
        body.load(["text"]);
      } catch (_) {}
      return context.sync().catch(function () { return null; }).then(function () {
        var oldText = "";
        try { oldText = body.text || ""; } catch (_) {}
        var snapshot = {
          action: "replaceDocument",
          timestamp: Date.now(),
          text: oldText,
          newTextSnippet: (newText || "").slice(0, 100)
        };
        lastDocumentSnapshot = snapshot;

        var insertLoc = root.Word && root.Word.InsertLocation ? root.Word.InsertLocation.replace : "Replace";
        if (typeof body.insertHtml === "function") {
          try {
            body.insertHtml(html, insertLoc);
          } catch (_) {
            body.insertText(newText, insertLoc);
          }
        } else {
          body.insertText(newText, insertLoc);
        }
        return context.sync().catch(function (syncErr) {
          if (syncErr && (syncErr.code === "InvalidArgument" || /InvalidArgument/i.test(syncErr.message || ""))) {
            body.insertText(newText, insertLoc);
            return context.sync();
          }
          throw syncErr;
        }).then(function () {
          if (body && body.paragraphs) {
            return lintAndFixWordDocument(options, { run: run }).then(function (lintRes) {
              return { success: true, action: "replaceDocument", htmlApplied: true, lint: lintRes, snapshot: snapshot };
            }).catch(function () {
              return { success: true, action: "replaceDocument", htmlApplied: true, snapshot: snapshot };
            });
          }
          return { success: true, action: "replaceDocument", htmlApplied: true, snapshot: snapshot };
        });
      });
    });
  }

  var PROCESS_PALETTE = [
    { header: "#1e40af", bg: "#f0f7ff", border: "#93c5fd" }, // Xanh dương hoàng gia
    { header: "#0369a1", bg: "#f0f9ff", border: "#7dd3fc" }, // Xanh biển
    { header: "#0f766e", bg: "#f0fdf4", border: "#86efac" }, // Xanh ngọc / Teal
    { header: "#d97706", bg: "#fffbeb", border: "#fde68a" }, // Hổ phách / Amber
    { header: "#c2410c", bg: "#fff7ed", border: "#fed7aa" }, // Cam đất
    { header: "#7c3aed", bg: "#faf5ff", border: "#d8b4fe" }, // Tím
    { header: "#be185d", bg: "#fdf2f8", border: "#fbcfe8" }  // Hồng đậm
  ];

  function escapeHtml(text) {
    if (text === null || text === undefined) return "";
    return String(text)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#039;");
  }

  function buildProcessDiagramHtml(data) {
    if (!data || typeof data !== "object") return "";
    if (data.html && isHtmlContent(data.html)) {
      return textToWordHtml(data.html);
    }

    var title = data.title ? String(data.title).trim() : "";
    var orientation = (data.orientation === "horizontal" || data.orientation === "swimlane") ? data.orientation : "vertical";
    var steps = Array.isArray(data.steps) ? data.steps : [];

    if (steps.length === 0) return "";

    var html = '<div style="font-family:\'Times New Roman\', serif; margin:12pt 0;">';

    if (title) {
      html += '<p style="text-align:center; font-size:13pt; font-weight:bold; color:#1e3a8a; text-transform:uppercase; margin-bottom:10pt; letter-spacing:0.5pt;">' +
        escapeHtml(title) +
        '</p>';
    }

    if (orientation === "swimlane") {
      var laneList = Array.isArray(data.lanes) && data.lanes.length > 0 ? data.lanes : [];
      if (laneList.length === 0) {
        var seenActors = {};
        for (var sIdx = 0; sIdx < steps.length; sIdx++) {
          var act = steps[sIdx].actor ? steps[sIdx].actor.trim() : "Nhân sự khác";
          if (!seenActors[act]) {
            seenActors[act] = true;
            laneList.push(act);
          }
        }
      }
      if (laneList.length >= 2 && laneList.length <= 5) {
        var colW = Math.floor(100 / laneList.length);
        html += '<table style="width:100%; border-collapse:collapse; margin:10pt auto; font-family:\'Times New Roman\', serif;" border="1">';
        
        // Dòng tiêu đề các Làn bơi (Swimlanes)
        html += '<tr style="background-color:#1e3a8a; color:#ffffff; font-weight:bold; text-align:center;">';
        for (var l = 0; l < laneList.length; l++) {
          var laneIcon = (l === 0) ? "🚗 " : (l === laneList.length - 1) ? "🔧 " : (l === laneList.length - 2) ? "👔 " : "👤 ";
          html += '<th style="width:' + colW + '%; padding:8pt 6pt; border:1.5pt solid #0f172a; font-size:11pt; color:#ffffff;">' +
            laneIcon + escapeHtml(laneList[l]) +
            '</th>';
        }
        html += '</tr>';

        // Từng bước đặt vào đúng ô của người phụ trách
        for (var stIdx = 0; stIdx < steps.length; stIdx++) {
          var st = steps[stIdx];
          var pal = PROCESS_PALETTE[stIdx % PROCESS_PALETTE.length];
          var stColor = st.badgeColor || pal.header;
          var stActor = st.actor ? st.actor.trim() : "";
          
          var targetLaneIdx = 0;
          for (var tl = 0; tl < laneList.length; tl++) {
            if (stActor && (stActor.toLowerCase().indexOf(laneList[tl].toLowerCase()) !== -1 || laneList[tl].toLowerCase().indexOf(stActor.toLowerCase()) !== -1)) {
              targetLaneIdx = tl;
              break;
            }
          }

          html += '<tr>';
          for (var c = 0; c < laneList.length; c++) {
            if (c === targetLaneIdx) {
              html += '<td style="background-color:' + pal.bg + '; border:2pt solid ' + stColor + '; padding:8pt 8pt; vertical-align:top;">';
              html += '<div style="background-color:' + stColor + '; color:#ffffff; padding:4pt 6pt; font-size:10.5pt; font-weight:bold; text-align:center; margin-bottom:4pt;">' +
                escapeHtml(st.step || ("BƯỚC " + (stIdx + 1))) + ': ' + escapeHtml(st.title || "") +
                '</div>';
              if (st.action) {
                html += '<div style="font-size:9.5pt; color:#1e293b; line-height:1.35; margin-bottom:3pt;">' + escapeHtml(st.action) + '</div>';
              }
              if (st.outcome) {
                html += '<div style="font-size:9.5pt; color:#0369a1; font-weight:bold;">📋 ' + escapeHtml(st.outcome) + '</div>';
              }
              if (stIdx < steps.length - 1) {
                html += '<div style="text-align:center; font-size:14pt; font-weight:bold; color:' + stColor + '; margin-top:4pt;">↓</div>';
              }
              html += '</td>';
            } else {
              html += '<td style="background-color:#ffffff; border:1pt dashed #cbd5e1; vertical-align:middle; text-align:center; color:#94a3b8; font-size:9pt;">' +
                ' ' +
                '</td>';
            }
          }
          html += '</tr>';
        }

        html += '</table>';
        html += '</div>';
        return html;
      }
    }

    if (orientation === "horizontal" && steps.length <= 4) {
      var n = steps.length;
      var arrowColWidth = 4;
      var totalArrowWidth = (n - 1) * arrowColWidth;
      var stepColWidth = Math.floor((100 - totalArrowWidth) / n);

      html += '<table style="width:100%; border-collapse:separate; border-spacing:0; margin:8pt auto;" border="0">';
      html += '<tr>';

      for (var hIdx = 0; hIdx < steps.length; hIdx++) {
        var hStep = steps[hIdx];
        var hPal = PROCESS_PALETTE[hIdx % PROCESS_PALETTE.length];
        var hColor = hStep.badgeColor || hPal.header;
        var hBg = hPal.bg;

        html += '<td style="width:' + stepColWidth + '%; vertical-align:top; border:1.5pt solid ' + hColor + '; padding:0; background-color:' + hBg + ';">';
        html += '<div style="background-color:' + hColor + '; color:#ffffff; padding:6pt 6pt; font-size:11pt; font-weight:bold; text-align:center;">' +
          escapeHtml(hStep.step || ("BƯỚC " + (hIdx + 1))) + '<br>' +
          '<span style="font-size:10pt; font-weight:normal;">' + escapeHtml(hStep.title || "") + '</span>' +
          '</div>';

        html += '<div style="padding:8pt 6pt; font-size:10pt; line-height:1.35; color:#1e293b;">';
        if (hStep.actor) {
          html += '<p style="margin:0 0 3pt 0;"><b>👤 Phụ trách:</b> ' + escapeHtml(hStep.actor) + '</p>';
        }
        if (hStep.action) {
          html += '<p style="margin:0 0 3pt 0;"><b>⚡ Hành động:</b> ' + escapeHtml(hStep.action) + '</p>';
        }
        if (hStep.outcome) {
          html += '<p style="margin:0;"><b>📋 Đầu ra:</b> ' + escapeHtml(hStep.outcome) + '</p>';
        }
        html += '</div></td>';

        if (hIdx < steps.length - 1) {
          html += '<td align="center" style="width:' + arrowColWidth + '%; vertical-align:middle; text-align:center; border:none; font-size:18pt; font-weight:bold; color:#2563eb; font-family:Arial, sans-serif;">➔</td>';
        }
      }

      html += '</tr></table>';
    } else {
      // Bố cục Thẻ quy trình 2 cột (Executive 2-Column Process Cards)
      // Cột trái: Cột mốc & Người thực hiện | Cột phải: Tiêu đề & Nội dung
      html += '<table style="width:88%; border-collapse:separate; border-spacing:0; margin:10pt auto; font-family:\'Times New Roman\', serif;" border="0">';

      for (var vIdx = 0; vIdx < steps.length; vIdx++) {
        var vStep = steps[vIdx];
        var vPal = PROCESS_PALETTE[vIdx % PROCESS_PALETTE.length];
        var vColor = vStep.badgeColor || vPal.header;
        var vBg = vPal.bg;
        var stepText = vStep.step || ("BƯỚC " + (vIdx + 1));
        var actorText = vStep.actor || "";

        html += '<tr>';

        // Cột trái (28%): Huy hiệu bước + Người thực hiện
        html += '<td style="width:28%; background-color:' + vColor + '; color:#ffffff; vertical-align:middle; text-align:center; padding:10pt 8pt; border:1.5pt solid ' + vColor + '; font-family:\'Times New Roman\', serif;">';
        html += '<div style="font-size:12pt; font-weight:bold; letter-spacing:0.5pt; text-transform:uppercase; color:#ffffff;">' + escapeHtml(stepText) + '</div>';
        if (actorText) {
          html += '<div style="margin:6pt auto; border-top:1pt solid rgba(255,255,255,0.4); width:75%;"></div>';
          html += '<div style="font-size:10pt; font-weight:bold; color:#fef08a;">👤 ' + escapeHtml(actorText) + '</div>';
        }
        html += '</td>';

        // Cột phải (72%): Tiêu đề bước + Nội dung công việc + Đầu ra
        html += '<td style="width:72%; background-color:' + vBg + '; color:#1e293b; padding:10pt 14pt; border:1.5pt solid ' + vColor + '; border-left:none; vertical-align:middle; font-family:\'Times New Roman\', serif;">';
        html += '<div style="font-size:11.5pt; font-weight:bold; color:' + vColor + '; text-transform:uppercase; margin-bottom:5pt;">📌 ' + escapeHtml(vStep.title || "") + '</div>';

        var bodyLines = [];
        if (vStep.action) {
          bodyLines.push('<div style="margin:2pt 0; font-size:10.5pt; line-height:1.45;"><b style="color:#0f172a;">⚡ Nội dung:</b> ' + escapeHtml(vStep.action) + '</div>');
        }
        if (vStep.outcome) {
          bodyLines.push('<div style="margin:2pt 0; font-size:10.5pt; line-height:1.45;"><b style="color:#0f172a;">📋 Đầu ra:</b> ' + escapeHtml(vStep.outcome) + '</div>');
        }
        if (bodyLines.length === 0) {
          bodyLines.push('<div style="font-size:10.5pt; color:#64748b;">Thực hiện nhiệm vụ theo quy định</div>');
        }
        html += bodyLines.join("");
        html += '</td>';

        html += '</tr>';

        // Mũi tên kết nối xuống bước tiếp theo: Dày, đậm, rõ ràng
        if (vIdx < steps.length - 1) {
          html += '<tr><td colspan="2" align="center" style="text-align:center; padding:6pt 0; border:none; line-height:1;">' +
            '<span style="font-size:22pt; font-weight:bold; color:' + vColor + '; font-family:\'Segoe UI\', Arial, sans-serif;">▼</span>' +
            '</td></tr>';
        }
      }

      html += '</table>';
    }

    html += '</div>';
    return html;
  }

  var SVG_ICONS = {
    car: '<path d="M 5 11 L 8 5 L 16 5 L 19 11 L 21 11 C 21.6 11 22 11.4 22 12 L 22 17 C 22 17.6 21.6 18 21 18 L 20 18 C 20 19.1 19.1 20 18 20 C 16.9 20 16 19.1 16 18 L 8 18 C 8 19.1 7.1 20 6 20 C 4.9 20 4 19.1 4 18 L 3 18 C 2.4 18 2 17.6 2 17 L 2 12 C 2 11.4 2.4 11 3 11 Z M 6.5 16 C 7.3 16 8 15.3 8 14.5 C 8 13.7 7.3 13 6.5 13 C 5.7 13 5 13.7 5 14.5 C 5 15.3 5.7 16 6.5 16 Z M 17.5 16 C 18.3 16 19 15.3 19 14.5 C 19 13.7 18.3 13 17.5 13 C 16.7 13 16 13.7 16 14.5 C 16 15.3 16.7 16 17.5 16 Z M 8.5 7 L 6.5 11 L 17.5 11 L 15.5 7 Z" />',
    doc: '<path d="M 6 2 C 4.9 2 4 2.9 4 4 L 4 20 C 4 21.1 4.9 22 6 22 L 18 22 C 19.1 22 20 21.1 20 20 L 20 8 L 14 2 Z M 13 3.5 L 18.5 9 L 13 9 Z M 7 12 L 17 12 L 17 14 L 7 14 Z M 7 16 L 15 16 L 15 18 L 7 18 Z" />',
    executive: '<path d="M 12 2 C 14.2 2 16 3.8 16 6 C 16 8.2 14.2 10 12 10 C 9.8 10 8 8.2 8 6 C 8 3.8 9.8 2 12 2 Z M 12 12 C 15.3 12 20 13.7 20 17 L 20 20 L 4 20 L 4 17 C 4 13.7 8.7 12 12 12 Z M 11 13 L 13 13 L 13.5 17 L 12 18.5 L 10.5 17 Z" />',
    search: '<path d="M 15.5 14 L 14.7 14 L 14.4 13.7 C 15.4 12.6 16 11.1 16 9.5 C 16 5.9 13.1 3 9.5 3 C 5.9 3 3 5.9 3 9.5 C 3 13.1 5.9 16 9.5 16 C 11.1 16 12.6 15.4 13.7 14.4 L 14 14.7 L 14 15.5 L 19 20.5 L 20.5 19 L 15.5 14 Z M 9.5 14 C 7 14 5 12 5 9.5 C 5 7 7 5 9.5 5 C 12 5 14 7 14 9.5 C 14 12 12 14 9.5 14 Z" />',
    wrench: '<path d="M 22.7 19.3 L 15.4 12 C 16.1 10.6 15.9 8.8 14.7 7.6 C 13.3 6.2 11.2 5.9 9.5 6.7 L 12.3 9.5 L 10.5 11.3 L 7.7 8.5 C 6.9 10.2 7.2 12.3 8.6 13.7 C 9.8 14.9 11.6 15.1 13 14.4 L 20.3 21.7 C 20.7 22.1 21.3 22.1 21.7 21.7 L 22.7 20.7 C 23.1 20.3 23.1 19.7 22.7 19.3 Z" />',
    check: '<path d="M 19 3 L 14.8 3 C 14.4 1.8 13.3 1 12 1 C 10.7 1 9.6 1.8 9.2 3 L 5 3 C 3.9 3 3 3.9 3 5 L 3 19 C 3 20.1 3.9 21 5 21 L 19 21 C 20.1 21 21 20.1 21 19 L 21 5 C 21 3.9 20.1 3 19 3 Z M 12 3 C 12.6 3 13 3.4 13 4 C 13 4.6 12.6 5 12 5 C 11.4 5 11 4.6 11 4 C 11 3.4 11.4 3 12 3 Z M 10 17 L 6 13 L 7.4 11.6 L 10 14.2 L 16.6 7.6 L 18 9 Z" />',
    money: '<path d="M 19 3 L 5 3 C 3.9 3 3 3.9 3 5 L 3 19 C 3 20.1 3.9 21 5 21 L 19 21 C 20.1 21 21 20.1 21 19 L 21 5 C 21 3.9 20.1 3 19 3 Z M 12 6 C 13.7 6 15 7.3 15 9 L 13 9 C 13 8.4 12.6 8 12 8 C 11.4 8 11 8.4 11 9 C 11 11 15 10.5 15 13 C 15 14.7 13.7 16 12 16 C 10.3 16 9 14.7 9 13 L 11 13 C 11 13.6 11.4 14 12 14 C 12.6 14 13 13.6 13 13 C 13 11 9 11.5 9 9 C 9 7.3 10.3 6 12 6 Z M 12 4 L 12 6 Z M 12 16 L 12 18 Z" />',
    steering: '<path d="M 12 2 C 6.5 2 2 6.5 2 12 C 2 17.5 6.5 22 12 22 C 17.5 22 22 17.5 22 12 C 22 6.5 17.5 2 12 2 Z M 12 4 C 16 4 19.3 7 19.9 10.9 L 15.8 11.6 C 15.3 10.1 13.8 9 12 9 C 10.2 9 8.7 10.1 8.2 11.6 L 4.1 10.9 C 4.7 7 8 4 12 4 Z M 4.1 13.1 L 8.2 12.4 C 8.6 13.5 9.5 14.4 10.7 14.8 L 9.3 18.7 C 6.5 17.7 4.5 15.6 4.1 13.1 Z M 14.7 18.7 L 13.3 14.8 C 14.5 14.4 15.4 13.5 15.8 12.4 L 19.9 13.1 C 19.5 15.6 17.5 17.7 14.7 18.7 Z" />',
    user: '<path d="M 12 2 C 14.2 2 16 3.8 16 6 C 16 8.2 14.2 10 12 10 C 9.8 10 8 8.2 8 6 C 8 3.8 9.8 2 12 2 Z M 12 12 C 15.3 12 20 13.7 20 17 L 20 20 L 4 20 L 4 17 C 4 13.7 8.7 12 12 12 Z" />',
    warning: '<path d="M 14 2 L 6 2 C 4.9 2 4 2.9 4 4 L 4 20 C 4 21.1 4.9 22 6 22 L 18 22 C 19.1 22 20 21.1 20 20 L 20 8 Z M 13 3.5 L 18.5 9 L 13 9 Z M 14.5 16.5 L 13 18 L 10.5 15.5 L 8 18 L 6.5 16.5 L 9 14 L 6.5 11.5 L 8 10 L 10.5 12.5 L 13 10 L 14.5 11.5 L 12 14 Z" />',
    sync: '<path d="M 12 4 C 16.4 4 20 7.6 20 12 C 20 16.4 16.4 20 12 20 C 8.2 20 5 17.3 4.2 13.8 L 6.3 13.3 C 6.9 16 9.2 18 12 18 C 15.3 18 18 15.3 18 12 C 18 8.7 15.3 6 12 6 C 10.3 6 8.8 6.7 7.7 7.8 L 10 10 L 4 10 L 4 4 L 6.3 6.3 C 7.8 4.9 9.8 4 12 4 Z" />'
  };

  function renderIconSvg(name, x, y, size, fill) {
    var iconContent = SVG_ICONS[name] || SVG_ICONS.doc;
    return '<g transform="translate(' + x + ',' + y + ') scale(' + (size / 24) + ')" fill="' + (fill || "#0284c7") + '">' + iconContent + '</g>';
  }

  function splitTextLines(text, maxCharsPerLine) {
    if (!text) return [];
    var clean = String(text).trim();
    var limit = maxCharsPerLine || 26;
    if (clean.length <= limit) return [clean];

    var words = clean.split(/\s+/);
    var lines = [];
    var cur = "";
    for (var w = 0; w < words.length; w++) {
      var word = words[w];
      if (!cur) {
        cur = word;
      } else if ((cur + " " + word).length <= limit) {
        cur += " " + word;
      } else {
        lines.push(cur);
        cur = "";
        if (lines.length === 1) {
          var rest = words.slice(w).join(" ");
          lines.push(rest);
          break;
        }
        cur = word;
      }
    }
    if (cur && lines.length < 2) lines.push(cur);
    return lines;
  }

  function escapeXml(text) {
    if (text === null || text === undefined) return "";
    return String(text)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function buildSwimlaneInfographicSvg(diagramData) {
    if (!diagramData || typeof diagramData !== "object") return "";

    var title = diagramData.title ? String(diagramData.title).trim() : "SƠ ĐỒ QUY TRÌNH PHÂN VAI";

    // Xử lý làn bơi (Lanes)
    var rawLanes = Array.isArray(diagramData.lanes) ? diagramData.lanes : [];
    var lanes = [];
    if (rawLanes.length > 0) {
      for (var li = 0; li < rawLanes.length; li++) {
        var rl = rawLanes[li];
        if (typeof rl === "string") {
          var sub = "";
          var ic = (li === 0) ? "steering" : (li === rawLanes.length - 1) ? "executive" : "user";
          var lLow = rl.toLowerCase();
          if (lLow.indexOf("lái xe") !== -1 || lLow.indexOf("sử") !== -1) {
            sub = "Phát hiện - Báo cáo";
            ic = "steering";
          } else if (lLow.indexOf("thắng") !== -1 || lLow.indexOf("xử lý") !== -1 || lLow.indexOf("triển khai") !== -1) {
            sub = "Tiếp nhận - Xử lý - Triển khai";
            ic = "user";
          } else if (lLow.indexOf("giám đốc") !== -1 || lLow.indexOf("tgđ") !== -1 || lLow.indexOf("lãnh đạo") !== -1) {
            sub = "Phê duyệt";
            ic = "executive";
          }
          lanes.push({ name: rl, sub: sub, icon: ic });
        } else if (rl && typeof rl === "object") {
          lanes.push({
            name: rl.name || rl.title || ("Vai trò " + (li + 1)),
            sub: rl.sub || rl.subtitle || "",
            icon: rl.icon || (li === 0 ? "steering" : li === 1 ? "user" : "executive")
          });
        }
      }
    } else {
      lanes = [
        { name: "Lái xe / Anh Sử", sub: "Phát hiện - Báo cáo", icon: "steering" },
        { name: "Anh Thắng", sub: "Tiếp nhận - Xử lý - Triển khai", icon: "user" },
        { name: "Tổng Giám đốc (TGĐ)", sub: "Phê duyệt", icon: "executive" }
      ];
    }

    var rawSteps = Array.isArray(diagramData.steps) ? diagramData.steps : [];

    function getStepData(idx, defaultTitle, defaultActor, defaultAction, defaultOutcome, defaultIcon) {
      var s = (rawSteps && rawSteps[idx]) ? rawSteps[idx] : null;
      return {
        step: (s && s.step) ? String(s.step).replace(/^BƯỚC\s*/i, "") : String(idx + 1),
        title: (s && s.title) ? String(s.title) : defaultTitle,
        actor: (s && s.actor) ? String(s.actor) : defaultActor,
        action: (s && s.action) ? String(s.action) : defaultAction,
        outcome: (s && s.outcome) ? String(s.outcome) : defaultOutcome,
        icon: (s && s.icon) ? String(s.icon) : defaultIcon
      };
    }

    var s1 = getStepData(0, "Tiếp nhận & báo cáo hỏng hóc", "Lái xe / Anh Sử", "Phát hiện sự cố, kiểm tra hiện trạng và báo cho Anh Thắng.", "", "car");
    var s2 = getStepData(1, "Lập đề xuất chủ trương sửa chữa", "Anh Thắng", "Tiếp nhận thông tin, lập tờ trình xin sửa chữa trình TGĐ.", "", "doc");
    var s3 = getStepData(2, "TGĐ phê duyệt chủ trương?", "Tổng Giám đốc (TGĐ)", "", "Dừng / bổ sung hồ sơ", "executive");
    var s4 = getStepData(3, "Tìm đơn vị & lấy báo giá", "Anh Thắng", "Liên hệ gara/nhà cung cấp, khảo sát và thu thập 2–3 báo giá.", "", "search");
    var s5 = getStepData(4, "TGĐ duyệt báo giá / chọn đơn vị?", "TGĐ", "", "Khảo sát lại / bổ sung báo giá", "executive");
    var s6 = getStepData(5, "Tiến hành sửa chữa / mua vật tư", "Anh Thắng", "Mang xe đến gara đã duyệt hoặc mua vật tư, thiết bị thay thế.", "", "wrench");
    var s7 = getStepData(6, "Nghiệm thu hoàn thành sửa chữa", "Anh Sử / Anh Thắng", "Kiểm tra vận hành, xác nhận hoàn thành, lập biên bản nghiệm thu.", "", "check");
    var s8 = getStepData(7, "Lập hồ sơ thanh quyết toán", "Anh Thắng", "Tập hợp hồ sơ, trình duyệt và thanh toán cho đơn vị sửa chữa.", "", "money");

    var width = 1100;
    var height = 830;
    var laneWidth = 340;
    var laneStartX = [20, 370, 720];

    var svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + width + ' ' + height + '" width="100%" height="100%" style="font-family:\'Segoe UI\', -apple-system, BlinkMacSystemFont, Roboto, Arial, sans-serif; background-color:#ffffff; border-radius:8px;">\n';
    
    svg += '  <defs>\n';
    svg += '    <marker id="arr-blue" markerWidth="8" markerHeight="8" refX="6" refY="4" orient="auto"><path d="M 1 1 L 7 4 L 1 7 Z" fill="#0284c7" /></marker>\n';
    svg += '    <marker id="arr-green" markerWidth="8" markerHeight="8" refX="6" refY="4" orient="auto"><path d="M 1 1 L 7 4 L 1 7 Z" fill="#16a34a" /></marker>\n';
    svg += '    <marker id="arr-red" markerWidth="8" markerHeight="8" refX="6" refY="4" orient="auto"><path d="M 1 1 L 7 4 L 1 7 Z" fill="#dc2626" /></marker>\n';
    svg += '    <filter id="shadow" x="-3%" y="-3%" width="106%" height="106%"><feDropShadow dx="0" dy="2" stdDeviation="3" flood-color="#0f172a" flood-opacity="0.06"/></filter>\n';
    svg += '  </defs>\n';

    svg += '  <rect width="' + width + '" height="' + height + '" fill="#ffffff" rx="8" />\n';

    // Header Title
    svg += '  <g transform="translate(0, 0)">\n';
    svg += '    <circle cx="46" cy="38" r="18" fill="#e0f2fe" />\n';
    svg += '    ' + renderIconSvg("car", 34, 26, 24, "#0284c7") + '\n';
    svg += '    <text x="76" y="44" font-size="20" font-weight="800" fill="#0369a1" letter-spacing="0.5">' + escapeXml(title.toUpperCase()) + '</text>\n';
    svg += '  </g>\n';

    // Headers cho 3 làn bơi
    var headerColors = ["#0284c7", "#0284c7", "#0369a1"];
    for (var i = 0; i < 3; i++) {
      var lx = laneStartX[i];
      var lObj = lanes[i] || { name: "Vai trò " + (i + 1), sub: "", icon: "user" };
      var lBg = headerColors[i] || "#0284c7";
      svg += '  <g transform="translate(' + lx + ', 68)">\n';
      svg += '    <rect width="' + laneWidth + '" height="52" rx="6" fill="' + lBg + '" />\n';
      svg += '    <circle cx="30" cy="26" r="16" fill="rgba(255,255,255,0.2)" />\n';
      svg += '    ' + renderIconSvg(lObj.icon || "user", 18, 14, 24, "#ffffff") + '\n';
      svg += '    <text x="56" y="24" fill="#ffffff" font-size="14.5" font-weight="700">' + escapeXml(lObj.name) + '</text>\n';
      if (lObj.sub) {
        svg += '    <text x="56" y="42" fill="#e0f2fe" font-size="11.5" font-weight="400">' + escapeXml(lObj.sub) + '</text>\n';
      }
      svg += '  </g>\n';
    }

    // Phân cách cột dọc
    svg += '  <line x1="360" y1="120" x2="360" y2="' + (height - 20) + '" stroke="#e2e8f0" stroke-width="1.5" stroke-dasharray="6,5" />\n';
    svg += '  <line x1="710" y1="120" x2="710" y2="' + (height - 20) + '" stroke="#e2e8f0" stroke-width="1.5" stroke-dasharray="6,5" />\n';

    // Nút Bắt đầu
    svg += '  <g transform="translate(70, 130)">\n';
    svg += '    <rect width="130" height="26" rx="13" fill="#0284c7" />\n';
    svg += '    <text x="65" y="17.5" fill="#ffffff" font-size="12" font-weight="700" text-anchor="middle">Bắt đầu</text>\n';
    svg += '  </g>\n';
    svg += '  <path d="M 135 156 L 135 174" stroke="#0284c7" stroke-width="2.5" marker-end="url(#arr-blue)" />\n';

    // BƯỚC 1 (Làn 1)
    var s1TitleLines = splitTextLines(s1.title, 20);
    var s1ActionLines = splitTextLines(s1.action, 34);
    svg += '  <g transform="translate(40, 175)" filter="url(#shadow)">\n';
    svg += '    <rect width="255" height="92" rx="8" fill="#ffffff" stroke="#0284c7" stroke-width="1.5" />\n';
    svg += '    <circle cx="0" cy="22" r="15" fill="#0284c7" />\n';
    svg += '    <text x="0" y="27" fill="#ffffff" font-size="13" font-weight="800" text-anchor="middle">' + escapeXml(s1.step) + '</text>\n';
    svg += '    <circle cx="34" cy="38" r="18" fill="#f0f9ff" />\n';
    svg += '    ' + renderIconSvg(s1.icon || "car", 22, 26, 24, "#0284c7") + '\n';
    svg += '    <text x="60" y="26" font-size="12.5" font-weight="700" fill="#0369a1">' + escapeXml(s1TitleLines[0] || s1.title) + '</text>\n';
    if (s1TitleLines[1]) {
      svg += '    <text x="60" y="42" font-size="12.5" font-weight="700" fill="#0369a1">' + escapeXml(s1TitleLines[1]) + '</text>\n';
    }
    svg += '    <rect x="60" y="48" width="105" height="17" rx="8.5" fill="#e0f2fe" />\n';
    svg += '    <text x="112" y="60.5" fill="#0284c7" font-size="10" font-weight="600" text-anchor="middle">' + escapeXml(s1.actor) + '</text>\n';
    if (s1ActionLines[0]) {
      svg += '    <text x="12" y="77" font-size="10.5" fill="#475569">' + escapeXml(s1ActionLines[0]) + '</text>\n';
    }
    if (s1ActionLines[1]) {
      svg += '    <text x="12" y="89" font-size="10.5" fill="#475569">' + escapeXml(s1ActionLines[1]) + '</text>\n';
    }
    svg += '  </g>\n';

    // Mũi tên Bước 1 -> Bước 2
    svg += '  <path d="M 295 221 L 382 221" stroke="#0284c7" stroke-width="2.5" marker-end="url(#arr-blue)" />\n';

    // BƯỚC 2 (Làn 2)
    var s2TitleLines = splitTextLines(s2.title, 20);
    var s2ActionLines = splitTextLines(s2.action, 34);
    svg += '  <g transform="translate(390, 175)" filter="url(#shadow)">\n';
    svg += '    <rect width="255" height="92" rx="8" fill="#ffffff" stroke="#0284c7" stroke-width="1.5" />\n';
    svg += '    <circle cx="0" cy="22" r="15" fill="#0284c7" />\n';
    svg += '    <text x="0" y="27" fill="#ffffff" font-size="13" font-weight="800" text-anchor="middle">' + escapeXml(s2.step) + '</text>\n';
    svg += '    <circle cx="34" cy="38" r="18" fill="#f0f9ff" />\n';
    svg += '    ' + renderIconSvg(s2.icon || "doc", 22, 26, 24, "#0284c7") + '\n';
    svg += '    <text x="60" y="26" font-size="12.5" font-weight="700" fill="#0369a1">' + escapeXml(s2TitleLines[0] || s2.title) + '</text>\n';
    if (s2TitleLines[1]) {
      svg += '    <text x="60" y="42" font-size="12.5" font-weight="700" fill="#0369a1">' + escapeXml(s2TitleLines[1]) + '</text>\n';
    }
    svg += '    <rect x="60" y="48" width="85" height="17" rx="8.5" fill="#e0f2fe" />\n';
    svg += '    <text x="102" y="60.5" fill="#0284c7" font-size="10" font-weight="600" text-anchor="middle">' + escapeXml(s2.actor) + '</text>\n';
    if (s2ActionLines[0]) {
      svg += '    <text x="12" y="77" font-size="10.5" fill="#475569">' + escapeXml(s2ActionLines[0]) + '</text>\n';
    }
    if (s2ActionLines[1]) {
      svg += '    <text x="12" y="89" font-size="10.5" fill="#475569">' + escapeXml(s2ActionLines[1]) + '</text>\n';
    }
    svg += '  </g>\n';

    // Mũi tên Bước 2 -> Bước 3
    svg += '  <path d="M 645 221 L 730 221" stroke="#0284c7" stroke-width="2.5" marker-end="url(#arr-blue)" />\n';

    // BƯỚC 3: HÌNH THOI QUYẾT ĐỊNH (Làn 3)
    var s3TitleLines = splitTextLines(s3.title, 16);
    svg += '  <g transform="translate(805, 221)" filter="url(#shadow)">\n';
    svg += '    <polygon points="-75,0 0,-45 75,0 0,45" fill="#ffffff" stroke="#0284c7" stroke-width="2" />\n';
    svg += '    <circle cx="-68" cy="-28" r="14" fill="#0284c7" />\n';
    svg += '    <text x="-68" y="-23.5" fill="#ffffff" font-size="12.5" font-weight="800" text-anchor="middle">' + escapeXml(s3.step) + '</text>\n';
    svg += '    ' + renderIconSvg("executive", -10, -36, 20, "#0284c7") + '\n';
    svg += '    <text x="0" y="-8" font-size="11.5" font-weight="700" fill="#0369a1" text-anchor="middle">' + escapeXml(s3TitleLines[0] || "TGĐ phê duyệt") + '</text>\n';
    svg += '    <text x="0" y="6" font-size="11.5" font-weight="700" fill="#0369a1" text-anchor="middle">' + escapeXml(s3TitleLines[1] || "chủ trương?") + '</text>\n';
    svg += '    <rect x="-55" y="14" width="110" height="15" rx="7.5" fill="#e0f2fe" />\n';
    svg += '    <text x="0" y="25" fill="#0284c7" font-size="9" font-weight="600" text-anchor="middle">' + escapeXml(s3.actor) + '</text>\n';
    svg += '  </g>\n';

    // Nhánh 3: "Không" -> Hộp cảnh báo đỏ -> Hồi quy Bước 2
    svg += '  <text x="898" y="213" fill="#dc2626" font-size="12.5" font-weight="700">Không</text>\n';
    svg += '  <path d="M 880 221 L 928 221" stroke="#dc2626" stroke-width="2" marker-end="url(#arr-red)" />\n';
    
    var s3OutcomeLines = splitTextLines(s3.outcome || "Dừng / bổ sung hồ sơ", 14);
    svg += '  <g transform="translate(935, 185)" filter="url(#shadow)">\n';
    svg += '    <rect width="145" height="72" rx="8" fill="#ffffff" stroke="#dc2626" stroke-width="2" />\n';
    svg += '    ' + renderIconSvg("warning", 10, 24, 24, "#dc2626") + '\n';
    svg += '    <text x="40" y="32" font-size="11.5" font-weight="700" fill="#dc2626">' + escapeXml(s3OutcomeLines[0] || "Dừng / bổ sung") + '</text>\n';
    svg += '    <text x="40" y="48" font-size="11.5" font-weight="700" fill="#dc2626">' + escapeXml(s3OutcomeLines[1] || "hồ sơ") + '</text>\n';
    svg += '  </g>\n';

    svg += '  <path d="M 1007 257 L 1007 296 L 517 296 L 517 274" fill="none" stroke="#dc2626" stroke-width="2" marker-end="url(#arr-red)" />\n';
    svg += '  <text x="730" y="291" fill="#dc2626" font-size="11.5" font-weight="700" text-anchor="middle">Quay lại bước 2</text>\n';

    // Nhánh 3: "Có" -> Đường xanh vuông góc xuống Bước 4
    svg += '  <text x="817" y="280" fill="#16a34a" font-size="12.5" font-weight="700">Có</text>\n';
    svg += '  <path d="M 805 266 L 805 322 L 530 322 L 530 348" fill="none" stroke="#16a34a" stroke-width="2.5" marker-end="url(#arr-green)" />\n';

    // BƯỚC 4 (Làn 2)
    var s4TitleLines = splitTextLines(s4.title, 26);
    var s4ActionLines = splitTextLines(s4.action, 34);
    svg += '  <g transform="translate(390, 355)" filter="url(#shadow)">\n';
    svg += '    <rect width="255" height="88" rx="8" fill="#ffffff" stroke="#0284c7" stroke-width="1.5" />\n';
    svg += '    <circle cx="0" cy="22" r="15" fill="#0284c7" />\n';
    svg += '    <text x="0" y="27" fill="#ffffff" font-size="13" font-weight="800" text-anchor="middle">' + escapeXml(s4.step) + '</text>\n';
    svg += '    <circle cx="34" cy="38" r="18" fill="#f0f9ff" />\n';
    svg += '    ' + renderIconSvg(s4.icon || "search", 22, 26, 24, "#0284c7") + '\n';
    if (s4TitleLines.length > 1) {
      svg += '    <text x="60" y="22" font-size="12" font-weight="700" fill="#0369a1">' + escapeXml(s4TitleLines[0]) + '</text>\n';
      svg += '    <text x="60" y="36" font-size="12" font-weight="700" fill="#0369a1">' + escapeXml(s4TitleLines[1]) + '</text>\n';
      svg += '    <rect x="60" y="42" width="85" height="16" rx="8" fill="#e0f2fe" />\n';
      svg += '    <text x="102" y="53.5" fill="#0284c7" font-size="9.5" font-weight="600" text-anchor="middle">' + escapeXml(s4.actor) + '</text>\n';
    } else {
      svg += '    <text x="60" y="25" font-size="12.5" font-weight="700" fill="#0369a1">' + escapeXml(s4.title) + '</text>\n';
      svg += '    <rect x="60" y="32" width="85" height="16" rx="8" fill="#e0f2fe" />\n';
      svg += '    <text x="102" y="43.5" fill="#0284c7" font-size="9.5" font-weight="600" text-anchor="middle">' + escapeXml(s4.actor) + '</text>\n';
    }
    if (s4ActionLines[0]) {
      svg += '    <text x="12" y="66" font-size="10.5" fill="#475569">' + escapeXml(s4ActionLines[0]) + '</text>\n';
    }
    if (s4ActionLines[1]) {
      svg += '    <text x="12" y="79" font-size="10.5" fill="#475569">' + escapeXml(s4ActionLines[1]) + '</text>\n';
    }
    svg += '  </g>\n';

    // Mũi tên Bước 4 -> Bước 5
    svg += '  <path d="M 645 399 L 730 399" stroke="#0284c7" stroke-width="2.5" marker-end="url(#arr-blue)" />\n';

    // BƯỚC 5: HÌNH THOI QUYẾT ĐỊNH (Làn 3)
    var s5TitleLines = splitTextLines(s5.title, 18);
    svg += '  <g transform="translate(805, 399)" filter="url(#shadow)">\n';
    svg += '    <polygon points="-75,0 0,-45 75,0 0,45" fill="#ffffff" stroke="#0284c7" stroke-width="2" />\n';
    svg += '    <circle cx="-68" cy="-28" r="14" fill="#0284c7" />\n';
    svg += '    <text x="-68" y="-23.5" fill="#ffffff" font-size="12.5" font-weight="800" text-anchor="middle">' + escapeXml(s5.step) + '</text>\n';
    svg += '    ' + renderIconSvg("executive", -10, -36, 20, "#0284c7") + '\n';
    svg += '    <text x="0" y="-8" font-size="11" font-weight="700" fill="#0369a1" text-anchor="middle">' + escapeXml(s5TitleLines[0] || "TGĐ duyệt báo giá /") + '</text>\n';
    svg += '    <text x="0" y="6" font-size="11" font-weight="700" fill="#0369a1" text-anchor="middle">' + escapeXml(s5TitleLines[1] || "chọn đơn vị?") + '</text>\n';
    svg += '    <rect x="-40" y="14" width="80" height="15" rx="7.5" fill="#e0f2fe" />\n';
    svg += '    <text x="0" y="25" fill="#0284c7" font-size="9" font-weight="600" text-anchor="middle">' + escapeXml(s5.actor) + '</text>\n';
    svg += '  </g>\n';

    // Nhánh 5: "Không" -> Hộp cảnh báo đỏ -> Hồi quy Bước 4
    svg += '  <text x="898" y="391" fill="#dc2626" font-size="12.5" font-weight="700">Không</text>\n';
    svg += '  <path d="M 880 399 L 928 399" stroke="#dc2626" stroke-width="2" marker-end="url(#arr-red)" />\n';
    
    var s5OutcomeLines = splitTextLines(s5.outcome || "Khảo sát lại / bổ sung báo giá", 16);
    svg += '  <g transform="translate(935, 363)" filter="url(#shadow)">\n';
    svg += '    <rect width="145" height="72" rx="8" fill="#ffffff" stroke="#dc2626" stroke-width="2" />\n';
    svg += '    ' + renderIconSvg("sync", 10, 24, 24, "#dc2626") + '\n';
    svg += '    <text x="40" y="32" font-size="11.5" font-weight="700" fill="#dc2626">' + escapeXml(s5OutcomeLines[0] || "Khảo sát lại /") + '</text>\n';
    svg += '    <text x="40" y="48" font-size="11.5" font-weight="700" fill="#dc2626">' + escapeXml(s5OutcomeLines[1] || "bổ sung báo giá") + '</text>\n';
    svg += '  </g>\n';

    svg += '  <path d="M 1007 435 L 1007 475 L 545 475 L 545 450" fill="none" stroke="#dc2626" stroke-width="2" marker-end="url(#arr-red)" />\n';
    svg += '  <text x="815" y="470" fill="#dc2626" font-size="11.5" font-weight="700" text-anchor="middle">Quay lại bước 4</text>\n';

    // Nhánh 5: "Có" -> Đường xanh vuông góc vào Bước 6
    svg += '  <text x="817" y="458" fill="#16a34a" font-size="12.5" font-weight="700">Có</text>\n';
    svg += '  <path d="M 805 444 L 805 528 L 652 528" fill="none" stroke="#16a34a" stroke-width="2.5" marker-end="url(#arr-green)" />\n';

    // BƯỚC 6 (Làn 2)
    var s6ActionLines = splitTextLines(s6.action, 34);
    svg += '  <g transform="translate(390, 492)" filter="url(#shadow)">\n';
    svg += '    <rect width="255" height="74" rx="8" fill="#ffffff" stroke="#0284c7" stroke-width="1.5" />\n';
    svg += '    <circle cx="0" cy="20" r="15" fill="#0284c7" />\n';
    svg += '    <text x="0" y="25" fill="#ffffff" font-size="13" font-weight="800" text-anchor="middle">' + escapeXml(s6.step) + '</text>\n';
    svg += '    <circle cx="34" cy="34" r="16" fill="#f0f9ff" />\n';
    svg += '    ' + renderIconSvg(s6.icon || "wrench", 24, 24, 20, "#0284c7") + '\n';
    svg += '    <text x="58" y="24" font-size="12" font-weight="700" fill="#0369a1">' + escapeXml(s6.title) + '</text>\n';
    svg += '    <rect x="58" y="30" width="80" height="15" rx="7.5" fill="#e0f2fe" />\n';
    svg += '    <text x="98" y="41" fill="#0284c7" font-size="9.5" font-weight="600" text-anchor="middle">' + escapeXml(s6.actor) + '</text>\n';
    if (s6ActionLines[0]) {
      svg += '    <text x="12" y="58" font-size="10.5" fill="#475569">' + escapeXml(s6ActionLines[0]) + '</text>\n';
    }
    if (s6ActionLines[1]) {
      svg += '    <text x="12" y="69" font-size="10.5" fill="#475569">' + escapeXml(s6ActionLines[1]) + '</text>\n';
    }
    svg += '  </g>\n';

    // Mũi tên Bước 6 -> Bước 7 (Thẳng đứng)
    svg += '  <path d="M 517 566 L 517 588" stroke="#0284c7" stroke-width="2.5" marker-end="url(#arr-blue)" />\n';

    // BƯỚC 7 (Làn 2)
    var s7ActionLines = splitTextLines(s7.action, 34);
    svg += '  <g transform="translate(390, 594)" filter="url(#shadow)">\n';
    svg += '    <rect width="255" height="74" rx="8" fill="#ffffff" stroke="#0284c7" stroke-width="1.5" />\n';
    svg += '    <circle cx="0" cy="20" r="15" fill="#0284c7" />\n';
    svg += '    <text x="0" y="25" fill="#ffffff" font-size="13" font-weight="800" text-anchor="middle">' + escapeXml(s7.step) + '</text>\n';
    svg += '    <circle cx="34" cy="34" r="16" fill="#f0f9ff" />\n';
    svg += '    ' + renderIconSvg(s7.icon || "check", 24, 24, 20, "#0284c7") + '\n';
    svg += '    <text x="58" y="24" font-size="12" font-weight="700" fill="#0369a1">' + escapeXml(s7.title) + '</text>\n';
    svg += '    <rect x="58" y="30" width="115" height="15" rx="7.5" fill="#e0f2fe" />\n';
    svg += '    <text x="115" y="41" fill="#0284c7" font-size="9.5" font-weight="600" text-anchor="middle">' + escapeXml(s7.actor) + '</text>\n';
    if (s7ActionLines[0]) {
      svg += '    <text x="12" y="58" font-size="10.5" fill="#475569">' + escapeXml(s7ActionLines[0]) + '</text>\n';
    }
    if (s7ActionLines[1]) {
      svg += '    <text x="12" y="69" font-size="10.5" fill="#475569">' + escapeXml(s7ActionLines[1]) + '</text>\n';
    }
    svg += '  </g>\n';

    // Mũi tên Bước 7 -> Bước 8 (Thẳng đứng)
    svg += '  <path d="M 517 668 L 517 690" stroke="#0284c7" stroke-width="2.5" marker-end="url(#arr-blue)" />\n';

    // BƯỚC 8 (Làn 2)
    var s8ActionLines = splitTextLines(s8.action, 34);
    svg += '  <g transform="translate(390, 696)" filter="url(#shadow)">\n';
    svg += '    <rect width="255" height="74" rx="8" fill="#ffffff" stroke="#0284c7" stroke-width="1.5" />\n';
    svg += '    <circle cx="0" cy="20" r="15" fill="#0284c7" />\n';
    svg += '    <text x="0" y="25" fill="#ffffff" font-size="13" font-weight="800" text-anchor="middle">' + escapeXml(s8.step) + '</text>\n';
    svg += '    <circle cx="34" cy="34" r="16" fill="#f0f9ff" />\n';
    svg += '    ' + renderIconSvg(s8.icon || "money", 24, 24, 20, "#0284c7") + '\n';
    svg += '    <text x="58" y="24" font-size="12" font-weight="700" fill="#0369a1">' + escapeXml(s8.title) + '</text>\n';
    svg += '    <rect x="58" y="30" width="80" height="15" rx="7.5" fill="#e0f2fe" />\n';
    svg += '    <text x="98" y="41" fill="#0284c7" font-size="9.5" font-weight="600" text-anchor="middle">' + escapeXml(s8.actor) + '</text>\n';
    if (s8ActionLines[0]) {
      svg += '    <text x="12" y="58" font-size="10.5" fill="#475569">' + escapeXml(s8ActionLines[0]) + '</text>\n';
    }
    if (s8ActionLines[1]) {
      svg += '    <text x="12" y="69" font-size="10.5" fill="#475569">' + escapeXml(s8ActionLines[1]) + '</text>\n';
    }
    svg += '  </g>\n';

    // Mũi tên Bước 8 -> "Hoàn tất quy trình"
    svg += '  <path d="M 645 733 L 788 733" stroke="#0284c7" stroke-width="2.5" marker-end="url(#arr-blue)" />\n';

    // HUY HIỆU HOÀN TẤT QUY TRÌNH (Làn 3)
    svg += '  <g transform="translate(800, 711)" filter="url(#shadow)">\n';
    svg += '    <line x1="-30" y1="14" x2="-14" y2="18" stroke="#0284c7" stroke-width="2.5" stroke-linecap="round" />\n';
    svg += '    <line x1="-35" y1="22" x2="-16" y2="22" stroke="#0284c7" stroke-width="2.5" stroke-linecap="round" />\n';
    svg += '    <line x1="-30" y1="30" x2="-14" y2="26" stroke="#0284c7" stroke-width="2.5" stroke-linecap="round" />\n';
    svg += '    <line x1="214" y1="18" x2="230" y2="14" stroke="#0284c7" stroke-width="2.5" stroke-linecap="round" />\n';
    svg += '    <line x1="216" y1="22" x2="235" y2="22" stroke="#0284c7" stroke-width="2.5" stroke-linecap="round" />\n';
    svg += '    <line x1="214" y1="26" x2="230" y2="30" stroke="#0284c7" stroke-width="2.5" stroke-linecap="round" />\n';
    svg += '    <rect width="200" height="44" rx="22" fill="#0284c7" />\n';
    svg += '    <circle cx="28" cy="22" r="14" fill="#ffffff" />\n';
    svg += '    <path d="M 22 22 L 26 26 L 35 17" fill="none" stroke="#0284c7" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" />\n';
    svg += '    <text x="114" y="27" fill="#ffffff" font-size="13.5" font-weight="700" text-anchor="middle">Hoàn tất quy trình</text>\n';
    svg += '  </g>\n';

    svg += '</svg>';
    return svg;
  }

  function applyInsertProcessDiagram(diagramData, options) {
    var html = buildProcessDiagramHtml(diagramData);
    if (!html) {
      throw new Error("Không có dữ liệu hợp lệ để tạo sơ đồ quy trình.");
    }
    var run = assertWord(options);
    return run(function (context) {
      var selection = context.document.getSelection();
      var insertLoc = root.Word && root.Word.InsertLocation ? root.Word.InsertLocation.after : "After";

      if (typeof selection.insertHtml === "function") {
        selection.insertHtml(html, insertLoc);
      } else {
        var fallbackText = (diagramData.title ? (diagramData.title + "\n\n") : "");
        if (Array.isArray(diagramData.steps)) {
          diagramData.steps.forEach(function (st) {
            fallbackText += (st.step || "BƯỚC") + ": " + (st.title || "") + "\n";
            if (st.actor) fallbackText += "  • Nhân sự: " + st.actor + "\n";
            if (st.action) fallbackText += "  • Hành động: " + st.action + "\n";
            if (st.outcome) fallbackText += "  • Đầu ra: " + st.outcome + "\n";
            fallbackText += "  ↓\n";
          });
        }
        selection.insertText(fallbackText, insertLoc);
      }

      return context.sync().then(function () {
        return { success: true, action: "insertProcessDiagram", htmlApplied: true, stepCount: diagramData.steps ? diagramData.steps.length : 0 };
      });
    });
  }

  function applyInsertImage(base64Image, options) {
    if (!base64Image || typeof base64Image !== "string") {
      throw new Error("Dữ liệu ảnh base64 không hợp lệ.");
    }
    var cleanBase64 = base64Image.replace(/^data:image\/[a-zA-Z0-9\+\-\.]+;base64,/, "").trim();
    if (!cleanBase64) {
      throw new Error("Dữ liệu ảnh base64 không hợp lệ.");
    }
    var run = assertWord(options);
    return run(function (context) {
      var selection = context.document.getSelection();
      var insertLoc = root.Word && root.Word.InsertLocation ? root.Word.InsertLocation.after : "After";
      if (typeof selection.insertInlinePictureFromBase64 !== "function") {
        throw new Error("Phiên bản Word hiện tại không hỗ trợ chèn ảnh inline từ Base64.");
      }
      var picture = selection.insertInlinePictureFromBase64(cleanBase64, insertLoc);
      if (options && typeof options.width === "number" && options.width > 0) {
        picture.width = options.width;
      }
      if (options && typeof options.height === "number" && options.height > 0) {
        picture.height = options.height;
      }
      if (options && options.altTextTitle) {
        picture.altTextTitle = String(options.altTextTitle);
      }
      if (options && options.altTextDescription) {
        picture.altTextDescription = String(options.altTextDescription);
      }
      return context.sync().then(function () {
        return { success: true, action: "insertImage" };
      });
    });
  }

  function searchExactMatches(findText, options) {
    var run = assertWord(options);
    return run(function (context) {
      var searchResults = context.document.body.search(findText, { matchCase: false, matchWholeWord: false });
      searchResults.load(["text"]);
      return context.sync().then(function () {
        return {
          findText: findText,
          count: searchResults.items.length
        };
      });
    });
  }

  function applyReplaceExactMatch(findText, replaceText, occurrenceIndex, options) {
    var run = assertWord(options);
    return run(function (context) {
      var cleanFind = findText.trim();
      var searchResults = context.document.body.search(cleanFind, { matchCase: false, matchWholeWord: false });
      searchResults.load(["text"]);
      
      return context.sync().then(function () {
        var insertLoc = root.Word && root.Word.InsertLocation ? root.Word.InsertLocation.replace : "Replace";

        if (searchResults.items && searchResults.items.length > 0) {
          var idx = typeof occurrenceIndex === "number" ? occurrenceIndex : 0;
          if (idx < 0 || idx >= searchResults.items.length) idx = 0;
          var targetItem = searchResults.items[idx];
          var targetParas = targetItem.paragraphs;
          var canLoadFont = false;
          try {
            targetParas.load(["isListItem"]);
          } catch (_) {}
          if (targetItem.font && typeof targetItem.font.load === "function") {
            try {
              targetItem.font.load(["name", "size", "bold", "italic", "color"]);
              canLoadFont = true;
            } catch (_) {}
          }

          return context.sync().then(function () {
            var isList = targetParas.items && targetParas.items.length > 0 && !!targetParas.items[0].isListItem;
            var isInline = isInlineSnippet(replaceText);

            var origFontName = (canLoadFont && targetItem.font && targetItem.font.name) ? targetItem.font.name : "Times New Roman";
            var origFontSize = (canLoadFont && targetItem.font && typeof targetItem.font.size === "number" && targetItem.font.size > 0) ? targetItem.font.size : 13;
            var origBold = canLoadFont && targetItem.font && targetItem.font.bold;
            var origItalic = canLoadFont && targetItem.font && targetItem.font.italic;
            var origColor = (canLoadFont && targetItem.font && targetItem.font.color) ? targetItem.font.color : "#000000";

            var insertedRange = null;
            if (isList || isInline) {
              var cleanText = isList ? cleanListPrefix(replaceText) : replaceText;
              var inlineHtml = '<span style="font-family:&quot;' + origFontName + '&quot;, Times, serif; mso-ascii-font-family:&quot;' + origFontName + '&quot;; mso-hansi-font-family:&quot;' + origFontName + '&quot;; mso-bidi-font-family:&quot;' + origFontName + '&quot;; font-size:' + origFontSize + 'pt; color:' + origColor + ';' + (origItalic ? ' font-style:italic;' : '') + (origBold ? ' font-weight:bold;' : '') + '">' + formatInlineText(cleanText) + '</span>';
              if (typeof targetItem.insertHtml === "function") {
                try {
                  insertedRange = targetItem.insertHtml(inlineHtml, insertLoc);
                } catch (_) {
                  insertedRange = targetItem.insertText(cleanText, insertLoc);
                }
              } else {
                insertedRange = targetItem.insertText(cleanText, insertLoc);
              }
            } else {
              var html = textToWordHtml(replaceText);
              if (typeof targetItem.insertHtml === "function") {
                try {
                  insertedRange = targetItem.insertHtml(html, insertLoc);
                } catch (_) {
                  insertedRange = targetItem.insertText(replaceText, insertLoc);
                }
              } else {
                insertedRange = targetItem.insertText(replaceText, insertLoc);
              }
            }

            if (insertedRange && insertedRange.font) {
              try {
                insertedRange.font.name = origFontName;
                insertedRange.font.size = origFontSize;
                if (origItalic) insertedRange.font.italic = true;
              } catch (_) {}
            } else if (targetItem.font) {
              try {
                targetItem.font.name = origFontName;
                targetItem.font.size = origFontSize;
                if (origItalic) targetItem.font.italic = true;
              } catch (_) {}
            }

            return context.sync().catch(function (syncErr) {
              if (syncErr && (syncErr.code === "InvalidArgument" || /InvalidArgument/i.test(syncErr.message || ""))) {
                var fallbackText = isList ? cleanListPrefix(replaceText) : replaceText;
                targetItem.insertText(fallbackText, insertLoc);
                if (targetItem.font) {
                  try {
                    targetItem.font.name = origFontName;
                    targetItem.font.size = origFontSize;
                  } catch (_) {}
                }
                return context.sync();
              }
              throw syncErr;
            }).then(function () {
              return { success: true, action: "replaceExactMatch", occurrenceIndex: idx, totalFound: searchResults.items.length, isListPreserved: isList };
            });
          });
        }

        if (cleanFind.length > 40) {
          var shortFind = cleanFind.substring(0, 40).trim();
          var fallbackSearch = context.document.body.search(shortFind, { matchCase: false, matchWholeWord: false });
          fallbackSearch.load(["text"]);
          return context.sync().then(function () {
            if (fallbackSearch.items && fallbackSearch.items.length > 0) {
              var targetItemFallback = fallbackSearch.items[0];
              var targetParasFb = targetItemFallback.paragraphs;
              var canLoadFontFb = false;
              try { targetParasFb.load(["isListItem"]); } catch (_) {}
              if (targetItemFallback.font && typeof targetItemFallback.font.load === "function") {
                try {
                  targetItemFallback.font.load(["name", "size", "bold", "italic", "color"]);
                  canLoadFontFb = true;
                } catch (_) {}
              }

              return context.sync().then(function () {
                var isListFb = targetParasFb.items && targetParasFb.items.length > 0 && !!targetParasFb.items[0].isListItem;
                var isInlineFb = isInlineSnippet(replaceText);
                var origFontNameFb = (canLoadFontFb && targetItemFallback.font && targetItemFallback.font.name) ? targetItemFallback.font.name : "Times New Roman";
                var origFontSizeFb = (canLoadFontFb && targetItemFallback.font && typeof targetItemFallback.font.size === "number" && targetItemFallback.font.size > 0) ? targetItemFallback.font.size : 13;
                var origBoldFb = canLoadFontFb && targetItemFallback.font && targetItemFallback.font.bold;
                var origItalicFb = canLoadFontFb && targetItemFallback.font && targetItemFallback.font.italic;
                var origColorFb = (canLoadFontFb && targetItemFallback.font && targetItemFallback.font.color) ? targetItemFallback.font.color : "#000000";

                var insertedFb = null;
                if (isListFb || isInlineFb) {
                  var cleanTextFb = isListFb ? cleanListPrefix(replaceText) : replaceText;
                  var inlineHtmlFb = '<span style="font-family:&quot;' + origFontNameFb + '&quot;, Times, serif; mso-ascii-font-family:&quot;' + origFontNameFb + '&quot;; mso-hansi-font-family:&quot;' + origFontNameFb + '&quot;; mso-bidi-font-family:&quot;' + origFontNameFb + '&quot;; font-size:' + origFontSizeFb + 'pt; color:' + origColorFb + ';' + (origItalicFb ? ' font-style:italic;' : '') + (origBoldFb ? ' font-weight:bold;' : '') + '">' + formatInlineText(cleanTextFb) + '</span>';
                  if (typeof targetItemFallback.insertHtml === "function") {
                    try {
                      insertedFb = targetItemFallback.insertHtml(inlineHtmlFb, insertLoc);
                    } catch (_) {
                      insertedFb = targetItemFallback.insertText(cleanTextFb, insertLoc);
                    }
                  } else {
                    insertedFb = targetItemFallback.insertText(cleanTextFb, insertLoc);
                  }
                } else {
                  var fallbackHtml = textToWordHtml(replaceText);
                  if (typeof targetItemFallback.insertHtml === "function") {
                    try {
                      insertedFb = targetItemFallback.insertHtml(fallbackHtml, insertLoc);
                    } catch (_) {
                      insertedFb = targetItemFallback.insertText(replaceText, insertLoc);
                    }
                  } else {
                    insertedFb = targetItemFallback.insertText(replaceText, insertLoc);
                  }
                }

                if (insertedFb && insertedFb.font) {
                  try {
                    insertedFb.font.name = origFontNameFb;
                    insertedFb.font.size = origFontSizeFb;
                    if (origItalicFb) insertedFb.font.italic = true;
                  } catch (_) {}
                } else if (targetItemFallback.font) {
                  try {
                    targetItemFallback.font.name = origFontNameFb;
                    targetItemFallback.font.size = origFontSizeFb;
                    if (origItalicFb) targetItemFallback.font.italic = true;
                  } catch (_) {}
                }

                return context.sync().catch(function (syncErrFb) {
                  if (syncErrFb && (syncErrFb.code === "InvalidArgument" || /InvalidArgument/i.test(syncErrFb.message || ""))) {
                    var fbClean = isListFb ? cleanListPrefix(replaceText) : replaceText;
                    targetItemFallback.insertText(fbClean, insertLoc);
                    if (targetItemFallback.font) {
                      try {
                        targetItemFallback.font.name = origFontNameFb;
                        targetItemFallback.font.size = origFontSizeFb;
                      } catch (_) {}
                    }
                    return context.sync();
                  }
                  throw syncErrFb;
                }).then(function () {
                  return { success: true, action: "replaceExactMatch", fallback: true };
                });
              });
            }
            throw new Error("Không tìm thấy đoạn: '" + cleanFind.substring(0, 35) + "...' trong văn bản Word.");
          });
        }

        throw new Error("Không tìm thấy cụm từ '" + cleanFind + "' trong văn bản Word.");
      });
    });
  }

  function applyFormatSelection(format, options) {
    var run = assertWord(options);
    return run(function (context) {
      var selection = context.document.getSelection();
      if (!format) return context.sync().then(function () { return { success: true }; });

      var sFont = selection.font;
      if (sFont) {
        if (typeof format.bold === "boolean") { try { sFont.bold = format.bold; } catch (_) {} }
        if (typeof format.italic === "boolean") { try { sFont.italic = format.italic; } catch (_) {} }
        if (format.fontName && typeof format.fontName === "string") { try { sFont.name = format.fontName; } catch (_) {} }
        if (typeof format.fontSize === "number" && format.fontSize > 0) { try { sFont.size = format.fontSize; } catch (_) {} }
        var targetColor = format.fontColor || format.color;
        if (targetColor && typeof targetColor === "string") { try { sFont.color = targetColor; } catch (_) {} }
      }
      if (format.heading && typeof format.heading === "string") {
        try { selection.style = format.heading; } catch (_) {}
      }

      var targetAlign = format.align || format.alignment;
      if (targetAlign && typeof targetAlign === "string") {
        var alignVal = targetAlign;
        var low = targetAlign.toLowerCase();
        var wordAlign = root.Word && root.Word.Alignment;
        if (wordAlign) {
          if (low === "center" || low === "centered") alignVal = wordAlign.centered || "Centered";
          else if (low === "left") alignVal = wordAlign.left || "Left";
          else if (low === "right") alignVal = wordAlign.right || "Right";
          else if (low === "justify" || low === "justified") alignVal = wordAlign.justified || "Justified";
        } else {
          if (low === "center") alignVal = "Centered";
          else if (low === "left") alignVal = "Left";
          else if (low === "right") alignVal = "Right";
          else if (low === "justify") alignVal = "Justified";
        }

        var isCenterOrRight = (low === "center" || low === "centered" || low === "right");

        try {
          if (selection.paragraphFormat) {
            selection.paragraphFormat.alignment = alignVal;
            if (isCenterOrRight) {
              try { selection.paragraphFormat.firstLineIndent = 0; } catch (_) {}
            }
          }
        } catch (_) {}

        try {
          if (selection.paragraphs) {
            selection.paragraphs.load(["items"]);
            return context.sync().then(function () {
              if (selection.paragraphs.items && selection.paragraphs.items.length > 0) {
                for (var pi = 0; pi < selection.paragraphs.items.length; pi++) {
                  var sp = selection.paragraphs.items[pi];
                  var sFmt = sp.paragraphFormat || sp.format;
                  if (sFmt) {
                    try { sFmt.alignment = alignVal; } catch (_) {}
                    if (isCenterOrRight) {
                      try { sFmt.firstLineIndent = 0; } catch (_) {}
                    }
                  }
                  if (isCenterOrRight && "firstLineIndent" in sp) {
                    try { sp.firstLineIndent = 0; } catch (_) {}
                  }
                }
              }
              return context.sync().then(function () {
                return { success: true, action: "formatSelection", format: format };
              });
            });
          }
        } catch (_) {}
      }

      return context.sync().then(function () {
        return { success: true, action: "formatSelection", format: format };
      });
    });
  }

  function applyStandardFormatWord(options, runnerOptions) {
    var run = assertWord((runnerOptions && runnerOptions.run) ? runnerOptions : options);
    return run(function (context) {
      var doc = context.document;
      var body = doc.body;
      var paragraphs = body.paragraphs;
      try {
        paragraphs.load(["style", "text", "isListItem"]);
      } catch (_) {
        try {
          paragraphs.load(["style", "text"]);
        } catch (_) {}
      }

      var tables = body.tables;
      try {
        tables.load(["rowCount"]);
      } catch (_) {}

      return context.sync().then(function () {
        var fontName = (options && options.fontName) || "Times New Roman";
        var fontColor = (options && (options.fontColor || options.color)) || "#000000";
        var lineSpacing = (options && typeof options.lineSpacing === "number") ? options.lineSpacing : 18;
        if (lineSpacing <= 3) lineSpacing = Math.round(lineSpacing * 14.4);
        var spaceAfter = (options && typeof options.spaceAfter === "number") ? options.spaceAfter : 6;
        var cleanSpaces = !options || options.cleanSpaces !== false;
        var autofitTables = !options || options.autofit !== false;

        var paraCount = paragraphs.items ? paragraphs.items.length : 0;
        var headingCount = 0;
        var cleanedSpacesCount = 0;

        try {
          if (body && body.font) {
            body.font.name = fontName;
            if (fontColor) body.font.color = fontColor;
          }
        } catch (_) {}

        function resolveAlignment(alignStr) {
          var wordAlign = root.Word && root.Word.Alignment;
          if (!wordAlign) return alignStr;
          if (alignStr === "Centered") return wordAlign.centered || "Centered";
          if (alignStr === "Right") return wordAlign.right || "Right";
          if (alignStr === "Left") return wordAlign.left || "Left";
          if (alignStr === "Justified") return wordAlign.justified || "Justified";
          return alignStr;
        }

        for (var i = 0; i < paraCount; i++) {
          var p = paragraphs.items[i];
          var pText = p.text || "";

          // Tự động giải phóng đoạn văn bị kẹt ký tự escaped '\n' hoặc ngắt dòng mềm \u000B (\v)
          if ((pText.indexOf("\\n") !== -1 || pText.indexOf("\u000B") !== -1 || pText.indexOf("\v") !== -1) && typeof p.insertHtml === "function") {
            try {
              var cleanParaHtml = textToWordHtml(pText.replace(/[\u000B\v]/g, "\n"));
              var insertLoc = (root.Word && root.Word.InsertLocation && root.Word.InsertLocation.replace) ? root.Word.InsertLocation.replace : "Replace";
              p.insertHtml(cleanParaHtml, insertLoc);
              continue;
            } catch (_) {}
          }

          var style = String(p.style || "").toLowerCase();
          var pFont = p.font;
          if (!pFont) {
            try { p.font = {}; } catch (_) {}
            pFont = p.font || {};
          }
          var pFmt = p.paragraphFormat || p.format;
          if (!pFmt) {
            try { p.paragraphFormat = {}; } catch (_) {}
            pFmt = p.paragraphFormat || p.format || {};
          }

          // 1. Đồng bộ Font chữ & Màu chữ toàn bộ văn bản
          if (pFont) {
            pFont.name = fontName;
            pFont.color = fontColor;
            if (options && typeof options.fontSize === "number" && options.fontSize > 0) {
              pFont.size = options.fontSize;
            }
            if (options && typeof options.bold === "boolean") {
              pFont.bold = options.bold;
            }
            if (options && typeof options.italic === "boolean") {
              pFont.italic = options.italic;
            }
          }

          // 2. Cỡ chữ và khoảng cách phân cấp theo Heading / Tiêu đề
          if (/heading\s*1|tiêu\s*đề\s*1/i.test(style)) {
            if (pFont && (!options || typeof options.fontSize !== "number")) {
              pFont.size = 14;
              pFont.bold = true;
            }
            if (pFmt) {
              pFmt.spaceBefore = 12;
              pFmt.spaceAfter = 6;
              pFmt.lineSpacing = lineSpacing;
            }
            headingCount++;
          } else if (/heading\s*2|tiêu\s*đề\s*2/i.test(style)) {
            if (pFont && (!options || typeof options.fontSize !== "number")) {
              pFont.size = 13;
              pFont.bold = true;
            }
            if (pFmt) {
              pFmt.spaceBefore = 9;
              pFmt.spaceAfter = 4;
              pFmt.lineSpacing = lineSpacing;
            }
            headingCount++;
          } else if (/heading\s*3|tiêu\s*đề\s*3/i.test(style)) {
            if (pFont && (!options || typeof options.fontSize !== "number")) {
              pFont.size = 13;
              pFont.bold = true;
              pFont.italic = true;
            }
            if (pFmt) {
              pFmt.spaceBefore = 6;
              pFmt.spaceAfter = 3;
              pFmt.lineSpacing = lineSpacing;
            }
            headingCount++;
          } else if (/title|tiêu\s*đề\s*chính/i.test(style)) {
            if (pFont && (!options || typeof options.fontSize !== "number")) {
              pFont.size = 16;
              pFont.bold = true;
            }
            if (pFmt) {
              pFmt.spaceBefore = 12;
              pFmt.spaceAfter = 12;
              pFmt.lineSpacing = lineSpacing;
            }
            headingCount++;
          } else {
            // Nội dung văn bản thông thường (Chuẩn thể thức hành chính: 13pt, giãn dòng 1.25, giãn đoạn 6pt)
            if (pFont && !p.isListItem && (!options || typeof options.fontSize !== "number")) {
              pFont.size = 13;
            }
            if (pFmt) {
              pFmt.lineSpacing = lineSpacing;
              pFmt.spaceBefore = 0;
              pFmt.spaceAfter = spaceAfter;

              var trimmed = pText.trim();
              var isSampleNarrative = /văn\s*bản\s*(?:mẫu|thử\s*nghiệm)/i.test(trimmed);

              // Phân loại thông minh căn lề theo nội dung đoạn
              var isQuocHieu = /^CỘNG\s+HÒA\s+XÃ\s+HỘI\s+CHỦ\s+NGHĨA\s+VIỆT\s+NAM/i.test(trimmed);
              var isTieuNgu = /^Độc\s+lập\s+[–\-—]\s*Tự\s+do\s+[–\-—]\s*Hạnh\s+phúc/i.test(trimmed);
              var isDocTitle = /^(ĐƠN\s+[A-ZÀ-Ỹ\s]+|TỜ\s+TRÌNH|QUYẾT\s+ĐỊNH|BÁO\s+CÁO|BIÊN\s+BẢN|GIẤY\s+[A-ZÀ-Ỹ\s]+|THÔNG\s+BÁO|BẢN\s+CAM\s+KẾT|GIẤY\s+XÁC\s+NHẬN)\b/i.test(trimmed) && trimmed.length < 120;
              var isTrichYeu = /^\(Về\s+việc:?[^\)]+\)/i.test(trimmed);

              var isDiaDanh = /^(?:[A-Za-zÀ-ỹ\s\.\,]+,\s*)?ngày\s+\d+\s+tháng\s+\d+\s+năm\s+\d+/i.test(trimmed) || /^(?:[A-Za-zÀ-ỹ\s\.\,]+,\s*)?ngày\s+\.{2,}\s*tháng\s+\.{2,}\s*năm\s+\.{2,}/i.test(trimmed);
              var isChuKy = /^(Người\s+làm\s+đơn|Người\s+viết\s+đơn|Người\s+khiếu\s+nại|Người\s+cam\s+đoan|Thủ\s+trưởng\s+đơn\s+vị|Giám\s+đốc|Hiệu\s+trưởng|Xác\s+nhận\s+của)\b/i.test(trimmed) || /^\(Ký(?:\s+tên)?(?:,\s*ghi\s+rõ\s+họ\s+tên)?\)/i.test(trimmed) || /^\(Ký\s+và\s+ghi\s+rõ\s+họ\s+tên\)/i.test(trimmed);

              var isKinhGui = /^Kính\s+gửi\s*:?/i.test(trimmed);
              var isBullet = /^[\*\-\+•–—]/.test(trimmed);
              var isListItem = Boolean(p.isListItem);
              var isFormDots = /(?:\.\s*){3,}|_{3,}|…{2,}/.test(trimmed);
              var isColonEnd = trimmed.length < 180 && /:\s*$/.test(trimmed);
              var hasColonInside = /:\s*(?:[\u000B\v\r\n]|$)/.test(trimmed);
              var hasManualBreak = /[\u000B\v\r\n]/.test(pText);
              var isParenNote = /^\([^\)]+\):?$/.test(trimmed);
              var isShortLine = trimmed.length < 60 && !isSampleNarrative;
              var isStretchedRisk = isFormDots || isColonEnd || hasColonInside || hasManualBreak || isParenNote || isShortLine;

              if (isQuocHieu || isTieuNgu || isDocTitle || isTrichYeu) {
                try { pFmt.alignment = resolveAlignment("Centered"); } catch (_) {}
                try { pFmt.firstLineIndent = 0; } catch (_) {}
              } else if (isDiaDanh || isChuKy) {
                try { pFmt.alignment = resolveAlignment("Right"); } catch (_) {}
                try { pFmt.firstLineIndent = 0; } catch (_) {}
              } else if (isKinhGui || isBullet || isListItem || isStretchedRisk) {
                try { pFmt.alignment = resolveAlignment("Left"); } catch (_) {}
                try { pFmt.firstLineIndent = 0; } catch (_) {}
              } else {
                var chosenAlign = "Justified";
                if (options && options.align) {
                  var oLow = String(options.align).toLowerCase();
                  if (oLow === "left") chosenAlign = "Left";
                  else if (oLow === "center" || oLow === "centered") chosenAlign = "Centered";
                  else if (oLow === "right") chosenAlign = "Right";
                  else chosenAlign = "Justified";
                }
                try { pFmt.alignment = resolveAlignment(chosenAlign); } catch (_) {}
                if (chosenAlign === "Centered" || chosenAlign === "Right") {
                  try { pFmt.firstLineIndent = 0; } catch (_) {}
                }
              }
            }
          }
        }

        // 3. Tự động căn chỉnh bảng biểu vừa vặn trang, căn giữa và đồng bộ font & cỡ chữ
        var tableCount = tables.items ? tables.items.length : 0;
        if (tableCount > 0) {
          for (var t = 0; t < tableCount; t++) {
            var tbl = tables.items[t];
            try {
              if (tbl && tbl.font) {
                tbl.font.name = fontName;
                if (fontColor) tbl.font.color = fontColor;
                if (options && typeof options.fontSize === "number" && options.fontSize > 0) {
                  tbl.font.size = options.fontSize;
                }
              }
            } catch (_) {}
            try {
              if (tbl && typeof tbl.getRange === "function") {
                var tblRange = tbl.getRange();
                if (tblRange && tblRange.font) {
                  tblRange.font.name = fontName;
                  if (fontColor) tblRange.font.color = fontColor;
                  if (options && typeof options.fontSize === "number" && options.fontSize > 0) {
                    tblRange.font.size = options.fontSize;
                  }
                }
              }
            } catch (_) {}
            if (autofitTables) {
              try {
                tbl.alignment = (root.Word && root.Word.Alignment && root.Word.Alignment.centered) ? root.Word.Alignment.centered : "Center";
              } catch (_) {}
              try {
                if (typeof tbl.distributeColumns === "function") {
                  tbl.distributeColumns();
                }
              } catch (_) {}
            }
          }
        }

        return context.sync().then(function () {
          var cleanPromise = Promise.resolve();
          // 4. Xóa khoảng trắng thừa (Double spaces lặp lại)
          if (cleanSpaces && typeof body.search === "function") {
            try {
              var spaceSearch = body.search("  ", { matchCase: false, matchWholeWord: false });
              spaceSearch.load("items");
              cleanPromise = context.sync().then(function () {
                if (spaceSearch.items && spaceSearch.items.length > 0) {
                  cleanedSpacesCount = spaceSearch.items.length;
                  for (var s = 0; s < spaceSearch.items.length; s++) {
                    try { spaceSearch.items[s].insertText(" ", "Replace"); } catch (_) {}
                  }
                  return context.sync();
                }
              }).catch(function () {});
            } catch (_) {}
          }

          return cleanPromise.then(function () {
            var finishObj = {
              success: true,
              action: "standardizeFormatting",
              host: "Word",
              paragraphsFormatted: paraCount,
              headingsStandardized: headingCount,
              tablesStandardized: tableCount,
              cleanedSpaces: cleanedSpacesCount,
              fontApplied: fontName
            };
            if (!options || !options._skipAudit) {
              return lintAndFixWordDocument(options, (runnerOptions && runnerOptions.run) ? runnerOptions : options).then(function (lintRes) {
                finishObj.lint = lintRes;
                finishObj.audit = lintRes && lintRes.audit ? lintRes.audit : undefined;
                return finishObj;
              }).catch(function () {
                return finishObj;
              });
            }
            return finishObj;
          });
        });
      });
    });
  }

  function auditWordLayout(options, runnerOptions) {
    var run = assertWord((runnerOptions && runnerOptions.run) ? runnerOptions : options);
    var targetFont = (options && options.fontName) || "Times New Roman";

    return run(function (context) {
      var doc = context.document;
      var body = doc && doc.body;
      if (!body || !body.paragraphs) {
        return context.sync().then(function () {
          return {
            isClean: true,
            issues: [],
            stats: {
              paragraphCount: 0,
              tableCount: 0,
              issuesCount: 0,
              stretchedJustifiedCount: 0,
              unresolvedBreakCount: 0,
              fontMismatchCount: 0
            }
          };
        });
      }

      var paragraphs = body.paragraphs;
      var tables = body.tables;

      if (paragraphs && typeof paragraphs.load === "function") {
        try {
          paragraphs.load(["text", "style", "isListItem"]);
        } catch (_) {
          try { paragraphs.load(["text"]); } catch (_) {}
        }
      }

      if (tables && typeof tables.load === "function") {
        try {
          tables.load(["rowCount"]);
        } catch (_) {}
      }

      return context.sync().then(function () {
        var issues = [];
        var paraCount = (paragraphs && paragraphs.items) ? paragraphs.items.length : 0;
        var tableCount = (tables && tables.items) ? tables.items.length : 0;
        var stretchedCount = 0;
        var breakCount = 0;
        var fontMismatchCount = 0;

        for (var i = 0; i < paraCount; i++) {
          var p = paragraphs.items[i];
          var pText = p.text || "";
          var pTrimmed = pText.trim();

          // 1. Kiểm tra UNRESOLVED_LINE_BREAK (\u000B, \v, literal \n)
          if (pText.indexOf("\u000B") !== -1 || pText.indexOf("\v") !== -1 || pText.indexOf("\\n") !== -1) {
            breakCount++;
            issues.push({
              type: "UNRESOLVED_LINE_BREAK",
              index: i,
              text: pTrimmed.slice(0, 100),
              message: "Đoạn văn chứa ký tự ngắt dòng mềm (\\v) hoặc literal '\\n'."
            });
          }

          // 2. Kiểm tra STRETCHED_JUSTIFIED_FIELD
          var pFmt = p.paragraphFormat || p.format || {};
          var pAlign = pFmt.alignment || p.alignment || "";
          var isJustified = String(pAlign).toLowerCase() === "justified";

          var hasDotsOrDashes = /(?:\.\s*){3,}|_{3,}|…{2,}/.test(pTrimmed);
          var hasLongDots = /(?:\.\s*){5,}/.test(pTrimmed);
          var endsWithColon = /:\s*$/.test(pTrimmed);
          var hasColonInside = /:\s*(?:[\u000B\v\r\n]|$)/.test(pTrimmed);
          var hasManualBreak = /[\u000B\v\r\n]/.test(pTrimmed);
          var isParenNote = /^\([^\)]+\):?$/.test(pTrimmed);

          if (isJustified && (hasDotsOrDashes || hasLongDots || endsWithColon || hasColonInside || hasManualBreak || isParenNote)) {
            stretchedCount++;
            issues.push({
              type: "STRETCHED_JUSTIFIED_FIELD",
              index: i,
              text: pTrimmed.slice(0, 100),
              alignment: pAlign,
              message: "Đoạn văn biểu mẫu chứa trường điền/dấu hai chấm bị căn đều hai bên (Justified) gây toạc chữ."
            });
          }

          // 3. Kiểm tra FONT_MISMATCH
          var pFont = p.font || {};
          var fName = pFont.name || (p.font && p.font.name) || "";
          if (fName && fName.toLowerCase() !== targetFont.toLowerCase()) {
            fontMismatchCount++;
            issues.push({
              type: "FONT_MISMATCH",
              index: i,
              target: "paragraph",
              currentFont: fName,
              expectedFont: targetFont,
              message: "Font chữ của đoạn văn là '" + fName + "', không khớp với font chuẩn '" + targetFont + "'."
            });
          }
        }

        // Kiểm tra font bảng
        for (var t = 0; t < tableCount; t++) {
          var tbl = tables.items[t];
          var tFont = (tbl.font && tbl.font.name) || "";
          if (tFont && tFont.toLowerCase() !== targetFont.toLowerCase()) {
            fontMismatchCount++;
            issues.push({
              type: "FONT_MISMATCH",
              target: "table",
              tableIndex: t,
              currentFont: tFont,
              expectedFont: targetFont,
              message: "Bảng biểu chứa font '" + tFont + "', không khớp với font chuẩn '" + targetFont + "'."
            });
          }
          if (tbl.rows && tbl.rows.items) {
            for (var ri = 0; ri < tbl.rows.items.length; ri++) {
              var row = tbl.rows.items[ri];
              if (row.cells && row.cells.items) {
                for (var ci = 0; ci < row.cells.items.length; ci++) {
                  var cell = row.cells.items[ci];
                  var cFont = (cell.font && cell.font.name) || "";
                  if (cFont && cFont.toLowerCase() !== targetFont.toLowerCase()) {
                    fontMismatchCount++;
                    issues.push({
                      type: "FONT_MISMATCH",
                      target: "cell",
                      tableIndex: t,
                      rowIndex: ri,
                      cellIndex: ci,
                      currentFont: cFont,
                      expectedFont: targetFont,
                      message: "Ô bảng chứa font '" + cFont + "', không khớp với font chuẩn '" + targetFont + "'."
                    });
                  }
                }
              }
            }
          }
        }

        return {
          isClean: issues.length === 0,
          issues: issues,
          stats: {
            paragraphCount: paraCount,
            tableCount: tableCount,
            issuesCount: issues.length,
            stretchedJustifiedCount: stretchedCount,
            unresolvedBreakCount: breakCount,
            fontMismatchCount: fontMismatchCount
          }
        };
      });
    });
  }

  function lintAndFixWordDocument(options, runnerOptions) {
    var run = assertWord((runnerOptions && runnerOptions.run) ? runnerOptions : options);
    var fontName = (options && options.fontName) || "Times New Roman";
    var fontColor = (options && (options.fontColor || options.color)) || "#000000";
    var lineSpacing = (options && typeof options.lineSpacing === "number") ? options.lineSpacing : 18;
    if (lineSpacing <= 3) lineSpacing = Math.round(lineSpacing * 14.4);

    return run(function (context) {
      var doc = context.document;
      var body = doc && doc.body;
      if (!body || !body.paragraphs) {
        return context.sync().then(function () {
          return {
            success: true,
            fixedIssues: [],
            audit: {
              isClean: true,
              issues: [],
              stats: { paragraphCount: 0, tableCount: 0, issuesCount: 0, stretchedJustifiedCount: 0, unresolvedBreakCount: 0, fontMismatchCount: 0 }
            }
          };
        });
      }

      var paragraphs = body.paragraphs;
      var tables = body.tables;

      if (paragraphs && typeof paragraphs.load === "function") {
        try {
          paragraphs.load(["text", "style", "isListItem"]);
        } catch (_) {
          try { paragraphs.load(["text"]); } catch (_) {}
        }
      }

      if (tables && typeof tables.load === "function") {
        try {
          tables.load(["rowCount"]);
        } catch (_) {}
      }

      return context.sync().then(function () {
        var paraCount = (paragraphs && paragraphs.items) ? paragraphs.items.length : 0;
        var fixedIssues = [];

        var wordAlign = root.Word && root.Word.Alignment;
        var leftAlign = (wordAlign && wordAlign.left) ? wordAlign.left : "Left";

        for (var i = 0; i < paraCount; i++) {
          var p = paragraphs.items[i];
          var pText = p.text || "";
          var pTrimmed = pText.trim();

          // 1. Sửa ngắt dòng mềm \u000B (\v) hoặc literal \n
          if (pText.indexOf("\\n") !== -1 || pText.indexOf("\u000B") !== -1 || pText.indexOf("\v") !== -1) {
            fixedIssues.push({
              type: "UNRESOLVED_LINE_BREAK",
              index: i,
              text: pTrimmed.slice(0, 100),
              fix: "convertedToStandardParagraphs"
            });
            if (typeof p.insertHtml === "function") {
              try {
                var cleanParaHtml = textToWordHtml(pText.replace(/[\u000B\v]/g, "\n"));
                var insertLoc = (root.Word && root.Word.InsertLocation && root.Word.InsertLocation.replace) ? root.Word.InsertLocation.replace : "Replace";
                p.insertHtml(cleanParaHtml, insertLoc);
              } catch (_) {}
            } else if (typeof p.insertText === "function") {
              try {
                p.insertText(pText.replace(/\\r\\n/g, "\n").replace(/\\n/g, "\n").replace(/[\u000B\v]/g, "\n"), "Replace");
              } catch (_) {}
            } else {
              try {
                p.text = pText.replace(/\\r\\n/g, "\n").replace(/\\n/g, "\n").replace(/[\u000B\v]/g, "\n");
              } catch (_) {}
            }
          }

          // 2. Chuyển mọi đoạn chứa chấm, gạch dưới, :, ghi chú trong ngoặc (...), hoặc dòng ngắn dính chấm sang text-align: left; text-indent: 0
          var hasDotsOrDashes = /(?:\.\s*){3,}|_{3,}|…{2,}/.test(pTrimmed);
          var hasLongDots = /(?:\.\s*){5,}/.test(pTrimmed);
          var endsWithColon = /:\s*$/.test(pTrimmed);
          var isParenNote = /^\([^\)]+\):?$/.test(pTrimmed);
          var isColonWithDots = /:\s*(?:\.\s*){2,}/.test(pTrimmed);
          var isKinhGui = /^Kính\s+gửi/i.test(pTrimmed);
          var isShortWithDots = pTrimmed.length < 80 && (hasDotsOrDashes || hasLongDots);

          var pFmt = p.paragraphFormat || p.format;
          if (!pFmt && typeof p.paragraphFormat === "undefined") {
            try { p.paragraphFormat = {}; } catch (_) {}
            pFmt = p.paragraphFormat || p.format;
          }

          var pFont = p.font;
          if (!pFont && typeof p.font === "undefined") {
            try { p.font = {}; } catch (_) {}
            pFont = p.font;
          }

          var curAlign = (pFmt && pFmt.alignment) || p.alignment || "";
          var hasColonInside = /:\s*(?:[\u000B\v\r\n]|$)/.test(pTrimmed);
          var hasManualBreak = /[\u000B\v\r\n]/.test(pTrimmed);
          var shouldBeLeft = (hasDotsOrDashes || hasLongDots || endsWithColon || hasColonInside || hasManualBreak || isParenNote || isColonWithDots || isShortWithDots || isKinhGui);

          if (shouldBeLeft) {
            if (String(curAlign).toLowerCase() === "justified" || !curAlign) {
              fixedIssues.push({
                type: "STRETCHED_JUSTIFIED_FIELD",
                index: i,
                text: pTrimmed.slice(0, 100),
                fix: "alignedLeftIndentZero"
              });
            }
            if (pFmt) {
              try { pFmt.alignment = leftAlign; } catch (_) {}
              try { pFmt.firstLineIndent = 0; } catch (_) {}
            }
            if ("alignment" in p) {
              try { p.alignment = leftAlign; } catch (_) {}
            }
          }

          // 3. Đồng bộ font.name = fontName, font.color = fontColor, lineSpacing = lineSpacing
          if (pFont) {
            if (pFont.name && pFont.name.toLowerCase() !== fontName.toLowerCase()) {
              fixedIssues.push({
                type: "FONT_MISMATCH",
                index: i,
                target: "paragraph",
                oldFont: pFont.name,
                newFont: fontName,
                fix: "fontSynchronized"
              });
            }
            pFont.name = fontName;
            pFont.color = fontColor;
          }
          if (pFmt) {
            pFmt.lineSpacing = lineSpacing;
          }
        }

        // 4. Đồng bộ Table cells và Table font
        var tableCount = (tables && tables.items) ? tables.items.length : 0;
        for (var t = 0; t < tableCount; t++) {
          var tbl = tables.items[t];
          if (tbl.font) {
            if (tbl.font.name && tbl.font.name.toLowerCase() !== fontName.toLowerCase()) {
              fixedIssues.push({
                type: "FONT_MISMATCH",
                target: "table",
                tableIndex: t,
                oldFont: tbl.font.name,
                newFont: fontName,
                fix: "tableFontSynchronized"
              });
            }
            tbl.font.name = fontName;
            tbl.font.color = fontColor;
          }
          if (typeof tbl.getRange === "function") {
            try {
              var trange = tbl.getRange();
              if (trange && trange.font) {
                trange.font.name = fontName;
                trange.font.color = fontColor;
              }
            } catch (_) {}
          }
          if (tbl.rows && tbl.rows.items) {
            for (var ri = 0; ri < tbl.rows.items.length; ri++) {
              var row = tbl.rows.items[ri];
              if (row.cells && row.cells.items) {
                for (var ci = 0; ci < row.cells.items.length; ci++) {
                  var cell = row.cells.items[ci];
                  if (cell.font) {
                    if (cell.font.name && cell.font.name.toLowerCase() !== fontName.toLowerCase()) {
                      fixedIssues.push({
                        type: "FONT_MISMATCH",
                        target: "cell",
                        tableIndex: t,
                        rowIndex: ri,
                        cellIndex: ci,
                        oldFont: cell.font.name,
                        newFont: fontName,
                        fix: "cellFontSynchronized"
                      });
                    }
                    cell.font.name = fontName;
                    cell.font.color = fontColor;
                  }
                  if (cell.paragraphs && cell.paragraphs.items) {
                    for (var cpi = 0; cpi < cell.paragraphs.items.length; cpi++) {
                      var cp = cell.paragraphs.items[cpi];
                      if (cp.font) {
                        cp.font.name = fontName;
                        cp.font.color = fontColor;
                      }
                      var cpFmt = cp.paragraphFormat || cp.format;
                      if (cpFmt) {
                        cpFmt.lineSpacing = lineSpacing;
                      }
                    }
                  }
                }
              }
            }
          }
        }

        return context.sync().then(function () {
          return auditWordLayout(options, (runnerOptions && runnerOptions.run) ? runnerOptions : options).then(function (finalAudit) {
            return {
              success: true,
              fixedIssues: fixedIssues,
              audit: finalAudit
            };
          });
        });
      });
    });
  }

  var SUSPECT_HALLUCINATED_FIELDS = [
    "Giới tính",
    "Số điện thoại liên hệ",
    "Số điện thoại",
    "Email",
    "Dân tộc",
    "Tôn giáo",
    "Nghề nghiệp",
    "Quốc tịch"
  ];

  function normalizeTextForCompare(str) {
    if (!str || typeof str !== "string") return "";
    return typeof str.normalize === "function" ? str.normalize("NFC") : str;
  }

  function countDocumentWords(str) {
    if (!str || typeof str !== "string") return 0;
    var trimmed = str.trim();
    if (!trimmed) return 0;
    var tokens = trimmed.split(/\s+/);
    var count = 0;
    for (var i = 0; i < tokens.length; i++) {
      if (/[A-Za-z0-9\u00C0-\u1EFF]/.test(tokens[i])) {
        count++;
      }
    }
    return count;
  }

  function containsSuspectField(haystack, field) {
    if (!haystack || !field) return false;
    var normHaystack = normalizeTextForCompare(haystack);
    var normField = normalizeTextForCompare(field);
    var escaped = normField.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    var re = new RegExp("(?:^|[^a-zA-Z0-9\\u00C0-\\u1EFF_])" + escaped + "(?:[^a-zA-Z0-9\\u00C0-\\u1EFF_]|$)", "i");
    return re.test(normHaystack);
  }

  function inspectDocumentForAudit(originalText, options, runnerOptions) {
    var run = assertWord((runnerOptions && runnerOptions.run) ? runnerOptions : options);
    var targetFont = (options && options.fontName) || "Times New Roman";
    var origStr = (typeof originalText === "string") ? originalText : "";

    return run(function (context) {
      var doc = context.document;
      var body = doc && doc.body;
      var origWordCount = countDocumentWords(origStr);

      if (!body || !body.paragraphs) {
        return context.sync().then(function () {
          return {
            isClean: true,
            currentText: "",
            issues: [],
            stats: {
              paragraphCount: 0,
              tableCount: 0,
              originalWordCount: origWordCount,
              currentWordCount: 0
            }
          };
        });
      }

      var paragraphs = body.paragraphs;
      var tables = body.tables;

      if (paragraphs && typeof paragraphs.load === "function") {
        try {
          paragraphs.load(["text", "alignment", "font/name", "font/size", "style"]);
        } catch (_) {
          try {
            paragraphs.load(["text", "alignment", "style"]);
          } catch (_) {
            try { paragraphs.load(["text"]); } catch (_) {}
          }
        }
      }

      if (tables && typeof tables.load === "function") {
        try {
          tables.load(["rowCount"]);
        } catch (_) {}
      }

      return context.sync().then(function () {
        var issues = [];
        var paraItems = (paragraphs && paragraphs.items) ? paragraphs.items : [];
        var tableItems = (tables && tables.items) ? tables.items : [];
        var paraCount = paraItems.length;
        var tableCount = tableItems.length;

        var textParts = [];
        for (var pIdx = 0; pIdx < paraCount; pIdx++) {
          var rawItemText = (paraItems[pIdx] && typeof paraItems[pIdx].text === "string") ? paraItems[pIdx].text : "";
          textParts.push(rawItemText);
        }
        var currentText = textParts.join("\n");
        var currWordCount = countDocumentWords(currentText);
        var hasOriginal = origStr.trim().length > 0;

        // a) HALLUCINATED_FIELDS
        if (hasOriginal) {
          var hallucinatedFields = [];
          for (var f = 0; f < SUSPECT_HALLUCINATED_FIELDS.length; f++) {
            var fld = SUSPECT_HALLUCINATED_FIELDS[f];
            if (containsSuspectField(currentText, fld) && !containsSuspectField(origStr, fld)) {
              if (fld === "Số điện thoại" && hallucinatedFields.indexOf("Số điện thoại liên hệ") !== -1) {
                var strippedCurr = normalizeTextForCompare(currentText).replace(/số\s+điện\s+thoại\s+liên\s+hệ/gi, "");
                if (!containsSuspectField(strippedCurr, fld)) {
                  continue;
                }
              }
              hallucinatedFields.push(fld);
            }
          }
          if (hallucinatedFields.length > 0) {
            issues.push({
              type: "HALLUCINATED_FIELDS",
              severity: "critical",
              fields: hallucinatedFields,
              message: "Phát hiện AI tự ý bịa thêm trường thông tin không có trong bản gốc: " + hallucinatedFields.join(", ") + "."
            });
          }
        }

        // b) BROKEN_LABEL_LINE
        for (var bIdx = 0; bIdx < paraCount - 1; bIdx++) {
          var curTrim = (paraItems[bIdx] && paraItems[bIdx].text ? paraItems[bIdx].text : "").trim();
          if (curTrim.length > 0 && curTrim.length < 90 && /:\s*$/.test(curTrim)) {
            var nextTrim = (paraItems[bIdx + 1] && paraItems[bIdx + 1].text ? paraItems[bIdx + 1].text : "").trim();
            if (nextTrim.length > 0 && /^[\.\s_…]+$/.test(nextTrim)) {
              issues.push({
                type: "BROKEN_LABEL_LINE",
                severity: "high",
                index: bIdx,
                nextIndex: bIdx + 1,
                label: curTrim.slice(0, 100),
                dotsText: nextTrim.slice(0, 100),
                message: "Dòng nhãn '" + curTrim.slice(0, 60) + "' bị tách rời khỏi dòng dấu chấm/gạch dưới ở đoạn kế tiếp."
              });
            }
          }
        }

        // c) UNDERSCORE_REPLACEMENT
        if (hasOriginal) {
          var origHasDots = /\.{4,}/.test(origStr);
          var origHasUnderscores = /_{6,}/.test(origStr);
          var currHasUnderscores = /_{6,}/.test(currentText);
          if (origHasDots && !origHasUnderscores && currHasUnderscores) {
            issues.push({
              type: "UNDERSCORE_REPLACEMENT",
              severity: "high",
              message: "Văn bản gốc dùng dấu chấm (....) nhưng tài liệu sau khi chỉnh sửa bị biến thành gạch dưới dài (______)."
            });
          }
        }

        // d) ORPHAN_DECORATOR & f) Layout checks (UNRESOLVED_LINE_BREAK, STRETCHED_JUSTIFIED_FIELD, FONT_MISMATCH)
        for (var i = 0; i < paraCount; i++) {
          var p = paraItems[i];
          var pText = (p && typeof p.text === "string") ? p.text : "";
          var pTrimmed = pText.trim();
          var pFmt = (p && (p.paragraphFormat || p.format)) || {};
          var pAlign = pFmt.alignment || (p && p.alignment) || "";

          // d) ORPHAN_DECORATOR
          if (/o\s*0\s*o/i.test(pTrimmed)) {
            var alignLow = String(pAlign).toLowerCase();
            if (alignLow !== "centered" && alignLow !== "center") {
              issues.push({
                type: "ORPHAN_DECORATOR",
                severity: "medium",
                index: i,
                text: pTrimmed.slice(0, 100),
                alignment: pAlign || "Unknown",
                message: "Đoạn văn chứa ký tự trang trí 'o0o' nhưng không được căn giữa (alignment hiện tại: '" + (pAlign || "none") + "')."
              });
            }
          }

          // f.1) UNRESOLVED_LINE_BREAK
          if (pText.indexOf("\u000B") !== -1 || pText.indexOf("\v") !== -1 || pText.indexOf("\\n") !== -1) {
            issues.push({
              type: "UNRESOLVED_LINE_BREAK",
              index: i,
              text: pTrimmed.slice(0, 100),
              message: "Đoạn văn chứa ký tự ngắt dòng mềm (\\v) hoặc literal '\\n'."
            });
          }

          // f.2) STRETCHED_JUSTIFIED_FIELD
          var isJustified = String(pAlign).toLowerCase() === "justified";
          var hasDotsOrDashes = /(?:\.\s*){3,}|_{3,}|…{2,}/.test(pTrimmed);
          var hasLongDots = /(?:\.\s*){5,}/.test(pTrimmed);
          var endsWithColon = /:\s*$/.test(pTrimmed);
          var hasColonInside = /:\s*(?:[\u000B\v\r\n]|$)/.test(pTrimmed);
          var hasManualBreak = /[\u000B\v\r\n]/.test(pTrimmed);
          var isParenNote = /^\([^\)]+\):?$/.test(pTrimmed);

          if (isJustified && (hasDotsOrDashes || hasLongDots || endsWithColon || hasColonInside || hasManualBreak || isParenNote)) {
            issues.push({
              type: "STRETCHED_JUSTIFIED_FIELD",
              index: i,
              text: pTrimmed.slice(0, 100),
              alignment: pAlign,
              message: "Đoạn văn biểu mẫu chứa trường điền/dấu hai chấm bị căn đều hai bên (Justified) gây toạc chữ."
            });
          }

          // f.3) FONT_MISMATCH (paragraph)
          var pFont = (p && p.font) || {};
          var fName = pFont.name || "";
          if (fName && fName.toLowerCase() !== targetFont.toLowerCase()) {
            issues.push({
              type: "FONT_MISMATCH",
              index: i,
              target: "paragraph",
              currentFont: fName,
              expectedFont: targetFont,
              message: "Font chữ của đoạn văn là '" + fName + "', không khớp với font chuẩn '" + targetFont + "'."
            });
          }
        }

        // f.3) FONT_MISMATCH (tables & cells)
        for (var t = 0; t < tableCount; t++) {
          var tbl = tableItems[t];
          var tFont = (tbl && tbl.font && tbl.font.name) || "";
          if (tFont && tFont.toLowerCase() !== targetFont.toLowerCase()) {
            issues.push({
              type: "FONT_MISMATCH",
              target: "table",
              tableIndex: t,
              currentFont: tFont,
              expectedFont: targetFont,
              message: "Bảng biểu chứa font '" + tFont + "', không khớp với font chuẩn '" + targetFont + "'."
            });
          }
          if (tbl && tbl.rows && tbl.rows.items) {
            for (var ri = 0; ri < tbl.rows.items.length; ri++) {
              var row = tbl.rows.items[ri];
              if (row && row.cells && row.cells.items) {
                for (var ci = 0; ci < row.cells.items.length; ci++) {
                  var cell = row.cells.items[ci];
                  var cFont = (cell && cell.font && cell.font.name) || "";
                  if (cFont && cFont.toLowerCase() !== targetFont.toLowerCase()) {
                    issues.push({
                      type: "FONT_MISMATCH",
                      target: "cell",
                      tableIndex: t,
                      rowIndex: ri,
                      cellIndex: ci,
                      currentFont: cFont,
                      expectedFont: targetFont,
                      message: "Ô bảng chứa font '" + cFont + "', không khớp với font chuẩn '" + targetFont + "'."
                    });
                  }
                }
              }
            }
          }
        }

        // e) CONTENT_LOSS
        if (hasOriginal && origWordCount >= 40 && currWordCount < origWordCount * 0.75) {
          var dropPct = Math.round(((origWordCount - currWordCount) / origWordCount) * 100);
          issues.push({
            type: "CONTENT_LOSS",
            severity: "critical",
            originalWordCount: origWordCount,
            currentWordCount: currWordCount,
            dropPercent: dropPct,
            message: "Nội dung văn bản bị giảm nghiêm trọng (" + currWordCount + "/" + origWordCount + " từ, giảm " + dropPct + "% > 25%)."
          });
        }

        return {
          isClean: issues.length === 0,
          currentText: currentText,
          issues: issues,
          stats: {
            paragraphCount: paraCount,
            tableCount: tableCount,
            originalWordCount: origWordCount,
            currentWordCount: currWordCount
          }
        };
      });
    });
  }

  function insertWordTable(action, options) {
    var run = assertWord(options);
    return run(function (context) {
      var headers = Array.isArray(action.headers) ? action.headers : [];
      var rows = Array.isArray(action.rows) ? action.rows : [];

      var valMatrix = [];
      if (headers.length > 0) valMatrix.push(headers);
      for (var i = 0; i < rows.length; i++) {
        valMatrix.push(rows[i]);
      }
      if (valMatrix.length === 0) {
        valMatrix = [["Cột 1", "Cột 2"], ["Dữ liệu 1", "Dữ liệu 2"]];
      }

      var tableHtml = "<table border='1' style='border-collapse:collapse; width:100%; font-family:Times New Roman, serif;'>";
      if (action.title) {
        tableHtml += "<caption style='font-weight:bold; font-size:14px; margin-bottom:6px;'>" + action.title + "</caption>";
      }
      for (var tr = 0; tr < valMatrix.length; tr++) {
        tableHtml += "<tr>";
        for (var tc = 0; tc < valMatrix[tr].length; tc++) {
          var isH = tr === 0 && headers.length > 0;
          var tag = isH ? "th" : "td";
          var style = isH
            ? "background-color:#F2F4F7; font-weight:bold; padding:8px; border:1px solid #D0D5DD; text-align:center;"
            : "padding:8px; border:1px solid #EAECF0; text-align:left;";
          tableHtml += "<" + tag + " style='" + style + "'>" + String(valMatrix[tr][tc] !== undefined ? valMatrix[tr][tc] : "") + "</" + tag + ">";
        }
        tableHtml += "</tr>";
      }
      tableHtml += "</table><p></p>";

      var selection = context.document.getSelection();
      selection.insertHtml(tableHtml, (typeof Word !== "undefined" && Word.InsertLocation) ? Word.InsertLocation.after : "After");
      return context.sync().then(function () {
        return { success: true, action: "createTable", rows: valMatrix.length, cols: valMatrix[0].length };
      });
    });
  }

  function applyRebuildFormattedDocument(base64OrAction, options) {
    var run = assertWord((options && options.run) ? options : null);
    var base64 = "";
    if (typeof base64OrAction === "string") {
      base64 = base64OrAction.trim();
    } else if (base64OrAction && typeof base64OrAction === "object") {
      base64 = String(base64OrAction.base64 || base64OrAction.base64Docx || base64OrAction.data || "").trim();
    }
    if (base64.indexOf(",") !== -1) {
      base64 = base64.split(",")[1].trim();
    }
    if (!base64) {
      return Promise.reject(new Error("Dữ liệu Base64 file Word của rebuild_formatted_document không hợp lệ hoặc bị trống."));
    }

    return run(function (context) {
      var body = context.document.body;
      try {
        body.load(["text"]);
      } catch (_) {}
      return context.sync().catch(function () { return null; }).then(function () {
        var oldText = "";
        try { oldText = body.text || ""; } catch (_) {}
        var snapshot = {
          action: "rebuild_formatted_document",
          timestamp: Date.now(),
          text: oldText,
          base64Length: base64.length
        };
        lastDocumentSnapshot = snapshot;

        var replaceLoc = (root.Word && root.Word.InsertLocation && root.Word.InsertLocation.replace)
          ? root.Word.InsertLocation.replace
          : "Replace";
        body.insertFileFromBase64(base64, replaceLoc);
        return context.sync().then(function () {
          return {
            success: true,
            action: "rebuild_formatted_document",
            message: "Đã tái tạo và định dạng toàn bộ văn bản chuẩn xác bằng OpenXML.",
            snapshot: snapshot
          };
        });
      });
    });
  }

  function getLastDocumentSnapshot() {
    return lastDocumentSnapshot;
  }

  function restoreDocumentSnapshot(snapshot, options) {
    var snap = snapshot || lastDocumentSnapshot;
    if (!snap || typeof snap.text !== "string") {
      return Promise.reject(new Error("Không tìm thấy dữ liệu snapshot hợp lệ để hoàn tác thay thế toàn bộ tài liệu Word."));
    }
    var run = assertWord((options && options.run) ? options : null);
    return run(function (context) {
      var body = context.document.body;
      try {
        body.load(["text"]);
      } catch (_) {}
      return context.sync().catch(function () { return null; }).then(function () {
        var currentText = body.text || "";
        var hasConflict = false;
        if (snap.newTextSnippet && currentText && currentText.indexOf(snap.newTextSnippet.trim()) === -1) {
          hasConflict = true;
        }
        var insertLoc = (root.Word && root.Word.InsertLocation && root.Word.InsertLocation.replace)
          ? root.Word.InsertLocation.replace
          : "Replace";
        var restoredHtml = textToWordHtml(snap.text);
        if (typeof body.insertHtml === "function") {
          try {
            body.insertHtml(restoredHtml, insertLoc);
          } catch (_) {
            body.insertText(snap.text, insertLoc);
          }
        } else {
          body.insertText(snap.text, insertLoc);
        }
        return context.sync().then(function () {
          return {
            success: true,
            action: "restoreDocumentSnapshot",
            restoredTimestamp: snap.timestamp,
            hasConflict: hasConflict,
            warning: hasConflict ? "Tài liệu có thể đã bị sửa đổi trước khi hoàn tác." : null,
            limitations: "Hoàn tác phục hồi 100% nội dung và đoạn văn bản. Hình ảnh OLE/nhị phân phức tạp có thể cần nhấn Ctrl+Z trong Word."
          };
        });
      });
    });
  }

  function undoLastDocumentReplace(options) {
    return restoreDocumentSnapshot(lastDocumentSnapshot, options);
  }

  var WordEditAdapter = {
    applyReplaceSelection: applyReplaceSelection,
    applyReplaceDocument: applyReplaceDocument,
    replaceDocument: applyReplaceDocument,
    applyRebuildFormattedDocument: applyRebuildFormattedDocument,
    rebuildFormattedDocument: applyRebuildFormattedDocument,
    getLastDocumentSnapshot: getLastDocumentSnapshot,
    restoreDocumentSnapshot: restoreDocumentSnapshot,
    undoLastDocumentReplace: undoLastDocumentReplace,
    applyInsertAfterSelection: applyInsertAfterSelection,
    applyInsertProcessDiagram: applyInsertProcessDiagram,
    applyInsertImage: applyInsertImage,
    insertWordTable: insertWordTable,
    buildProcessDiagramHtml: buildProcessDiagramHtml,
    buildSwimlaneInfographicSvg: buildSwimlaneInfographicSvg,
    searchExactMatches: searchExactMatches,
    applyReplaceExactMatch: applyReplaceExactMatch,
    applyFormatSelection: applyFormatSelection,
    applyStandardFormatWord: applyStandardFormatWord,
    standardizeFormatting: applyStandardFormatWord,
    lintAndFixWordDocument: lintAndFixWordDocument,
    auditWordLayout: auditWordLayout,
    inspectDocumentForAudit: inspectDocumentForAudit,
    textToWordHtml: textToWordHtml,
    sanitizeWordHtml: sanitizeWordHtml,
    cleanListPrefix: cleanListPrefix
  };

  OfficeTools.WordEditAdapter = WordEditAdapter;

  if (typeof module !== "undefined" && module.exports) {
    module.exports = WordEditAdapter;
  }
}(typeof globalThis !== "undefined" ? globalThis : this));

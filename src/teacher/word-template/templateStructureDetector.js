"use strict";

function decodeXmlText(str) {
  if (!str || typeof str !== "string") return "";
  return str
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, "\"")
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, dec) => String.fromCharCode(parseInt(dec, 10)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
}

function extractAttr(tagStr, attrName) {
  if (!tagStr) return null;
  const regex = new RegExp(`(?:w:|r:)?${attrName}="([^"]*)"`, "i");
  const match = tagStr.match(regex);
  return match ? match[1] : null;
}

/**
 * Parses OOXML document.xml and secondary parts to detect structure:
 * paragraphs, headings, placeholders, section properties, tables, styles.
 */
function detectTemplateStructure(docxPackage) {
  const { documentXml, stylesXml, numberingXml, headers, footers } = docxPackage;

  // 1. Parse Section Properties (from document body or sectPr)
  const sectPrMatches = [...documentXml.matchAll(/<w:sectPr(?:\s[^>]*)?>([\s\S]*?)<\/w:sectPr>/g)];
  const lastSectPr = sectPrMatches.length > 0 ? sectPrMatches[sectPrMatches.length - 1][1] : "";

  let pageSize = { widthTwips: 11906, heightTwips: 16838, widthPt: 595.3, heightPt: 841.9, widthMm: 210, heightMm: 297 };
  let orientation = "portrait";
  const pgSzMatch = lastSectPr.match(/<w:pgSz\s+([^>]+)>/i);
  if (pgSzMatch) {
    const w = parseInt(extractAttr(pgSzMatch[1], "w") || "11906", 10);
    const h = parseInt(extractAttr(pgSzMatch[1], "h") || "16838", 10);
    const orient = extractAttr(pgSzMatch[1], "orient") || "portrait";
    orientation = orient.toLowerCase();
    pageSize = {
      widthTwips: w,
      heightTwips: h,
      widthPt: +(w / 20).toFixed(1),
      heightPt: +(h / 20).toFixed(1),
      widthMm: +(w * 25.4 / 1440).toFixed(1),
      heightMm: +(h * 25.4 / 1440).toFixed(1)
    };
  }

  let pageMargins = { topTwips: 1440, rightTwips: 1440, bottomTwips: 1440, leftTwips: 1440, topMm: 25.4, rightMm: 25.4, bottomMm: 25.4, leftMm: 25.4 };
  const pgMarMatch = lastSectPr.match(/<w:pgMar\s+([^>]+)>/i);
  if (pgMarMatch) {
    const top = parseInt(extractAttr(pgMarMatch[1], "top") || "1440", 10);
    const right = parseInt(extractAttr(pgMarMatch[1], "right") || "1440", 10);
    const bottom = parseInt(extractAttr(pgMarMatch[1], "bottom") || "1440", 10);
    const left = parseInt(extractAttr(pgMarMatch[1], "left") || "1440", 10);
    pageMargins = {
      topTwips: top,
      rightTwips: right,
      bottomTwips: bottom,
      leftTwips: left,
      topMm: +(top * 25.4 / 1440).toFixed(1),
      rightMm: +(right * 25.4 / 1440).toFixed(1),
      bottomMm: +(bottom * 25.4 / 1440).toFixed(1),
      leftMm: +(left * 25.4 / 1440).toFixed(1)
    };
  }

  // 2. Default font & styles analysis
  let defaultFont = "Times New Roman";
  let defaultFontSize = 12;

  if (stylesXml) {
    const docDefaultsMatch = stylesXml.match(/<w:docDefaults>([\s\S]*?)<\/w:docDefaults>/i);
    if (docDefaultsMatch) {
      const rFontsMatch = docDefaultsMatch[1].match(/<w:rFonts\s+([^>]+)>/i);
      if (rFontsMatch) {
        const ascii = extractAttr(rFontsMatch[1], "ascii") || extractAttr(rFontsMatch[1], "hAnsi") || extractAttr(rFontsMatch[1], "cs");
        if (ascii) defaultFont = ascii;
      }
      const szMatch = docDefaultsMatch[1].match(/<w:sz\s+([^>]+)>/i);
      if (szMatch) {
        const szVal = parseInt(extractAttr(szMatch[1], "val") || "24", 10);
        if (szVal > 0) defaultFontSize = +(szVal / 2).toFixed(1);
      }
    }
  }

  // 3. Extract Paragraphs with run consolidation & split-run tag handling
  const fontOccurrences = {};
  const sizeOccurrences = {};
  const paragraphs = [];
  const detectedTags = new Set();

  const pRegex = /<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/g;
  let pMatch;
  let pIndex = 0;

  while ((pMatch = pRegex.exec(documentXml)) !== null) {
    const pContent = pMatch[1];

    // Paragraph properties
    let pStyle = null;
    let alignment = null;
    const pPrMatch = pContent.match(/<w:pPr(?:\s[^>]*)?>([\s\S]*?)<\/w:pPr>/i);
    if (pPrMatch) {
      const pPrContent = pPrMatch[1];
      const styleMatch = pPrContent.match(/<w:pStyle\s+([^>]+)>/i);
      if (styleMatch) pStyle = extractAttr(styleMatch[1], "val");
      const jcMatch = pPrContent.match(/<w:jc\s+([^>]+)>/i);
      if (jcMatch) alignment = extractAttr(jcMatch[1], "val");
    }

    // Runs & Texts
    const rMatches = [...pContent.matchAll(/<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g)];
    let fullText = "";
    let isBold = false;
    let isItalic = false;
    let runFonts = [];

    for (const r of rMatches) {
      const rContent = r[1];
      const rPrMatch = rContent.match(/<w:rPr(?:\s[^>]*)?>([\s\S]*?)<\/w:rPr>/i);
      if (rPrMatch) {
        const rPr = rPrMatch[1];
        if (/<w:b(?:\s|\/|>|$)/i.test(rPr) && !/<w:b\s+[^>]*w:val="(?:0|false)"/i.test(rPr)) {
          isBold = true;
        }
        if (/<w:i(?:\s|\/|>|$)/i.test(rPr) && !/<w:i\s+[^>]*w:val="(?:0|false)"/i.test(rPr)) {
          isItalic = true;
        }
        const rFonts = rPr.match(/<w:rFonts\s+([^>]+)>/i);
        if (rFonts) {
          const font = extractAttr(rFonts[1], "ascii") || extractAttr(rFonts[1], "hAnsi") || extractAttr(rFonts[1], "cs");
          if (font) {
            runFonts.push(font);
            fontOccurrences[font] = (fontOccurrences[font] || 0) + 1;
          }
        }
        const rSz = rPr.match(/<w:sz\s+([^>]+)>/i);
        if (rSz) {
          const val = parseInt(extractAttr(rSz[1], "val") || "0", 10);
          if (val > 0) {
            const pt = +(val / 2).toFixed(1);
            sizeOccurrences[pt] = (sizeOccurrences[pt] || 0) + 1;
          }
        }
      }

      const tMatches = [...rContent.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)];
      for (const t of tMatches) {
        fullText += decodeXmlText(t[1]);
      }
      if (/<w:br(?:\s|\/|>|$)/i.test(rContent)) {
        fullText += "\n";
      }
    }

    const trimmed = fullText.trim();

    // Detect tags (supports split-runs since fullText is reconstituted from all runs)
    const tagMatches = [...trimmed.matchAll(/\{([#\/]?[a-zA-Z0-9_.\-]+)\}/g)];
    for (const tm of tagMatches) {
      detectedTags.add(tm[1]);
    }

    paragraphs.push({
      index: pIndex++,
      text: trimmed,
      rawLength: fullText.length,
      pStyle,
      alignment,
      isBold,
      isItalic,
      fonts: [...new Set(runFonts)],
      tags: tagMatches.map(m => m[1])
    });
  }

  // Determine dominant font and size if any
  const topFont = Object.entries(fontOccurrences).sort((a, b) => b[1] - a[1])[0];
  if (topFont && topFont[0]) defaultFont = topFont[0];
  const topSize = Object.entries(sizeOccurrences).sort((a, b) => b[1] - a[1])[0];
  if (topSize && Number(topSize[0]) > 0) defaultFontSize = Number(topSize[0]);

  // 4. Heading Detection (Vietnamese Lesson Plan sections I, II, III, IV)
  const headings = [];
  const detectedSections = {
    requirements: null,
    materials: null,
    activities: null,
    adjustments: null
  };

  const reqPattern = /^(?:I|1)[\.\:\s\-]+(?:YÊU\s*CẦU\s*CẦN\s*ĐẠT|MỤC\s*TIÊU(?:\s*BÀI\s*HỌC)?)/i;
  const matPattern = /^(?:II|2)[\.\:\s\-]+(?:ĐỒ\s*DÙNG\s*DẠY\s*HỌC|CHUẨN\s*BỊ|THIẾT\s*BỊ\s*DẠY\s*HỌC(?:\s*VÀ\s*HỌC\s*LIỆU)?)/i;
  const actPattern = /^(?:III|3)[\.\:\s\-]+(?:CÁC\s*HOẠT\s*ĐỘNG\s*DẠY\s*HỌC|TIẾN\s*TRÌNH\s*DẠY\s*HỌC|TỔ\s*CHỨC\s*CÁC\s*HOẠT\s*ĐỘNG|HOẠT\s*ĐỘNG\s*DẠY\s*HỌC)/i;
  const adjPattern = /^(?:IV|4)[\.\:\s\-]+(?:ĐIỀU\s*CHỈNH\s*SAU\s*(?:BÀI|TIẾT)\s*DẠY|RÚT\s*KINH\s*NGHIỆM)/i;

  for (let i = 0; i < paragraphs.length; i++) {
    const text = paragraphs[i].text;
    if (!text) continue;

    if (reqPattern.test(text)) {
      headings.push({ sectionKey: "requirements", text, paragraphIndex: i });
      if (!detectedSections.requirements) {
        detectedSections.requirements = { startParagraphIndex: i, headingText: text };
      }
    } else if (matPattern.test(text)) {
      headings.push({ sectionKey: "materials", text, paragraphIndex: i });
      if (!detectedSections.materials) {
        detectedSections.materials = { startParagraphIndex: i, headingText: text };
      }
    } else if (actPattern.test(text)) {
      headings.push({ sectionKey: "activities", text, paragraphIndex: i });
      if (!detectedSections.activities) {
        detectedSections.activities = { startParagraphIndex: i, headingText: text };
      }
    } else if (adjPattern.test(text)) {
      headings.push({ sectionKey: "adjustments", text, paragraphIndex: i });
      if (!detectedSections.adjustments) {
        detectedSections.adjustments = { startParagraphIndex: i, headingText: text };
      }
    }
  }

  // Calculate end paragraph boundaries for sections
  const sortedHeadings = [...headings].sort((a, b) => a.paragraphIndex - b.paragraphIndex);
  for (let h = 0; h < sortedHeadings.length; h++) {
    const cur = sortedHeadings[h];
    const next = sortedHeadings[h + 1];
    const endIdx = next ? next.paragraphIndex - 1 : paragraphs.length - 1;
    if (detectedSections[cur.sectionKey] && detectedSections[cur.sectionKey].startParagraphIndex === cur.paragraphIndex) {
      detectedSections[cur.sectionKey].endParagraphIndex = endIdx;
    }
  }

  // 5. Table Extraction & Cell Matrix Analysis
  const tables = [];
  const tblRegex = /<w:tbl(?:\s[^>]*)?>([\s\S]*?)<\/w:tbl>/g;
  let tblMatch;
  let tblIndex = 0;

  while ((tblMatch = tblRegex.exec(documentXml)) !== null) {
    const tblXml = tblMatch[1];

    // Grid columns
    const gridCols = [];
    const gridMatch = tblXml.match(/<w:tblGrid(?:\s[^>]*)?>([\s\S]*?)<\/w:tblGrid>/i);
    if (gridMatch) {
      const colMatches = [...gridMatch[1].matchAll(/<w:gridCol\s+([^>]+)>/g)];
      for (const col of colMatches) {
        const w = parseInt(extractAttr(col[1], "w") || "0", 10);
        gridCols.push({ widthTwips: w });
      }
    }

    // Rows
    const rows = [];
    const trMatches = [...tblXml.matchAll(/<w:tr(?:\s[^>]*)?>([\s\S]*?)<\/w:tr>/g)];

    let rowIndex = 0;
    for (const tr of trMatches) {
      const trXml = tr[1];
      const isHeader = /<w:tblHeader(?:\s|\/|>|$)/i.test(trXml) || /<w:cantSplit(?:\s|\/|>|$)/i.test(trXml);

      // Cells
      const cells = [];
      const tcMatches = [...trXml.matchAll(/<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/g)];
      let cellIndex = 0;

      for (const tc of tcMatches) {
        const tcXml = tc[1];
        let gridSpan = 1;
        let vMerge = null;
        let widthTwips = null;
        let shading = null;

        const tcPrMatch = tcXml.match(/<w:tcPr(?:\s[^>]*)?>([\s\S]*?)<\/w:tcPr>/i);
        if (tcPrMatch) {
          const tcPr = tcPrMatch[1];
          const gsMatch = tcPr.match(/<w:gridSpan\s+([^>]+)>/i);
          if (gsMatch) {
            gridSpan = parseInt(extractAttr(gsMatch[1], "val") || "1", 10);
          }

          const vmMatch = tcPr.match(/<w:vMerge(?:\s+([^>]+))?/i);
          if (vmMatch) {
            const val = vmMatch[1] ? extractAttr(vmMatch[1], "val") : "continue";
            vMerge = val || "continue";
          }

          const wMatch = tcPr.match(/<w:tcW\s+([^>]+)>/i);
          if (wMatch) {
            widthTwips = parseInt(extractAttr(wMatch[1], "w") || "0", 10);
          }

          const shdMatch = tcPr.match(/<w:shd\s+([^>]+)>/i);
          if (shdMatch) {
            shading = extractAttr(shdMatch[1], "fill");
          }
        }

        // Cell text
        let cellText = "";
        const cPMatches = [...tcXml.matchAll(/<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/g)];
        const cellParagraphs = [];
        let hasBold = false;

        for (const cp of cPMatches) {
          const cpContent = cp[1];
          if (/<w:b(?:\s|\/|>|$)/i.test(cpContent) && !/<w:b\s+[^>]*w:val="(?:0|false)"/i.test(cpContent)) {
            hasBold = true;
          }
          const tMatches = [...cpContent.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)];
          let pText = "";
          for (const t of tMatches) {
            pText += decodeXmlText(t[1]);
          }
          if (pText.trim()) cellParagraphs.push(pText.trim());
          cellText += (cellText ? " " : "") + pText;
        }

        cells.push({
          cellIndex: cellIndex++,
          gridSpan,
          vMerge,
          widthTwips,
          shading,
          isBold: hasBold,
          text: cellText.trim(),
          paragraphs: cellParagraphs
        });
      }

      rows.push({
        rowIndex: rowIndex++,
        isHeader,
        cells,
        rawXmlLength: trXml.length
      });
    }

    // Determine logical column count
    let logicalColumnCount = gridCols.length;
    if (logicalColumnCount === 0) {
      for (const row of rows) {
        const sumSpan = row.cells.reduce((sum, c) => sum + (c.gridSpan || 1), 0);
        if (sumSpan > logicalColumnCount) logicalColumnCount = sumSpan;
      }
    }

    tables.push({
      tableIndex: tblIndex++,
      rowCount: rows.length,
      logicalColumnCount,
      gridCols,
      rows
    });
  }

  return {
    document: {
      sectionCount: sectPrMatches.length || 1,
      pageSize,
      orientation,
      pageMargins,
      defaultFont,
      defaultFontSize
    },
    paragraphs,
    headings,
    detectedSections,
    tables,
    detectedTags: [...detectedTags],
    hasNumbering: Boolean(numberingXml && numberingXml.includes("<w:abstractNum")),
    headerCount: headers.length,
    footerCount: footers.length
  };
}

module.exports = {
  decodeXmlText,
  extractAttr,
  detectTemplateStructure
};

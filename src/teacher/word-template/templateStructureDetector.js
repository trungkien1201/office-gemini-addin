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
  const { documentXml, stylesXml, numberingXml, documentRelsXml, headers, footers } = docxPackage;

  // 1. Parse Relationships from word/_rels/document.xml.rels
  const relMap = {};
  if (documentRelsXml) {
    const relMatches = [...documentRelsXml.matchAll(/<Relationship\s+([^>]+)>/gi)];
    for (const rm of relMatches) {
      const id = extractAttr(rm[1], "Id");
      const type = extractAttr(rm[1], "Type") || "";
      const target = extractAttr(rm[1], "Target") || "";
      if (id) {
        let normalizedTarget = target;
        if (!normalizedTarget.startsWith("word/") && !normalizedTarget.startsWith("/")) {
          normalizedTarget = `word/${target}`;
        } else if (normalizedTarget.startsWith("/")) {
          normalizedTarget = normalizedTarget.replace(/^\//, "");
        }
        relMap[id] = { id, type, target: normalizedTarget, rawTarget: target };
      }
    }
  }

  // 2. Multi-Section Model: Parse all w:sectPr blocks
  const sectPrMatches = [...documentXml.matchAll(/<w:sectPr(?:\s[^>]*)?>([\s\S]*?)<\/w:sectPr>/g)];
  const sections = [];

  for (let sIdx = 0; sIdx < sectPrMatches.length; sIdx++) {
    const sXml = sectPrMatches[sIdx][1];

    let sPageSize = { widthTwips: 11906, heightTwips: 16838, widthPt: 595.3, heightPt: 841.9, widthMm: 210, heightMm: 297 };
    let sOrientation = "portrait";
    const pgSzMatch = sXml.match(/<w:pgSz\s+([^>]+)>/i);
    if (pgSzMatch) {
      const w = parseInt(extractAttr(pgSzMatch[1], "w") || "11906", 10);
      const h = parseInt(extractAttr(pgSzMatch[1], "h") || "16838", 10);
      const orient = extractAttr(pgSzMatch[1], "orient") || "portrait";
      sOrientation = orient.toLowerCase();
      sPageSize = {
        widthTwips: w,
        heightTwips: h,
        widthPt: +(w / 20).toFixed(1),
        heightPt: +(h / 20).toFixed(1),
        widthMm: +(w * 25.4 / 1440).toFixed(1),
        heightMm: +(h * 25.4 / 1440).toFixed(1)
      };
    }

    let sMargins = { topTwips: 1440, rightTwips: 1440, bottomTwips: 1440, leftTwips: 1440, topMm: 25.4, rightMm: 25.4, bottomMm: 25.4, leftMm: 25.4 };
    let headerDistance = 720;
    let footerDistance = 720;
    const pgMarMatch = sXml.match(/<w:pgMar\s+([^>]+)>/i);
    if (pgMarMatch) {
      const top = parseInt(extractAttr(pgMarMatch[1], "top") || "1440", 10);
      const right = parseInt(extractAttr(pgMarMatch[1], "right") || "1440", 10);
      const bottom = parseInt(extractAttr(pgMarMatch[1], "bottom") || "1440", 10);
      const left = parseInt(extractAttr(pgMarMatch[1], "left") || "1440", 10);
      headerDistance = parseInt(extractAttr(pgMarMatch[1], "header") || "720", 10);
      footerDistance = parseInt(extractAttr(pgMarMatch[1], "footer") || "720", 10);
      sMargins = {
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

    let sectionType = "nextPage";
    const typeMatch = sXml.match(/<w:type\s+([^>]+)>/i);
    if (typeMatch) {
      sectionType = extractAttr(typeMatch[1], "val") || "nextPage";
    }

    const headerReferences = [];
    const hRefMatches = [...sXml.matchAll(/<w:headerReference\s+([^>]+)>/gi)];
    for (const hRef of hRefMatches) {
      const refType = extractAttr(hRef[1], "type") || "default";
      const rId = extractAttr(hRef[1], "id");
      const rel = relMap[rId];
      headerReferences.push({
        type: refType,
        relationshipId: rId,
        target: rel ? rel.target : null
      });
    }

    const footerReferences = [];
    const fRefMatches = [...sXml.matchAll(/<w:footerReference\s+([^>]+)>/gi)];
    for (const fRef of fRefMatches) {
      const refType = extractAttr(fRef[1], "type") || "default";
      const rId = extractAttr(fRef[1], "id");
      const rel = relMap[rId];
      footerReferences.push({
        type: refType,
        relationshipId: rId,
        target: rel ? rel.target : null
      });
    }

    sections.push({
      sectionIndex: sIdx,
      pageSize: sPageSize,
      orientation: sOrientation,
      margins: sMargins,
      headerDistance,
      footerDistance,
      sectionType,
      headerReferences,
      footerReferences
    });
  }

  if (sections.length === 0) {
    sections.push({
      sectionIndex: 0,
      pageSize: { widthTwips: 11906, heightTwips: 16838, widthPt: 595.3, heightPt: 841.9, widthMm: 210, heightMm: 297 },
      orientation: "portrait",
      margins: { topTwips: 1440, rightTwips: 1440, bottomTwips: 1440, leftTwips: 1440, topMm: 25.4, rightMm: 25.4, bottomMm: 25.4, leftMm: 25.4 },
      headerDistance: 720,
      footerDistance: 720,
      sectionType: "nextPage",
      headerReferences: [],
      footerReferences: []
    });
  }

  // 3. Header & Footer Analysis
  const detailedHeaders = (headers || []).map(h => {
    const matchingSections = [];
    const relIds = new Set();
    sections.forEach(s => {
      s.headerReferences.forEach(hr => {
        if (hr.target === h.name || h.name.endsWith(hr.target || "___none___")) {
          matchingSections.push(s.sectionIndex);
          if (hr.relationshipId) relIds.add(hr.relationshipId);
        }
      });
    });
    const xml = h.xml || "";
    let sample = "";
    const tMatches = [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)];
    for (const t of tMatches) {
      sample += decodeXmlText(t[1]) + " ";
      if (sample.length > 200) break;
    }
    return {
      name: h.name,
      relationshipIds: [...relIds],
      sectionIndexes: [...new Set(matchingSections)],
      logicalTextSample: sample.trim().slice(0, 100),
      containsTables: Boolean(xml.includes("<w:tbl")),
      containsImages: Boolean(xml.includes("<w:drawing") || xml.includes("<w:pict") || xml.includes("<a:blip")),
      partExists: true
    };
  });

  const detailedFooters = (footers || []).map(f => {
    const matchingSections = [];
    const relIds = new Set();
    sections.forEach(s => {
      s.footerReferences.forEach(fr => {
        if (fr.target === f.name || f.name.endsWith(fr.target || "___none___")) {
          matchingSections.push(s.sectionIndex);
          if (fr.relationshipId) relIds.add(fr.relationshipId);
        }
      });
    });
    const xml = f.xml || "";
    let sample = "";
    const tMatches = [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)];
    for (const t of tMatches) {
      sample += decodeXmlText(t[1]) + " ";
      if (sample.length > 200) break;
    }
    return {
      name: f.name,
      relationshipIds: [...relIds],
      sectionIndexes: [...new Set(matchingSections)],
      logicalTextSample: sample.trim().slice(0, 100),
      containsTables: Boolean(xml.includes("<w:tbl")),
      containsImages: Boolean(xml.includes("<w:drawing") || xml.includes("<w:pict") || xml.includes("<a:blip")),
      partExists: true
    };
  });

  // 4. Default font & styles analysis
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

  // 5. Extract Paragraphs with run consolidation & split-run tag handling
  const fontOccurrences = {};
  const sizeOccurrences = {};
  const paragraphs = [];
  const detectedTags = new Set();

  const pRegex = /<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/g;
  let pMatch;
  let pIndex = 0;

  while ((pMatch = pRegex.exec(documentXml)) !== null) {
    const pContent = pMatch[1];

    let pStyle = null;
    let alignment = null;
    let spacing = null;
    let keepNext = false;
    let keepLines = false;

    const pPrMatch = pContent.match(/<w:pPr(?:\s[^>]*)?>([\s\S]*?)<\/w:pPr>/i);
    if (pPrMatch) {
      const pPrContent = pPrMatch[1];
      const styleMatch = pPrContent.match(/<w:pStyle\s+([^>]+)>/i);
      if (styleMatch) pStyle = extractAttr(styleMatch[1], "val");
      const jcMatch = pPrContent.match(/<w:jc\s+([^>]+)>/i);
      if (jcMatch) alignment = extractAttr(jcMatch[1], "val");

      const spMatch = pPrContent.match(/<w:spacing\s+([^>]+)>/i);
      if (spMatch) {
        const spAttrs = spMatch[1];
        const before = spAttrs.includes("before=") ? parseInt(extractAttr(spAttrs, "before") || "0", 10) : null;
        const after = spAttrs.includes("after=") ? parseInt(extractAttr(spAttrs, "after") || "0", 10) : null;
        const line = spAttrs.includes("line=") ? parseInt(extractAttr(spAttrs, "line") || "0", 10) : null;
        const lineRule = extractAttr(spAttrs, "lineRule") || null;
        spacing = { before, after, line, lineRule };
      }
      keepNext = /<w:keepNext(?:\s|\/|>|$)/i.test(pPrContent);
      keepLines = /<w:keepLines(?:\s|\/|>|$)/i.test(pPrContent);
    }

    const rMatches = [...pContent.matchAll(/<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g)];
    let fullText = "";
    let isBold = false;
    let isItalic = false;
    let runFonts = [];
    let dominantRunSize = null;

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
            dominantRunSize = pt;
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
      spacing,
      keepNext,
      keepLines,
      isBold,
      isItalic,
      fontSize: dominantRunSize,
      fonts: [...new Set(runFonts)],
      tags: tagMatches.map(m => m[1])
    });
  }

  const topFont = Object.entries(fontOccurrences).sort((a, b) => b[1] - a[1])[0];
  if (topFont && topFont[0]) defaultFont = topFont[0];
  const topSize = Object.entries(sizeOccurrences).sort((a, b) => b[1] - a[1])[0];
  if (topSize && Number(topSize[0]) > 0) defaultFontSize = Number(topSize[0]);

  // 6. Heading Detection (Vietnamese Lesson Plan sections I, II, III, IV)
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

  const sortedHeadings = [...headings].sort((a, b) => a.paragraphIndex - b.paragraphIndex);
  for (let h = 0; h < sortedHeadings.length; h++) {
    const cur = sortedHeadings[h];
    const next = sortedHeadings[h + 1];
    const endIdx = next ? next.paragraphIndex - 1 : paragraphs.length - 1;
    if (detectedSections[cur.sectionKey] && detectedSections[cur.sectionKey].startParagraphIndex === cur.paragraphIndex) {
      detectedSections[cur.sectionKey].endParagraphIndex = endIdx;
    }
  }

  // 7. Table Extraction & Cell Matrix Analysis
  const tables = [];
  const tblRegex = /<w:tbl(?:\s[^>]*)?>([\s\S]*?)<\/w:tbl>/g;
  let tblMatch;
  let tblIndex = 0;

  while ((tblMatch = tblRegex.exec(documentXml)) !== null) {
    const tblXml = tblMatch[1];

    let tblStyle = null;
    let tblWidth = null;
    let tblLayout = null;
    let tblAlignment = null;
    let hasBorders = false;

    const tblPrMatch = tblXml.match(/<w:tblPr(?:\s[^>]*)?>([\s\S]*?)<\/w:tblPr>/i);
    if (tblPrMatch) {
      const pr = tblPrMatch[1];
      const sM = pr.match(/<w:tblStyle\s+([^>]+)>/i);
      if (sM) tblStyle = extractAttr(sM[1], "val");
      const wM = pr.match(/<w:tblW\s+([^>]+)>/i);
      if (wM) {
        tblWidth = {
          widthTwips: parseInt(extractAttr(wM[1], "w") || "0", 10),
          type: extractAttr(wM[1], "type") || "dxa"
        };
      }
      const lM = pr.match(/<w:tblLayout\s+([^>]+)>/i);
      if (lM) tblLayout = extractAttr(lM[1], "type");
      const jcM = pr.match(/<w:jc\s+([^>]+)>/i);
      if (jcM) tblAlignment = extractAttr(jcM[1], "val");
      hasBorders = pr.includes("<w:tblBorders");
    }

    const gridCols = [];
    const gridMatch = tblXml.match(/<w:tblGrid(?:\s[^>]*)?>([\s\S]*?)<\/w:tblGrid>/i);
    if (gridMatch) {
      const colMatches = [...gridMatch[1].matchAll(/<w:gridCol\s+([^>]+)>/g)];
      for (const col of colMatches) {
        const w = parseInt(extractAttr(col[1], "w") || "0", 10);
        gridCols.push({ widthTwips: w });
      }
    }

    const rows = [];
    const trMatches = [...tblXml.matchAll(/<w:tr(?:\s[^>]*)?>([\s\S]*?)<\/w:tr>/g)];

    let rowIndex = 0;
    for (const tr of trMatches) {
      const trXml = tr[1];

      // Requirement 8: isHeader is ONLY w:tblHeader, cantSplit is w:cantSplit
      const isHeader = /<w:tblHeader(?:\s|\/|>|$)/i.test(trXml);
      const cantSplit = /<w:cantSplit(?:\s|\/|>|$)/i.test(trXml);

      let rowHeight = null;
      let heightRule = null;
      const trPrMatch = trXml.match(/<w:trPr(?:\s[^>]*)?>([\s\S]*?)<\/w:trPr>/i);
      if (trPrMatch) {
        const hM = trPrMatch[1].match(/<w:trHeight\s+([^>]+)>/i);
        if (hM) {
          rowHeight = parseInt(extractAttr(hM[1], "val") || "0", 10);
          heightRule = extractAttr(hM[1], "hRule") || "atLeast";
        }
      }

      const cells = [];
      const tcMatches = [...trXml.matchAll(/<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/g)];
      let cellIndex = 0;
      let currentLogicalCol = 0;

      for (const tc of tcMatches) {
        const tcXml = tc[1];
        let gridSpan = 1;
        let vMerge = null;
        let widthTwips = null;
        let shading = null;
        let verticalAlignment = null;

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

          const vaMatch = tcPr.match(/<w:vAlign\s+([^>]+)>/i);
          if (vaMatch) {
            verticalAlignment = extractAttr(vaMatch[1], "val");
          }
        }

        const logicalStartColumn = currentLogicalCol;
        const logicalEndColumn = currentLogicalCol + gridSpan - 1;
        currentLogicalCol += gridSpan;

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

        // Cell tags detection (handles tags and split runs inside cells)
        const cellTagMatches = [...cellText.matchAll(/\{([#\/]?[a-zA-Z0-9_.\-]+)\}/g)];
        const cellTags = cellTagMatches.map(m => m[1]);
        for (const t of cellTags) {
          detectedTags.add(t);
        }

        cells.push({
          cellIndex: cellIndex++,
          logicalStartColumn,
          logicalEndColumn,
          gridSpan,
          vMerge,
          widthTwips,
          shading,
          verticalAlignment,
          isBold: hasBold,
          text: cellText.trim(),
          paragraphs: cellParagraphs,
          tags: cellTags
        });
      }

      rows.push({
        rowIndex: rowIndex++,
        isHeader,
        cantSplit,
        height: rowHeight,
        heightRule,
        cells,
        rawXmlLength: trXml.length
      });
    }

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
      tblStyle,
      tblWidth,
      tblLayout,
      alignment: tblAlignment,
      hasBorders,
      rows
    });
  }

  const primarySection = sections[sections.length - 1] || sections[0];

  return {
    document: {
      sectionCount: sections.length,
      sections,
      pageSize: primarySection.pageSize,
      orientation: primarySection.orientation,
      pageMargins: primarySection.margins,
      defaultFont,
      defaultFontSize
    },
    detailedHeaders,
    detailedFooters,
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

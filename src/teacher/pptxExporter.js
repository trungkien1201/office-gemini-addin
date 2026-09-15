"use strict";

const pptxgen = require("pptxgenjs");
const jszip = require("jszip");
const fs = require("fs");
const path = require("path");
const { getTeacherStorage } = require("./storage");
const { getTeacherDatabase } = require("./db");

// Convert 1280x720 coordinates to 13.333 x 7.5 inches (PowerPoint standard 16:9 widescreen)
const CANVAS_W = 1280;
const CANVAS_H = 720;
const PPT_W = 13.333;
const PPT_H = 7.5;

function toInchesX(px) { return Number(((px / CANVAS_W) * PPT_W).toFixed(3)); }
function toInchesY(py) { return Number(((py / CANVAS_H) * PPT_H).toFixed(3)); }
function toInchesW(pw) { return Number(((pw / CANVAS_W) * PPT_W).toFixed(3)); }
function toInchesH(ph) { return Number(((ph / CANVAS_H) * PPT_H).toFixed(3)); }

function boundInches(px, py, pw, ph) {
  let x = toInchesX(px);
  let y = toInchesY(py);
  x = Math.max(0, Math.min(PPT_W - 0.5, x));
  y = Math.max(0, Math.min(PPT_H - 0.4, y));

  let w = toInchesW(pw);
  let h = toInchesH(ph);
  w = Math.max(0.3, Math.min(PPT_W - x, w));
  h = Math.max(0.2, Math.min(PPT_H - y, h));

  return {
    x: Number(x.toFixed(3)),
    y: Number(y.toFixed(3)),
    w: Number(w.toFixed(3)),
    h: Number(h.toFixed(3))
  };
}

function resolvePptFontSize(el, slideLayout) {
  let fs = Number(el.fontSize) || (el.fontWeight === "bold" ? 28 : 22);
  const text = String(el.text || "").trim();

  // 1. Phonics sound / single keyword / key concept (<= 8 chars, e.g. "n", "nh", "nơ", "nhà")
  if (text && text.length <= 8 && !text.includes("\n") && (slideLayout === "text_image" || slideLayout === "comparison" || slideLayout === "question")) {
    return Math.max(44, Math.min(68, Math.max(fs, 48)));
  }

  // 2. Slide Title or top headline
  if (slideLayout === "title" || (el.fontWeight === "bold" && Number(el.y) < 180 && Number(el.y) !== undefined && (Number(el.h) || 0) <= 140)) {
    return Math.max(34, Math.min(48, fs));
  }

  // 3. Bold subheadings or important cards
  if (el.fontWeight === "bold" || fs >= 24) {
    return Math.max(22, Math.min(32, fs));
  }

  // 4. Regular body and supporting content (never drop below 18pt for classroom visibility)
  return Math.max(18, Math.min(26, fs));
}

function resolvePptImage(projectId, imageUrl, storage) {
  if (!imageUrl || !storage) return null;
  const s = String(imageUrl).trim();
  if (s.startsWith("data:image/")) {
    return { data: s };
  }
  if (path.isAbsolute(s) && fs.existsSync(s)) {
    return { path: s };
  }
  const imgMatch = s.match(/\/api\/teacher\/images\/[^/]+\/([^/?#]+)/);
  if (imgMatch) {
    const local = storage.getImagePath(projectId, imgMatch[1]);
    if (fs.existsSync(local)) return { path: local };
  }
  const pageMatch = s.match(/page_?(\d+)/i);
  if (pageMatch) {
    const local = storage.getPageImagePath(projectId, Number(pageMatch[1]));
    if (fs.existsSync(local)) return { path: local };
  }
  return null;
}

function detectImagePlaceholder(text, projectId, storage) {
  if (!text || typeof text !== "string") return null;
  const clean = text.trim();
  const m = clean.match(/^\[(?:Tranh|Hình|Ảnh|Sơ đồ)\s*(?:SGK\s*)?(?:Trang\s*(\d+))?[:\s-]*([^\]]*)\]$/i);
  if (!m) return null;

  const pageNum = m[1] ? Number(m[1]) : null;
  const desc = (m[2] || m[0]).replace(/^[:\s-]+/, "").trim();

  let realImagePath = null;
  if (pageNum && storage) {
    const pageFile = storage.getPageImagePath(projectId, pageNum);
    if (fs.existsSync(pageFile)) {
      realImagePath = pageFile;
    }
  }

  return {
    isPlaceholder: true,
    pageNumber: pageNum,
    description: desc || "Hình minh họa bài học",
    realImagePath
  };
}

function getTransitionXml(transition) {
  const type = (transition && transition.type) || "none";
  const morphOpt = (transition && transition.morphOption) || "byObject";

  if (type === "fade") {
    return '<p:transition spd="med" advClick="1"><p:fade/></p:transition>';
  }
  if (type === "push") {
    return '<p:transition spd="med" advClick="1"><p:push dir="l"/></p:transition>';
  }
  if (type === "wipe") {
    return '<p:transition spd="med" advClick="1"><p:wipe dir="r"/></p:transition>';
  }
  if (type === "split") {
    return '<p:transition spd="med" advClick="1"><p:split orient="horz" dir="out"/></p:transition>';
  }
  if (type === "reveal") {
    return `
      <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
        <mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">
          <p:transition spd="med" advClick="1"><p14:reveal/></p:transition>
        </mc:Choice>
        <mc:Fallback>
          <p:transition spd="med" advClick="1"><p:fade/></p:transition>
        </mc:Fallback>
      </mc:AlternateContent>`;
  }
  if (type === "cut") {
    return '<p:transition spd="fast" advClick="1"><p:cut/></p:transition>';
  }
  if (type === "morph") {
    return `
      <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
        <mc:Choice xmlns:p160="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p160">
          <p:transition spd="med" advClick="1"><p160:morph option="${morphOpt}"/></p:transition>
        </mc:Choice>
        <mc:Fallback>
          <p:transition spd="med" advClick="1"><p:fade/></p:transition>
        </mc:Fallback>
      </mc:AlternateContent>`;
  }
  return "";
}

function buildAnimationNode(spid, effect, timeIdStart, trigger = "onClick") {
  let tId = timeIdStart;
  const tPar1 = tId++;
  const tPar2 = tId++;
  const tEff = tId++;
  const tVis = tId++;

  const delayVal = trigger === "onClick" ? "indefinite" : (trigger === "withPrev" ? "0" : "500");

  let innerBehaviors = "";
  let presetId = "1";
  let presetSubtype = "0";

  if (effect === "appear") {
    presetId = "1";
    presetSubtype = "0";
    innerBehaviors = `
      <p:set>
        <p:cBhvr>
          <p:cTn id="${tVis}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
          <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:to><p:strVal val="visible"/></p:to>
      </p:set>`;
  } else if (effect === "flyIn") {
    presetId = "2";
    presetSubtype = "4"; // From bottom
    const tMotionX = tId++;
    const tMotionY = tId++;
    innerBehaviors = `
      <p:set>
        <p:cBhvr>
          <p:cTn id="${tVis}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
          <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:to><p:strVal val="visible"/></p:to>
      </p:set>
      <p:anim calcmode="lin" valueType="num">
        <p:cBhvr additive="base">
          <p:cTn id="${tMotionX}" dur="500" fill="hold"/>
          <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
          <p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:tavLst>
          <p:tav tm="0"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav>
          <p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav>
        </p:tavLst>
      </p:anim>
      <p:anim calcmode="lin" valueType="num">
        <p:cBhvr additive="base">
          <p:cTn id="${tMotionY}" dur="500" fill="hold"/>
          <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
          <p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:tavLst>
          <p:tav tm="0"><p:val><p:strVal val="1+#ppt_h/2"/></p:val></p:tav>
          <p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav>
        </p:tavLst>
      </p:anim>`;
  } else if (effect === "fade") {
    presetId = "10";
    presetSubtype = "0";
    const tFade = tId++;
    innerBehaviors = `
      <p:set>
        <p:cBhvr>
          <p:cTn id="${tVis}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
          <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:to><p:strVal val="visible"/></p:to>
      </p:set>
      <p:animEffect transition="in" filter="fade">
        <p:cBhvr>
          <p:cTn id="${tFade}" dur="500"/>
          <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
        </p:cBhvr>
      </p:animEffect>`;
  } else if (effect === "wipe") {
    presetId = "22";
    presetSubtype = "4"; // wipe down
    const tWipe = tId++;
    innerBehaviors = `
      <p:set>
        <p:cBhvr>
          <p:cTn id="${tVis}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
          <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:to><p:strVal val="visible"/></p:to>
      </p:set>
      <p:animEffect transition="in" filter="wipe(down)">
        <p:cBhvr>
          <p:cTn id="${tWipe}" dur="500"/>
          <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
        </p:cBhvr>
      </p:animEffect>`;
  } else if (effect === "zoom") {
    presetId = "58";
    presetSubtype = "0";
    const tScaleW = tId++;
    const tScaleH = tId++;
    const tFade = tId++;
    innerBehaviors = `
      <p:set>
        <p:cBhvr>
          <p:cTn id="${tVis}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
          <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:to><p:strVal val="visible"/></p:to>
      </p:set>
      <p:anim calcmode="lin" valueType="num">
        <p:cBhvr>
          <p:cTn id="${tScaleW}" dur="500" fill="hold"/>
          <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
          <p:attrNameLst><p:attrName>ppt_w</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:tavLst>
          <p:tav tm="0"><p:val><p:strVal val="#ppt_w*0.1"/></p:val></p:tav>
          <p:tav tm="100000"><p:val><p:strVal val="#ppt_w"/></p:val></p:tav>
        </p:tavLst>
      </p:anim>
      <p:anim calcmode="lin" valueType="num">
        <p:cBhvr>
          <p:cTn id="${tScaleH}" dur="500" fill="hold"/>
          <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
          <p:attrNameLst><p:attrName>ppt_h</p:attrName></p:attrNameLst>
        </p:cBhvr>
        <p:tavLst>
          <p:tav tm="0"><p:val><p:strVal val="#ppt_h*0.1"/></p:val></p:tav>
          <p:tav tm="100000"><p:val><p:strVal val="#ppt_h"/></p:val></p:tav>
        </p:tavLst>
      </p:anim>
      <p:animEffect transition="in" filter="fade">
        <p:cBhvr>
          <p:cTn id="${tFade}" dur="500"/>
          <p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>
        </p:cBhvr>
      </p:animEffect>`;
  }

  const xml = `
    <p:par>
      <p:cTn id="${tPar1}" fill="hold">
        <p:stCondLst><p:cond delay="${delayVal}"/></p:stCondLst>
        <p:childTnLst>
          <p:par>
            <p:cTn id="${tPar2}" fill="hold">
              <p:stCondLst><p:cond delay="0"/></p:stCondLst>
              <p:childTnLst>
                <p:par>
                  <p:cTn id="${tEff}" presetID="${presetId}" presetClass="entr" presetSubtype="${presetSubtype}" fill="hold" grpId="0" nodeType="clickEffect">
                    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                    <p:childTnLst>
                      ${innerBehaviors}
                    </p:childTnLst>
                  </p:cTn>
                </p:par>
              </p:childTnLst>
            </p:cTn>
          </p:par>
        </p:childTnLst>
      </p:cTn>
    </p:par>`;

  return { xml, nextTimeId: tId };
}

async function exportSlideDeckPptx(projectId, optionsOrDeckRecord = {}, maybeStorage = null, maybeDb = null) {
  let options = {};
  let directDeckRecord = null;
  if (optionsOrDeckRecord && optionsOrDeckRecord.content) {
    directDeckRecord = optionsOrDeckRecord;
    options = { storage: maybeStorage, db: maybeDb };
  } else {
    options = optionsOrDeckRecord || {};
  }
  const db = options.db || getTeacherDatabase();
  const storage = options.storage || getTeacherStorage();

  const deckRecord = directDeckRecord || options.deckRecord || (typeof db.getSlideDeck === "function" ? db.getSlideDeck(projectId) : null);
  if (!deckRecord || !deckRecord.content || !Array.isArray(deckRecord.content.slides)) {
    throw new Error("Không có dữ liệu bài giảng slide để xuất PowerPoint.");
  }

  // Feature Flag: DESIGN_ENGINE_V2 (Section XXXIII)
  try {
    const {
      isDesignEngineV2Enabled,
      isDesignEngineV2FallbackEnabled,
      isReusableV2Model,
      legacySlideDeckToSlideIntents,
      buildPowerPointModel,
      autoFixDeck,
      renderPowerPointModelToPptx,
      designQa,
      visionReview,
      DESIGN_ENGINE_REVISION
    } = require("../design-engine");

    if (isDesignEngineV2Enabled()) {
      const { getTeacherAiService } = require("./aiService");
      const aiService = options.aiService || getTeacherAiService();
      const project = db.getProject(projectId) || {};
      let model = deckRecord.content && deckRecord.content.v2Model;
      let modelRebuilt = false;
      let modelRebuildReason = null;

      if (model && !isReusableV2Model(model)) {
        modelRebuilt = true;
        modelRebuildReason = "STALE_ENGINE_REVISION";
        console.info(`[DesignEngineV2] Stale v2Model detected (revision=${model.engineRevision}, expected=${DESIGN_ENGINE_REVISION}). Rebuilding model...`, {
          modelRebuilt: true,
          modelRebuildReason: "STALE_ENGINE_REVISION"
        });
        model = null;
      }

      if (!model) {
        const intents = legacySlideDeckToSlideIntents(deckRecord.content, project);
        model = await buildPowerPointModel({
          deckIntent: {
            deckId: projectId,
            topic: project.title || "Bài giảng",
            subject: project.subject,
            grade: project.grade,
            slides: intents
          },
          storage,
          db,
          aiService
        });
      }

      const qaBefore = designQa.runQaOnDeck(model, project.grade || 1);
      const { fixedModel, allPassed } = autoFixDeck(model, project.grade || 1);
      const qaAfter = designQa.runQaOnDeck(fixedModel, project.grade || 1);

      let finalExportModel = fixedModel;

      const filename = `Bai_giang_${Date.now()}.pptx`;
      const targetPath = storage.getArtifactPath(projectId, filename);

      await renderPowerPointModelToPptx(finalExportModel, { outputPath: targetPath });

      // Optional Vision QA loop if ENABLE_VISION_QA === "true" and Aspose rendered images are available
      let visionQaResult = null;
      if (process.env.ENABLE_VISION_QA === "true") {
        try {
          const asposeClient = options.asposeClient || null;
          visionQaResult = await visionReview.runPipeline({
            pptxPath: targetPath,
            slides: finalExportModel.slides,
            grade: project.grade || 1,
            subject: project.subject || "Tiếng Việt",
            asposeClient
          });

          if (visionQaResult && visionQaResult.pipelineExecuted && visionQaResult.slides) {
            finalExportModel = {
              ...finalExportModel,
              slides: visionQaResult.slides
            };
            await renderPowerPointModelToPptx(finalExportModel, { outputPath: targetPath });
          }
        } catch (visionErr) {
          console.warn("[DesignEngineV2] Vision QA pass failed, keeping current PPTX:", visionErr.message);
        }
      }

      const artifactId = db.addArtifact(projectId, options.jobId || "", "pptx", filename, targetPath, deckRecord.revision);
      return {
        artifactId,
        filename,
        localPath: targetPath,
        downloadUrl: `/api/teacher/artifacts/${artifactId}`,
        engineV2: true,
        engineVersion: "v2",
        engineRevision: finalExportModel.engineRevision || DESIGN_ENGINE_REVISION,
        modelRebuilt,
        modelRebuildReason,
        qa: {
          averageScore: qaAfter.averageScore,
          passed: qaAfter.passed,
          status: qaAfter.status,
          visionQa: visionQaResult
        },
        diagnostics: {
          slideCount: finalExportModel.slides.length,
          allPassed,
          initialScore: qaBefore.averageScore,
          finalScore: qaAfter.averageScore,
          modelRebuilt,
          modelRebuildReason,
          model: finalExportModel
        }
      };
    }
  } catch (v2Err) {
    const { isDesignEngineV2FallbackEnabled } = require("../design-engine");
    const fallbackAllowed = isDesignEngineV2FallbackEnabled ? isDesignEngineV2FallbackEnabled() : true;
    if (!fallbackAllowed) {
      console.error("[DesignEngineV2] Pipeline failed and fallback is disabled:", v2Err);
      throw new Error(`[DesignEngineV2] Pipeline failed and fallback is disabled: ${v2Err.message}`);
    }
    console.warn("[DesignEngineV2] Fallback to legacy PPT exporter due to error:", {
      fallbackFromV2: true,
      error: v2Err.stack || v2Err.message
    });
  }

  const slidesData = deckRecord.content.slides;
  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 inches standard 16:9 widescreen

  // Map of slideIndex -> list of element metadata for post-processing
  const slideMeta = [];

  slidesData.forEach((sData, sIdx) => {
    const slide = pptx.addSlide();
    if (sData.notes) {
      slide.addNotes(sData.notes);
    }

    const currentSlideElements = [];

    (sData.elements || []).forEach((el, elIdx) => {
      const bounds = boundInches(el.x, el.y, el.w, el.h);
      const x = bounds.x;
      const y = bounds.y;
      const w = bounds.w;
      const h = bounds.h;

      // Check if text is an image placeholder e.g. [Tranh SGK Trang 44] or [Hình ca nô]
      const placeholder = (el.type === "text" || el.type === "shape") ? detectImagePlaceholder(el.text, projectId, storage) : null;

      if (el.type === "image" || (placeholder && placeholder.realImagePath)) {
        const resolved = (placeholder && placeholder.realImagePath) ? { path: placeholder.realImagePath } : resolvePptImage(projectId, el.imageUrl, storage);
        if (resolved) {
          slide.addImage({ ...resolved, x, y, w, h });
        } else {
          // Render elegant illustration card container
          slide.addShape(pptx.ShapeType.roundRect, {
            x, y, w, h,
            fill: { color: "F8FAFC" },
            line: { color: "3B82F6", width: 1.5 }
          });
          const label = placeholder ? `🖼️ ${placeholder.description}` : `🖼️ [Hình minh họa: ${el.text || 'Bài học'}]`;
          slide.addText(label, {
            x, y, w, h,
            align: "center",
            valign: "middle",
            fontSize: 20,
            bold: true,
            color: "1E3A8A"
          });
        }
      } else if (placeholder) {
        // Styled illustration placeholder card with icon and clear framing
        slide.addShape(pptx.ShapeType.roundRect, {
          x, y, w, h,
          fill: { color: "EFF6FF" },
          line: { color: "60A5FA", width: 1.5 }
        });
        slide.addText(`🖼️ ${placeholder.description}`, {
          x, y, w, h,
          align: "center",
          valign: "middle",
          fontSize: 22,
          bold: true,
          color: "1E40AF"
        });
      } else if (el.type === "text") {
        const cleanColor = (el.fontColor || "1E293B").replace("#", "");
        const fontSize = resolvePptFontSize(el, sData.layout);
        slide.addText(el.text || "", {
          x, y, w, h,
          fontSize,
          bold: el.fontWeight === "bold" || fontSize >= 36,
          color: cleanColor,
          align: el.align || "left",
          valign: "middle"
        });
      } else if (el.type === "shape") {
        let shapeType = pptx.ShapeType.rect;
        if (el.shapeType === "roundRect") shapeType = pptx.ShapeType.roundRect;
        if (el.shapeType === "circle") shapeType = pptx.ShapeType.ellipse;
        if (el.shapeType === "arrow") shapeType = pptx.ShapeType.rightArrow;

        const fillColor = (el.fillColor || "3B82F6").replace("#", "");
        const strokeColor = (el.strokeColor || "1D4ED8").replace("#", "");

        slide.addShape(shapeType, {
          x, y, w, h,
          fill: { color: fillColor },
          line: { color: strokeColor, width: el.strokeWidth || 1 }
        });

        if (el.text) {
          const fontSize = resolvePptFontSize(el, sData.layout);
          slide.addText(el.text, {
            x, y, w, h,
            align: el.align || "center",
            valign: "middle",
            color: el.fontColor ? el.fontColor.replace("#", "") : "FFFFFF",
            fontSize,
            bold: el.fontWeight === "bold" || fontSize >= 36
          });
        }
      } else if (el.type === "table" && Array.isArray(el.tableData)) {
        slide.addTable(el.tableData, {
          x, y, w, h,
          border: { pt: "1", color: "CBD5E1" },
          fill: { color: "F8FAFC" },
          fontSize: 16,
          align: "center"
        });
      } else if (el.type === "chart" && el.chartData) {
        const chartType = el.chartType === "pie" ? pptx.ChartType.pie : (el.chartType === "line" ? pptx.ChartType.line : pptx.ChartType.bar);
        slide.addChart(chartType, el.chartData, { x, y, w, h, showTitle: true });
      } else if (el.type === "latex") {
        slide.addShape(pptx.ShapeType.roundRect, {
          x, y, w, h,
          fill: { color: "F1F5F9" },
          line: { color: "3B82F6", width: 1.5 }
        });
        slide.addText(el.latexCode || el.text || "", {
          x, y, w, h,
          align: "center",
          valign: "middle",
          fontSize: 26,
          bold: true,
          italic: true,
          color: "0F172A"
        });
      }

      const stableId = el.stableId ? (el.stableId.startsWith("!!") ? el.stableId : `!!${el.stableId}`) : (el.animation ? `!!${el.id}` : null);
      currentSlideElements.push({
        elementId: el.id,
        stableId,
        animation: el.animation
      });
    });

    slideMeta.push({
      slideIndex: sIdx + 1,
      transition: sData.transition,
      elements: currentSlideElements
    });
  });

  const rawBuffer = await pptx.write({ outputType: "nodebuffer" });
  const zip = await jszip.loadAsync(rawBuffer);

  // Post-process slide XMLs in the zip
  for (const meta of slideMeta) {
    const filename = `ppt/slides/slide${meta.slideIndex}.xml`;
    const slideFile = zip.file(filename);
    if (!slideFile) continue;

    let xml = await slideFile.async("text");

    // 1. Ensure markup compatibility namespace if needed
    const transXml = getTransitionXml(meta.transition);
    if (transXml.includes("p160:morph")) {
      if (!xml.includes("xmlns:mc=")) {
        xml = xml.replace("<p:sld ", '<p:sld xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ');
      }
      if (!xml.includes("xmlns:p160=")) {
        xml = xml.replace("<p:sld ", '<p:sld xmlns:p160="http://schemas.microsoft.com/office/powerpoint/2015/09/main" ');
      }
      if (!xml.includes("mc:Ignorable=")) {
        xml = xml.replace("<p:sld ", '<p:sld mc:Ignorable="p160" ');
      } else if (!xml.includes("p160")) {
        xml = xml.replace('mc:Ignorable="', 'mc:Ignorable="p160 ');
      }
    } else if (transXml.includes("mc:AlternateContent") && !xml.includes("xmlns:mc=")) {
      xml = xml.replace("<p:sld ", '<p:sld xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ');
    }

    // 2. Inject Transition
    if (transXml) {
      if (xml.includes("</p:clrMapOvr>")) {
        xml = xml.replace("</p:clrMapOvr>", `</p:clrMapOvr>${transXml}`);
      } else if (xml.includes("</p:cSld>")) {
        xml = xml.replace("</p:cSld>", `</p:cSld>${transXml}`);
      }
    }

    // 3. Rename shape names for Morph matching across ALL elements
    meta.elements.forEach((elMeta, elIdx) => {
      const targetSpid = String(elIdx + 2);
      if (elMeta.stableId) {
        const shapeRegex = new RegExp(`(<p:cNvPr id="${targetSpid}" name=")[^"]*(")`);
        xml = xml.replace(shapeRegex, `$1${elMeta.stableId}$2`);
      }
    });

    // 4. Inject Animations
    const animElements = meta.elements.filter(e => e.animation);
    if (animElements.length > 0) {
      let timeId = 3;
      let effectXmls = "";
      let bldListXml = "";

      animElements.forEach((elMeta, idx) => {
        const origIdx = meta.elements.indexOf(elMeta);
        const targetSpid = String((origIdx >= 0 ? origIdx : idx) + 2);

        const { xml: effXml, nextTimeId } = buildAnimationNode(
          targetSpid,
          elMeta.animation.effect || "fade",
          timeId,
          elMeta.animation.trigger || "onClick"
        );
        effectXmls += effXml;
        timeId = nextTimeId;
        bldListXml += `<p:bldP spid="${targetSpid}" grpId="0" animBg="1"/>`;
      });

      const timingXml = `
      <p:timing>
        <p:tnLst>
          <p:par>
            <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
              <p:childTnLst>
                <p:seq concurrent="1" nextAc="seek">
                  <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                    <p:childTnLst>
                      ${effectXmls}
                    </p:childTnLst>
                  </p:cTn>
                  <p:prevCondLst>
                    <p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>
                  </p:prevCondLst>
                  <p:nextCondLst>
                    <p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>
                  </p:nextCondLst>
                </p:seq>
              </p:childTnLst>
            </p:cTn>
          </p:par>
        </p:tnLst>
        <p:bldLst>
          ${bldListXml}
        </p:bldLst>
      </p:timing>`;

      xml = xml.replace("</p:sld>", `${timingXml}</p:sld>`);
    }

    zip.file(filename, xml);
  }

  const finalBuffer = await zip.generateAsync({ type: "nodebuffer" });
  const filename = `Bai_giang_${Date.now()}.pptx`;
  const targetPath = storage.getArtifactPath(projectId, filename);
  fs.writeFileSync(targetPath, finalBuffer);

  const artifactId = db.addArtifact(projectId, options.jobId || "", "pptx", filename, targetPath, deckRecord.revision);
  return {
    artifactId,
    filename,
    localPath: targetPath,
    downloadUrl: `/api/teacher/artifacts/${artifactId}`
  };
}

module.exports = {
  exportSlideDeckPptx,
  exportSlideDeckToPowerPoint: exportSlideDeckPptx,
  toInchesX, toInchesY, toInchesW, toInchesH,
  boundInches,
  resolvePptFontSize,
  detectImagePlaceholder,
  resolvePptImage
};

"use strict";

const pptxgen = require("pptxgenjs");
const jszip = require("jszip");
const fs = require("fs");
const path = require("path");
const { SLIDE_METRICS } = require("../layout/slideMetrics");
const { formatPresenterNotes } = require("./notesRenderer");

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
    presetSubtype = "4";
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

/**
 * Dynamically parse shape nodes (<p:sp>, <p:pic>) from slide OpenXML
 */
function parseShapesFromXml(slideXml) {
  const shapes = [];
  const shapeRegex = /<(?:p:sp|p:pic)[\s\S]*?<\/(?:p:sp|p:pic)>/g;
  let match;
  while ((match = shapeRegex.exec(slideXml)) !== null) {
    const block = match[0];
    const idMatch = block.match(/<p:cNvPr[^>]*\sid="(\d+)"/);
    const nameMatch = block.match(/<p:cNvPr[^>]*\sname="([^"]*)"/);
    const offMatch = block.match(/<a:off[^>]*\sx="(\d+)"[^>]*\sy="(\d+)"/);
    const extMatch = block.match(/<a:ext[^>]*\scx="(\d+)"[^>]*\scy="(\d+)"/);
    const textMatches = block.match(/<a:t>([\s\S]*?)<\/a:t>/g) || [];
    const text = textMatches.map(m => m.replace(/<a:t>|<\/a:t>/g, "")).join(" ");

    if (idMatch) {
      const id = idMatch[1];
      const name = nameMatch ? nameMatch[1] : "";
      const x = offMatch ? Number((Number(offMatch[1]) / 914400).toFixed(3)) : 0;
      const y = offMatch ? Number((Number(offMatch[2]) / 914400).toFixed(3)) : 0;
      const w = extMatch ? Number((Number(extMatch[1]) / 914400).toFixed(3)) : 0;
      const h = extMatch ? Number((Number(extMatch[2]) / 914400).toFixed(3)) : 0;
      shapes.push({ id, name, box: { x, y, width: w, height: h }, text, raw: block });
    }
  }
  return shapes;
}

/**
 * Robust dynamic mapping between slide elements and actual OpenXML shape IDs (spid)
 */
function mapElementsToShapes(elements, shapes) {
  const matched = new Map();
  const usedShapeIds = new Set();

  // Pass 1: Match text elements by text content snippet
  elements.forEach((el, idx) => {
    if (el.type === "text" && el.content) {
      const elTextSnippet = String(el.content).trim().slice(0, 20);
      const cand = shapes.find(s => !usedShapeIds.has(s.id) && s.text && s.text.includes(elTextSnippet));
      if (cand) {
        matched.set(idx, cand.id);
        usedShapeIds.add(cand.id);
      }
    }
  });

  // Pass 2: Match by geometric proximity
  elements.forEach((el, idx) => {
    if (matched.has(idx)) return;
    const b = el.box;
    if (!b) return;

    let bestShape = null;
    let minDistance = Infinity;

    for (const s of shapes) {
      if (usedShapeIds.has(s.id)) continue;
      const dx = Math.abs(s.box.x - b.x);
      const dy = Math.abs(s.box.y - b.y);
      const dw = Math.abs(s.box.width - b.width);
      const dh = Math.abs(s.box.height - b.height);
      const dist = dx + dy + dw + dh;

      if (dist < minDistance && dx < 0.25 && dy < 0.25) {
        minDistance = dist;
        bestShape = s;
      }
    }

    if (bestShape) {
      matched.set(idx, bestShape.id);
      usedShapeIds.add(bestShape.id);
    }
  });

  // Pass 3: Match remaining shapes sequentially
  elements.forEach((el, idx) => {
    if (matched.has(idx)) return;
    const fallback = shapes.find(s => !usedShapeIds.has(s.id));
    if (fallback) {
      matched.set(idx, fallback.id);
      usedShapeIds.add(fallback.id);
    } else {
      matched.set(idx, String(idx + 2));
    }
  });

  return matched;
}

/**
 * Pure PowerPointModel -> PPTX Renderer (Section XVIII)
 */
async function renderPowerPointModelToPptx(model, options = {}) {
  if (!model || !Array.isArray(model.slides)) {
    throw new Error("Invalid PowerPointModel provided to renderer");
  }

  const pptx = new pptxgen();
  // Canonical 16:9 standard layout (10.0 x 5.625 inches in PptxGenJS)
  pptx.layout = "LAYOUT_16x9";

  const slideMeta = [];

  for (let sIdx = 0; sIdx < model.slides.length; sIdx++) {
    const sData = model.slides[sIdx];
    const slide = pptx.addSlide();

    // Background
    if (sData.background && sData.background.color) {
      slide.background = { color: sData.background.color.replace("#", "") };
    }

    // Presenter Notes
    if (sData.notes) {
      slide.addNotes(formatPresenterNotes(sData.notes));
    }

    const currentSlideElements = [];

    for (let elIdx = 0; elIdx < (sData.elements || []).length; elIdx++) {
      const el = sData.elements[elIdx];
      const box = el.box || { x: 0.5, y: 0.5, width: 4, height: 2 };
      const { x, y, width: w, height: h } = box;

      if (el.type === "text") {
        const style = el.style || {};
        slide.addText(String(el.content || ""), {
          x, y, w, h,
          fontFace: style.fontFace || "Segoe UI",
          fontSize: style.fontSize || 24,
          bold: Boolean(style.bold),
          italic: Boolean(style.italic),
          color: (style.fontColor || "0F172A").replace("#", ""),
          align: style.align || "left",
          valign: style.valign || "middle"
        });
      } else if (el.type === "shape") {
        const style = el.style || {};
        let shapeType = pptx.ShapeType.rect;
        if (el.shapeType === "roundRect") shapeType = pptx.ShapeType.roundRect;
        if (el.shapeType === "circle" || el.shapeType === "ellipse") shapeType = pptx.ShapeType.ellipse;
        if (el.shapeType === "arrow") shapeType = pptx.ShapeType.rightArrow;

        slide.addShape(shapeType, {
          x, y, w, h,
          fill: { color: (style.fillColor || "3B82F6").replace("#", "") },
          line: { color: (style.strokeColor || "1D4ED8").replace("#", ""), width: style.strokeWidth || 1 }
        });
      } else if (el.type === "image") {
        if (el.imagePath && fs.existsSync(el.imagePath)) {
          slide.addImage({ path: el.imagePath, x, y, w, h });
        } else if (el.imageUrl && String(el.imageUrl).startsWith("data:")) {
          slide.addImage({ data: el.imageUrl, x, y, w, h });
        } else {
          // Placeholder box
          slide.addShape(pptx.ShapeType.roundRect, {
            x, y, w, h,
            fill: { color: "EFF6FF" },
            line: { color: "3B82F6", width: 1.5 }
          });
          slide.addText("🖼️ [Hình ảnh]", {
            x, y, w, h,
            fontSize: 20,
            bold: true,
            color: "1E3A8A",
            align: "center",
            valign: "middle"
          });
        }
      }

      currentSlideElements.push({
        elementId: el.id,
        stableId: el.stableId || null,
        animation: el.animation || null,
        type: el.type,
        box: el.box || { x: 0.5, y: 0.5, width: 4, height: 2 },
        content: typeof el.content === "string" ? el.content : ""
      });
    }

    slideMeta.push({
      slideIndex: sIdx + 1,
      transition: sData.transition,
      elements: currentSlideElements
    });
  }

  // Write base PPTX
  const rawBuffer = await pptx.write({ outputType: "nodebuffer" });
  const zip = await jszip.loadAsync(rawBuffer);

  // Post-process XML for Morph and Animations
  for (const meta of slideMeta) {
    const filename = `ppt/slides/slide${meta.slideIndex}.xml`;
    const slideFile = zip.file(filename);
    if (!slideFile) continue;

    let xml = await slideFile.async("text");

    // 1. Transition XML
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

    if (transXml) {
      if (xml.includes("</p:clrMapOvr>")) {
        xml = xml.replace("</p:clrMapOvr>", `</p:clrMapOvr>${transXml}`);
      } else if (xml.includes("</p:cSld>")) {
        xml = xml.replace("</p:cSld>", `</p:cSld>${transXml}`);
      }
    }

    // 2. Parse shapes from XML and map dynamically to model elements
    const parsedShapes = parseShapesFromXml(xml);
    const elementToSpidMap = mapElementsToShapes(meta.elements, parsedShapes);

    // 3. Rename shape names to !!stableId for Morph matching across slides
    meta.elements.forEach((elMeta, elIdx) => {
      const targetSpid = elementToSpidMap.get(elIdx) || String(elIdx + 2);
      if (elMeta.stableId) {
        const shapeRegex = new RegExp(`(<p:cNvPr[^>]*\\sid="${targetSpid}"[^>]*\\sname=")[^"]*(")`);
        if (shapeRegex.test(xml)) {
          xml = xml.replace(shapeRegex, `$1${elMeta.stableId}$2`);
        } else {
          const shapeRegex2 = new RegExp(`(<p:cNvPr[^>]*\\sname=")[^"]*("[^>]*\\sid="${targetSpid}")`);
          if (shapeRegex2.test(xml)) {
            xml = xml.replace(shapeRegex2, `$1${elMeta.stableId}$2`);
          }
        }
      }
    });

    // 4. Timing & Animation
    const animElements = meta.elements.filter(e => e.animation);
    if (animElements.length > 0) {
      let timeId = 3;
      let effectXmls = "";
      let bldListXml = "";

      animElements.forEach((elMeta, idx) => {
        const origIdx = meta.elements.indexOf(elMeta);
        const targetSpid = elementToSpidMap.get(origIdx) || String((origIdx >= 0 ? origIdx : idx) + 2);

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

  if (options.outputPath) {
    fs.writeFileSync(options.outputPath, finalBuffer);
  }

  return {
    buffer: finalBuffer,
    slideCount: model.slides.length
  };
}

module.exports = {
  renderPowerPointModelToPptx
};

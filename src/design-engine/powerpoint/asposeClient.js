"use strict";

const fs = require("fs");
const JSZip = require("jszip");
const { logger } = require("../utils/logger");

class AsposeClient {
  constructor(endpoint = "http://127.0.0.1:5218") {
    this.endpoint = endpoint;
    this.fetchImpl = global.fetch;
  }

  async checkHealth(timeoutMs = 800) {
    try {
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), timeoutMs);
      const res = await this.fetchImpl(`${this.endpoint}/health`, { signal: controller.signal });
      clearTimeout(timer);
      if (res.ok) {
        return await res.json();
      }
    } catch (_) {}
    return null;
  }

  async enhancePresentation({ pptxPath, animationPlan = null, morphPlan = null, transitionPlan = null, renderPreview = false } = {}) {
    const health = await this.checkHealth();
    if (!health) {
      logger.info("aspose.service.offline", { message: "Aspose .NET service not active, relying on native PptxGenJS + OpenXML" });
      return {
        success: true,
        outputPath: pptxPath,
        enhanced: false,
        warnings: ["Aspose service offline. Native OpenXML retained."]
      };
    }

    try {
      const res = await this.fetchImpl(`${this.endpoint}/enhance`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ pptxPath, animationPlan, morphPlan, transitionPlan, renderPreview })
      });

      if (res.ok) {
        const data = await res.json();
        return {
          ...data,
          enhanced: Boolean(data && data.enhanced)
        };
      }
    } catch (err) {
      logger.warn("aspose.enhance.failed", { error: err.message });
    }

    return {
      success: true,
      outputPath: pptxPath,
      enhanced: false,
      warnings: ["Enhance request failed, using original presentation."]
    };
  }

  async validatePresentation({ pptxPath } = {}) {
    if (!pptxPath || !fs.existsSync(pptxPath)) {
      return { valid: false, warnings: ["PPTX file path does not exist."] };
    }

    const health = await this.checkHealth();
    if (health) {
      try {
        const res = await this.fetchImpl(`${this.endpoint}/validate`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ pptxPath })
        });
        if (res.ok) {
          return await res.json();
        }
      } catch (err) {
        logger.warn("aspose.validate.failed", { error: err.message });
      }
    }

    // Offline native OOXML validation using JSZip
    try {
      const buf = fs.readFileSync(pptxPath);
      const zip = await JSZip.loadAsync(buf);
      const hasContentTypes = !!zip.file("[Content_Types].xml");
      const hasPresentation = !!zip.file("ppt/presentation.xml");

      if (hasContentTypes && hasPresentation) {
        return { valid: true, warnings: [] };
      }
      return { valid: false, warnings: ["Missing [Content_Types].xml or ppt/presentation.xml"] };
    } catch (err) {
      return { valid: false, warnings: [`Corrupt PPTX archive: ${err.message}`] };
    }
  }

  async renderSlides({ pptxPath, slideIndexes = [0] } = {}) {
    const health = await this.checkHealth();
    if (health) {
      try {
        const res = await this.fetchImpl(`${this.endpoint}/render`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ pptxPath, slideIndexes })
        });
        if (res.ok) {
          const data = await res.json();
          if (data.available === false) {
            return {
              available: false,
              reason: data.reason || "ASPOSE_NOT_AVAILABLE",
              images: slideIndexes.map(idx => ({ slideIndex: idx, path: null, available: false }))
            };
          }
          const realImages = (data.images || []).filter(img => img && img.path && fs.existsSync(img.path));
          return {
            available: realImages.length > 0,
            reason: realImages.length === 0 ? "ASPOSE_NOT_AVAILABLE" : null,
            images: realImages
          };
        }
      } catch (err) {
        logger.warn("aspose.render.failed", { error: err.message });
      }
    }

    return {
      available: false,
      reason: "ASPOSE_NOT_AVAILABLE",
      images: slideIndexes.map(idx => ({
        slideIndex: idx,
        path: null,
        available: false
      }))
    };
  }
}

const defaultAsposeClient = new AsposeClient();

module.exports = {
  AsposeClient,
  asposeClient: defaultAsposeClient
};

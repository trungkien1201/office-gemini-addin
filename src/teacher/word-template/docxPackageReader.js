"use strict";

const crypto = require("crypto");
const JSZip = require("jszip");

const MAX_DOCX_BUFFER_SIZE = 50 * 1024 * 1024; // 50MB
const MAX_DOCUMENT_XML_SIZE = 20 * 1024 * 1024; // 20MB
const MAX_XML_PART_SIZE = 10 * 1024 * 1024; // 10MB per secondary XML part
const MAX_TOTAL_XML_UNCOMPRESSED_BYTES = 60 * 1024 * 1024; // 60MB total
const MAX_ZIP_ENTRIES = 500;

function computeBufferHash(buffer) {
  if (!buffer || !Buffer.isBuffer(buffer)) {
    throw new Error("Invalid buffer provided for hash computation.");
  }
  return crypto.createHash("sha256").update(buffer).digest("hex");
}

function validateZipMagic(buffer) {
  if (!buffer || !Buffer.isBuffer(buffer) || buffer.length < 4) {
    return false;
  }
  return buffer[0] === 0x50 && buffer[1] === 0x4B && buffer[2] === 0x03 && buffer[3] === 0x04;
}

function safeReadXmlPart(zipFile, partName, maxSize, tracker) {
  if (!zipFile) return Promise.resolve("");
  return new Promise((resolve, reject) => {
    let partBytes = 0;
    const chunks = [];
    let aborted = false;

    let stream = null;
    try {
      stream = typeof zipFile.nodeStream === "function" ? zipFile.nodeStream() : null;
    } catch (_) {
      stream = null;
    }

    if (!stream) {
      zipFile.async("text").then((text) => {
        if (text.length > maxSize) {
          const error = new Error(`Phần ${partName} (${Math.round(text.length / (1024 * 1024))}MB) vượt quá giới hạn an toàn cho phép (${Math.round(maxSize / (1024 * 1024))}MB).`);
          error.code = "INVALID_DOCX";
          return reject(error);
        }
        tracker.totalBytes += text.length;
        if (tracker.totalBytes > tracker.maxTotalBytes) {
          const error = new Error(`Tổng dung lượng XML giải nén (${Math.round(tracker.totalBytes / (1024 * 1024))}MB) vượt quá giới hạn an toàn cho phép.`);
          error.code = "INVALID_DOCX";
          return reject(error);
        }
        resolve(text);
      }).catch(reject);
      return;
    }

    stream.on("data", (chunk) => {
      if (aborted) return;
      partBytes += chunk.length;
      if (partBytes > maxSize) {
        aborted = true;
        const error = new Error(`Phần ${partName} (${Math.round(partBytes / (1024 * 1024))}MB) vượt quá giới hạn an toàn cho phép (${Math.round(maxSize / (1024 * 1024))}MB).`);
        error.code = "INVALID_DOCX";
        try { stream.destroy(error); } catch (_) {}
        return reject(error);
      }
      tracker.totalBytes += chunk.length;
      if (tracker.totalBytes > tracker.maxTotalBytes) {
        aborted = true;
        const error = new Error(`Tổng dung lượng XML giải nén (${Math.round(tracker.totalBytes / (1024 * 1024))}MB) vượt quá giới hạn an toàn cho phép.`);
        error.code = "INVALID_DOCX";
        try { stream.destroy(error); } catch (_) {}
        return reject(error);
      }
      chunks.push(chunk);
    });

    stream.on("end", () => {
      if (!aborted) {
        resolve(Buffer.concat(chunks).toString("utf8"));
      }
    });

    stream.on("error", (err) => {
      if (!aborted) {
        reject(err);
      }
    });
  });
}

/**
 * Reads and validates a Word DOCX package from a Buffer.
 * Preserves the original buffer and returns inventory & XML parts.
 */
async function readDocxPackage(buffer, options = {}) {
  if (!buffer || !Buffer.isBuffer(buffer) || buffer.length === 0) {
    const error = new Error("Tệp Word (.docx) không hợp lệ hoặc dữ liệu trống.");
    error.code = "INVALID_DOCX";
    throw error;
  }

  const maxSize = options.maxBufferSize || MAX_DOCX_BUFFER_SIZE;
  if (buffer.length > maxSize) {
    const error = new Error(`Dung lượng tệp DOCX (${Math.round(buffer.length / (1024 * 1024))}MB) vượt quá giới hạn cho phép (50MB).`);
    error.code = "INVALID_DOCX";
    throw error;
  }

  if (!validateZipMagic(buffer)) {
    const error = new Error("Tệp không phải là định dạng nén ZIP/DOCX hợp lệ (thiếu chữ ký ZIP 50 4B 03 04).");
    error.code = "INVALID_DOCX";
    throw error;
  }

  const fileHash = computeBufferHash(buffer);

  let zip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch (err) {
    const error = new Error(`Không thể giải nén cấu trúc tệp Word DOCX: ${err.message}`);
    error.code = "INVALID_DOCX";
    throw error;
  }

  const fileNames = Object.keys(zip.files);
  const maxEntries = options.maxEntries || MAX_ZIP_ENTRIES;
  if (fileNames.length > maxEntries) {
    const error = new Error(`Tệp DOCX chứa quá nhiều tệp con (${fileNames.length} > ${maxEntries}).`);
    error.code = "INVALID_DOCX";
    throw error;
  }

  // Zip Slip & traversal check
  for (const filename of fileNames) {
    if (filename.includes("..") || filename.startsWith("/") || filename.startsWith("\\")) {
      const error = new Error("Tệp DOCX chứa đường dẫn nén không an toàn (Zip Slip).");
      error.code = "INVALID_DOCX";
      throw error;
    }
  }

  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    const error = new Error("Tệp DOCX không hợp lệ: thiếu phần nội dung chính word/document.xml.");
    error.code = "DOCUMENT_XML_MISSING";
    throw error;
  }

  const tracker = {
    totalBytes: 0,
    maxTotalBytes: options.maxTotalXmlBytes || MAX_TOTAL_XML_UNCOMPRESSED_BYTES
  };

  const maxDocXmlSize = options.maxDocumentXmlSize || MAX_DOCUMENT_XML_SIZE;
  const maxPartSize = options.maxXmlPartSize || MAX_XML_PART_SIZE;

  const documentXml = await safeReadXmlPart(docFile, "word/document.xml", maxDocXmlSize, tracker);

  // Secondary XML parts
  const stylesXml = await safeReadXmlPart(zip.file("word/styles.xml"), "word/styles.xml", maxPartSize, tracker);
  const numberingXml = await safeReadXmlPart(zip.file("word/numbering.xml"), "word/numbering.xml", maxPartSize, tracker);
  const settingsXml = await safeReadXmlPart(zip.file("word/settings.xml"), "word/settings.xml", maxPartSize, tracker);
  const contentTypesXml = await safeReadXmlPart(zip.file("[Content_Types].xml"), "[Content_Types].xml", maxPartSize, tracker);
  const documentRelsXml = await safeReadXmlPart(zip.file("word/_rels/document.xml.rels"), "word/_rels/document.xml.rels", maxPartSize, tracker);

  // Headers, footers, themes, media
  const headers = [];
  const footers = [];
  const themes = [];
  const media = [];

  for (const name of fileNames) {
    if (/^word\/header\d*\.xml$/i.test(name)) {
      const xml = await safeReadXmlPart(zip.file(name), name, maxPartSize, tracker);
      headers.push({ name, xml });
    } else if (/^word\/footer\d*\.xml$/i.test(name)) {
      const xml = await safeReadXmlPart(zip.file(name), name, maxPartSize, tracker);
      footers.push({ name, xml });
    } else if (/^word\/theme\/theme\d*\.xml$/i.test(name)) {
      const xml = await safeReadXmlPart(zip.file(name), name, maxPartSize, tracker);
      themes.push({ name, xml });
    } else if (/^word\/media\//i.test(name)) {
      media.push({ name });
    }
  }

  return {
    fileHash,
    fileSizeBytes: buffer.length,
    documentXml,
    stylesXml,
    numberingXml,
    settingsXml,
    contentTypesXml,
    documentRelsXml,
    headers,
    footers,
    themes,
    media,
    allEntries: fileNames
  };
}

/**
 * Returns read-only package inventory without loading all XML contents.
 * Enforces the exact same buffer size, entry count, and Zip Slip safety bounds.
 */
async function inventoryDocxPackage(buffer, options = {}) {
  if (!buffer || !Buffer.isBuffer(buffer) || buffer.length === 0) {
    const error = new Error("Tệp Word (.docx) không hợp lệ hoặc dữ liệu trống.");
    error.code = "INVALID_DOCX";
    throw error;
  }

  const maxSize = options.maxBufferSize || MAX_DOCX_BUFFER_SIZE;
  if (buffer.length > maxSize) {
    const error = new Error(`Dung lượng tệp DOCX (${Math.round(buffer.length / (1024 * 1024))}MB) vượt quá giới hạn cho phép (50MB).`);
    error.code = "INVALID_DOCX";
    throw error;
  }

  if (!validateZipMagic(buffer)) {
    const error = new Error("Tệp không có chữ ký ZIP hợp lệ.");
    error.code = "INVALID_DOCX";
    throw error;
  }

  const fileHash = computeBufferHash(buffer);
  let zip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch (err) {
    const error = new Error(`Không thể giải nén cấu trúc tệp Word DOCX: ${err.message}`);
    error.code = "INVALID_DOCX";
    throw error;
  }

  const entries = Object.keys(zip.files);
  const maxEntries = options.maxEntries || MAX_ZIP_ENTRIES;
  if (entries.length > maxEntries) {
    const error = new Error(`Tệp DOCX chứa quá nhiều tệp con (${entries.length} > ${maxEntries}).`);
    error.code = "INVALID_DOCX";
    throw error;
  }

  for (const filename of entries) {
    if (filename.includes("..") || filename.startsWith("/") || filename.startsWith("\\")) {
      const error = new Error("Tệp DOCX chứa đường dẫn nén không an toàn (Zip Slip).");
      error.code = "INVALID_DOCX";
      throw error;
    }
  }

  const hasDocumentXml = Boolean(zip.file("word/document.xml"));
  const hasStyles = Boolean(zip.file("word/styles.xml"));
  const hasNumbering = Boolean(zip.file("word/numbering.xml"));
  const headerCount = entries.filter(e => /^word\/header\d*\.xml$/i.test(e)).length;
  const footerCount = entries.filter(e => /^word\/footer\d*\.xml$/i.test(e)).length;
  const mediaCount = entries.filter(e => /^word\/media\//i.test(e)).length;

  return {
    fileHash,
    fileSizeBytes: buffer.length,
    entryCount: entries.length,
    entries,
    hasDocumentXml,
    hasStyles,
    hasNumbering,
    headerCount,
    footerCount,
    mediaCount
  };
}

module.exports = {
  MAX_DOCX_BUFFER_SIZE,
  MAX_DOCUMENT_XML_SIZE,
  MAX_XML_PART_SIZE,
  MAX_TOTAL_XML_UNCOMPRESSED_BYTES,
  MAX_ZIP_ENTRIES,
  computeBufferHash,
  validateZipMagic,
  readDocxPackage,
  inventoryDocxPackage
};

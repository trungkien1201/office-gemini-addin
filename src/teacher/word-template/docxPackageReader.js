"use strict";

const crypto = require("crypto");
const JSZip = require("jszip");

const MAX_DOCX_BUFFER_SIZE = 50 * 1024 * 1024; // 50MB
const MAX_DOCUMENT_XML_SIZE = 20 * 1024 * 1024; // 20MB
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

  const documentXml = await docFile.async("text");
  const maxDocXmlSize = options.maxDocumentXmlSize || MAX_DOCUMENT_XML_SIZE;
  if (documentXml.length > maxDocXmlSize) {
    const error = new Error("Phần word/document.xml vượt quá giới hạn an toàn cho phép (20MB).");
    error.code = "INVALID_DOCX";
    throw error;
  }

  // Optional parts
  const stylesFile = zip.file("word/styles.xml");
  const stylesXml = stylesFile ? await stylesFile.async("text") : "";

  const numberingFile = zip.file("word/numbering.xml");
  const numberingXml = numberingFile ? await numberingFile.async("text") : "";

  const settingsFile = zip.file("word/settings.xml");
  const settingsXml = settingsFile ? await settingsFile.async("text") : "";

  const contentTypesFile = zip.file("[Content_Types].xml");
  const contentTypesXml = contentTypesFile ? await contentTypesFile.async("text") : "";

  const relsFile = zip.file("word/_rels/document.xml.rels");
  const documentRelsXml = relsFile ? await relsFile.async("text") : "";

  // Headers and footers
  const headers = [];
  const footers = [];
  const themes = [];
  const media = [];

  for (const name of fileNames) {
    if (/^word\/header\d*\.xml$/i.test(name)) {
      const xml = await zip.file(name).async("text");
      headers.push({ name, xml });
    } else if (/^word\/footer\d*\.xml$/i.test(name)) {
      const xml = await zip.file(name).async("text");
      footers.push({ name, xml });
    } else if (/^word\/theme\/theme\d*\.xml$/i.test(name)) {
      const xml = await zip.file(name).async("text");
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
 */
async function inventoryDocxPackage(buffer) {
  if (!buffer || !Buffer.isBuffer(buffer)) {
    throw new Error("Invalid buffer provided.");
  }
  if (!validateZipMagic(buffer)) {
    const error = new Error("Tệp không có chữ ký ZIP hợp lệ.");
    error.code = "INVALID_DOCX";
    throw error;
  }
  const fileHash = computeBufferHash(buffer);
  const zip = await JSZip.loadAsync(buffer);
  const entries = Object.keys(zip.files);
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
  MAX_ZIP_ENTRIES,
  computeBufferHash,
  validateZipMagic,
  readDocxPackage,
  inventoryDocxPackage
};

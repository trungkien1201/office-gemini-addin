"use strict";

const fs = require("fs");
const path = require("path");
const os = require("os");
const { slugifyVietnamese, sanitizeUploadFilename } = require("./utils");

function getStorageRoot() {
  const localAppData = process.env.LOCALAPPDATA;
  if (localAppData) {
    return path.join(localAppData, "OfficeGemini", "Teacher");
  }
  return path.join(os.homedir(), ".officegemini", "teacher");
}

class TeacherStorage {
  constructor(customRoot) {
    this.root = customRoot || getStorageRoot();
    this.paths = Object.freeze({
      root: this.root,
      db: path.join(this.root, "db"),
      dbFile: path.join(this.root, "db", "teacher.db"),
      sources: path.join(this.root, "sources"),
      pages: path.join(this.root, "pages"),
      artifacts: path.join(this.root, "artifacts"),
      templates: path.join(this.root, "templates"),
      images: path.join(this.root, "images"),
      temp: path.join(this.root, "temp"),
      textbooks: path.join(this.root, "textbooks"),
      schedules: path.join(this.root, "schedules"),
      lessonPlans: path.join(this.root, "lesson-plans"),
      weekExports: path.join(this.root, "week-exports")
    });
    this.ensureDirectories();
  }

  get baseDir() {
    return this.root;
  }

  ensureDirectories() {
    for (const key of Object.keys(this.paths)) {
      if (key !== "dbFile") {
        fs.mkdirSync(this.paths[key], { recursive: true });
      }
    }
  }

  getSourcePath(projectId, filename) {
    const projectDir = path.join(this.paths.sources, String(projectId));
    fs.mkdirSync(projectDir, { recursive: true });
    return path.join(projectDir, filename);
  }

  getPageImagePath(projectId, pageIndex) {
    const pageDir = path.join(this.paths.pages, String(projectId));
    fs.mkdirSync(pageDir, { recursive: true });
    return path.join(pageDir, `page_${pageIndex}.png`);
  }

  getArtifactPath(projectId, filename) {
    const artifactDir = path.join(this.paths.artifacts, String(projectId));
    fs.mkdirSync(artifactDir, { recursive: true });
    return path.join(artifactDir, filename);
  }

  getImagePath(projectId, filename) {
    const imgDir = path.join(this.paths.images, String(projectId));
    fs.mkdirSync(imgDir, { recursive: true });
    return path.join(imgDir, filename);
  }

  getTemplatePath(filename) {
    const safeFile = sanitizeUploadFilename(filename, [".docx"]);
    const target = path.resolve(this.paths.templates, safeFile);
    if (!target.startsWith(path.resolve(this.paths.templates))) {
      throw new Error("Phát hiện đường dẫn không an toàn (path traversal).");
    }
    return target;
  }

  getTextbookPath(seriesSlug, grade, subject, filename) {
    const safeSeries = slugifyVietnamese(seriesSlug || "common");
    const safeGrade = `grade-${grade || 1}`;
    const safeSubject = slugifyVietnamese(subject || "general");
    const safeFile = sanitizeUploadFilename(filename, [".pdf"]);
    const dir = path.join(this.paths.textbooks, safeSeries, safeGrade, safeSubject);
    fs.mkdirSync(dir, { recursive: true });
    const target = path.resolve(dir, safeFile);
    if (!target.startsWith(path.resolve(this.paths.textbooks))) {
      throw new Error("Phát hiện đường dẫn không an toàn (path traversal).");
    }
    return target;
  }

  saveTextbookFile(filename, buffer) {
    const safeFile = sanitizeUploadFilename(filename, [".pdf"]);
    const target = path.join(this.paths.textbooks, safeFile);
    fs.writeFileSync(target, buffer);
    return {
      relativePath: path.relative(this.root, target),
      absolutePath: target,
      filename: safeFile
    };
  }

  getTextbookPagesDir(textbookId, ensureExists = true) {
    const safeId = String(textbookId).replace(/[^a-zA-Z0-9_-]/g, "");
    const dir = path.join(this.paths.pages, "textbooks", safeId);
    if (ensureExists) {
      fs.mkdirSync(dir, { recursive: true });
    }
    return dir;
  }

  getTextbookPageImagePath(textbookId, pageNumber) {
    const dir = this.getTextbookPagesDir(textbookId);
    return path.join(dir, `page_${pageNumber}.png`);
  }

  getSchedulePath(filename) {
    const safeFile = sanitizeUploadFilename(filename, [".docx", ".pdf"]);
    const target = path.resolve(this.paths.schedules, safeFile);
    if (!target.startsWith(path.resolve(this.paths.schedules))) {
      throw new Error("Phát hiện đường dẫn không an toàn (path traversal).");
    }
    return target;
  }

  saveScheduleFile(filename, buffer) {
    const safeFile = sanitizeUploadFilename(filename, [".docx", ".pdf"]);
    const target = path.join(this.paths.schedules, safeFile);
    fs.writeFileSync(target, buffer);
    return {
      relativePath: path.relative(this.root, target),
      absolutePath: target,
      filename: safeFile
    };
  }

  getSubjectTemplatePath(subject, filename) {
    const safeSub = slugifyVietnamese(subject || "general");
    const safeFile = sanitizeUploadFilename(filename, [".docx"]);
    const dir = path.join(this.paths.templates, safeSub);
    fs.mkdirSync(dir, { recursive: true });
    const target = path.resolve(dir, safeFile);
    if (!target.startsWith(path.resolve(this.paths.templates))) {
      throw new Error("Phát hiện đường dẫn không an toàn (path traversal).");
    }
    return target;
  }

  saveSubjectTemplateFile(subject, filename, buffer) {
    const target = this.getSubjectTemplatePath(subject, filename);
    fs.writeFileSync(target, buffer);
    return {
      relativePath: path.relative(this.root, target),
      absolutePath: target,
      filename: path.basename(target)
    };
  }

  getGeneratedLessonPlanPath(filename) {
    const safeFile = sanitizeUploadFilename(filename, [".docx", ".json"]);
    return path.join(this.paths.lessonPlans, safeFile);
  }

  saveRenderedDocx(filename, buffer) {
    const safeFile = sanitizeUploadFilename(filename, [".docx"]);
    const target = path.join(this.paths.lessonPlans, safeFile);
    fs.writeFileSync(target, buffer);
    return {
      relativePath: path.relative(this.root, target),
      absolutePath: target,
      filename: safeFile
    };
  }

  getWeekExportPath(filename) {
    const safeFile = sanitizeUploadFilename(filename, [".zip"]);
    return path.join(this.paths.weekExports, safeFile);
  }

  saveWeekExportZip(filename, buffer) {
    const safeFile = sanitizeUploadFilename(filename, [".zip"]);
    const target = path.join(this.paths.weekExports, safeFile);
    fs.writeFileSync(target, buffer);
    return {
      relativePath: path.relative(this.root, target),
      absolutePath: target,
      filename: safeFile
    };
  }
}

let defaultStorage = null;
function getTeacherStorage() {
  if (!defaultStorage) {
    defaultStorage = new TeacherStorage();
  }
  return defaultStorage;
}

module.exports = { TeacherStorage, getTeacherStorage, getStorageRoot };

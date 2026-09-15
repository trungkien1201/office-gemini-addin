"use strict";

const fs = require("fs");
const path = require("path");
const os = require("os");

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
      lessonPlans: path.join(this.root, "lesson-plans")
    });
    this.ensureDirectories();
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
    return path.join(this.paths.templates, filename);
  }

  getTextbookPath(seriesSlug, grade, subject, filename) {
    const safeSeries = String(seriesSlug || "common").replace(/[^a-zA-Z0-9_-]/g, "_");
    const safeGrade = `grade-${grade || 1}`;
    const safeSubject = String(subject || "general").replace(/[^a-zA-Z0-9_-]/g, "_");
    const dir = path.join(this.paths.textbooks, safeSeries, safeGrade, safeSubject);
    fs.mkdirSync(dir, { recursive: true });
    return path.join(dir, filename);
  }

  getTextbookPageImagePath(textbookId, pageNumber) {
    const dir = path.join(this.paths.pages, "textbooks", String(textbookId));
    fs.mkdirSync(dir, { recursive: true });
    return path.join(dir, `page_${pageNumber}.png`);
  }

  getSchedulePath(filename) {
    return path.join(this.paths.schedules, filename);
  }

  getSubjectTemplatePath(subject, filename) {
    const safeSub = String(subject || "general").replace(/[^a-zA-Z0-9_-]/g, "_");
    const dir = path.join(this.paths.templates, safeSub);
    fs.mkdirSync(dir, { recursive: true });
    return path.join(dir, filename);
  }

  getGeneratedLessonPlanPath(filename) {
    return path.join(this.paths.lessonPlans, filename);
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

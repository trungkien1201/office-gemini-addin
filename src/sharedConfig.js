"use strict";

const fs = require("fs");
const path = require("path");
const os = require("os");

function getSharedConfigPath() {
  const customDir = process.env.OFFICE_GEMINI_CONFIG_DIR;
  if (customDir) {
    if (!fs.existsSync(customDir)) {
      try { fs.mkdirSync(customDir, { recursive: true }); } catch (_) {}
    }
    return path.join(customDir, "shared_ai_config.json");
  }
  const localAppData = process.env.LOCALAPPDATA || path.join(os.homedir(), "AppData", "Local");
  const dir = path.join(localAppData, "OfficeGemini");
  if (!fs.existsSync(dir)) {
    try { fs.mkdirSync(dir, { recursive: true }); } catch (_) {}
  }
  return path.join(dir, "shared_ai_config.json");
}

const DEFAULT_SHARED_CONFIG = {
  provider: "9router",
  apiKey: process.env.NINE_ROUTER_API_KEY || "",
  googleModel: "gemini-2.5-flash",
  routerModel: "ag/gemini-3.8-flash-high",
  temperature: 0.1,
  theme: "dark"
};

function readSharedConfig() {
  try {
    const p = getSharedConfigPath();
    if (fs.existsSync(p)) {
      const data = JSON.parse(fs.readFileSync(p, "utf8"));
      return Object.assign({}, DEFAULT_SHARED_CONFIG, data);
    }
  } catch (_) {}
  return Object.assign({}, DEFAULT_SHARED_CONFIG);
}

function writeSharedConfig(config) {
  try {
    const current = readSharedConfig();
    const updated = Object.assign({}, current, config);
    const p = getSharedConfigPath();
    fs.writeFileSync(p, JSON.stringify(updated, null, 2), "utf8");
    return updated;
  } catch (e) {
    console.error("Error writing shared config:", e);
    return Object.assign({}, DEFAULT_SHARED_CONFIG, config);
  }
}

module.exports = {
  getSharedConfigPath,
  readSharedConfig,
  writeSharedConfig,
  DEFAULT_SHARED_CONFIG
};

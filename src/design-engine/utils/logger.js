"use strict";

/**
 * Structured logger for Design Engine
 * Strictly sanitizes sensitive data (API keys, tokens, auth headers).
 */

const SENSITIVE_KEY_REGEX = /(key|token|secret|auth|password|credential)/i;
const API_KEY_VALUE_REGEX = /(sk-[a-zA-Z0-9_-]{8,}|AIzaSy[a-zA-Z0-9_-]{20,})/g;

function sanitizeValue(value) {
  if (typeof value === "string") {
    return value.replace(API_KEY_VALUE_REGEX, (match) => {
      return match.slice(0, 4) + "..." + match.slice(-3);
    });
  }
  if (Array.isArray(value)) {
    return value.map(sanitizeValue);
  }
  if (value && typeof value === "object") {
    const clean = {};
    for (const [k, v] of Object.entries(value)) {
      if (SENSITIVE_KEY_REGEX.test(k) && typeof v === "string") {
        clean[k] = v ? `${v.slice(0, 4)}***${v.slice(-3)}` : "";
      } else {
        clean[k] = sanitizeValue(v);
      }
    }
    return clean;
  }
  return value;
}

class DesignEngineLogger {
  constructor(options = {}) {
    this.silent = Boolean(options.silent);
    this.logs = [];
    this.maxLogs = options.maxLogs || 500;
  }

  log(level, event, data = {}) {
    const entry = {
      timestamp: new Date().toISOString(),
      level,
      event,
      ...sanitizeValue(data)
    };

    this.logs.push(entry);
    if (this.logs.length > this.maxLogs) {
      this.logs.shift();
    }

    if (!this.silent) {
      const msg = `[DesignEngine] [${level.toUpperCase()}] ${event} ${JSON.stringify(sanitizeValue(data))}`;
      if (level === "error") {
        console.error(msg);
      } else if (level === "warn") {
        console.warn(msg);
      } else {
        console.log(msg);
      }
    }

    return entry;
  }

  info(event, data) {
    return this.log("info", event, data);
  }

  warn(event, data) {
    return this.log("warn", event, data);
  }

  error(event, data) {
    return this.log("error", event, data);
  }

  getEntries() {
    return [...this.logs];
  }

  clear() {
    this.logs = [];
  }
}

const defaultLogger = new DesignEngineLogger();

module.exports = {
  DesignEngineLogger,
  logger: defaultLogger,
  sanitizeValue
};

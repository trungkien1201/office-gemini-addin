"use strict";

/**
 * Design Engine Configuration & Feature Flag
 */

let runtimeFlagOverride = null;

function isDesignEngineV2Enabled() {
  if (runtimeFlagOverride !== null) {
    return runtimeFlagOverride;
  }
  const envVal = process.env.DESIGN_ENGINE_V2;
  if (envVal !== undefined) {
    return envVal === "true" || envVal === "1";
  }
  // Check sharedConfig if available
  try {
    const { readSharedConfig } = require("../sharedConfig");
    const shared = readSharedConfig();
    if (shared.designEngineV2 !== undefined) {
      return Boolean(shared.designEngineV2);
    }
  } catch (_) {}

  return false;
}

function setDesignEngineV2Override(value) {
  if (value === null || value === undefined) {
    runtimeFlagOverride = null;
  } else {
    runtimeFlagOverride = Boolean(value);
  }
}

function isDesignEngineV2FallbackEnabled() {
  const envVal = process.env.DESIGN_ENGINE_V2_FALLBACK;
  if (envVal !== undefined) {
    return envVal === "true" || envVal === "1";
  }
  try {
    const { readSharedConfig } = require("../sharedConfig");
    const shared = readSharedConfig();
    if (shared.designEngineV2Fallback !== undefined) {
      return Boolean(shared.designEngineV2Fallback);
    }
  } catch (_) {}
  return true;
}

module.exports = {
  isDesignEngineV2Enabled,
  setDesignEngineV2Override,
  isDesignEngineV2FallbackEnabled
};

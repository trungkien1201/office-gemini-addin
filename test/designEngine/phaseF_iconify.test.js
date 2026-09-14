"use strict";

const { test } = require("node:test");
const assert = require("node:assert/strict");
const { IconProvider, iconProvider } = require("../../src/design-engine/visuals/iconProvider");

test("Phase F: Real Iconify multi-family, concept search, and theme recolor", () => {
  const provider = new IconProvider();

  // 1. Concept search
  const bookIcon = provider.searchIcon({ concept: "sach" });
  assert.equal(bookIcon.name, "book-open");
  assert.equal(bookIcon.family, "lucide");

  const goalIcon = provider.searchIcon({ concept: "muctieu" });
  assert.equal(goalIcon.name, "target");

  // 2. Multi-family search and SVG generation
  // Lucide
  const lucideSvg = provider.getSvg({ icon: "star", family: "lucide", color: "#F59E0B", size: 32 });
  assert.match(lucideSvg, /<svg xmlns="http:\/\/www.w3.org\/2000\/svg"/);
  assert.match(lucideSvg, /#F59E0B/);
  assert.match(lucideSvg, /width="32"/);

  // Tabler
  const tablerSvg = provider.getSvg({ icon: "award", family: "tabler", color: "#10B981", size: 40 });
  assert.match(tablerSvg, /#10B981/);
  assert.match(tablerSvg, /width="40"/);

  // Phosphor
  const phSvg = provider.getSvg({ icon: "heart", family: "phosphor", color: "#EF4444", size: 24 });
  assert.match(phSvg, /#EF4444/);
  assert.match(phSvg, /width="24"/);

  // 3. Fallback to builtin for unknown icons
  const fallbackSvg = provider.getSvg({ icon: "unknown-never-exists-1234", color: "#000000" });
  assert.match(fallbackSvg, /<svg/);
  assert.match(fallbackSvg, /#000000/);

  // 4. Asset generation with caching
  const asset = provider.getIconAsset("star", { family: "lucide", color: "#2563EB", size: 64 });
  assert.equal(asset.type, "icon");
  assert.equal(asset.family, "lucide");
  assert.equal(asset.source, "iconify");
  assert.ok(asset.path);
  assert.match(asset.svgContent, /#2563EB/);

  // Repeat should hit cache
  const cachedAsset = provider.getIconAsset("star", { family: "lucide", color: "#2563EB", size: 64 });
  assert.equal(cachedAsset.path, asset.path);
});

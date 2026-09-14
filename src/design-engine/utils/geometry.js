"use strict";

/**
 * Geometric utility functions for 2D bounding boxes in inches
 */

function createBox(x, y, width, height) {
  return {
    x: Number(Number(x).toFixed(3)),
    y: Number(Number(y).toFixed(3)),
    width: Number(Number(width).toFixed(3)),
    height: Number(Number(height).toFixed(3))
  };
}

function getRight(box) {
  return Number((box.x + box.width).toFixed(3));
}

function getBottom(box) {
  return Number((box.y + box.height).toFixed(3));
}

function getCenterX(box) {
  return Number((box.x + box.width / 2).toFixed(3));
}

function getCenterY(box) {
  return Number((box.y + box.height / 2).toFixed(3));
}

/**
 * Check if two boxes intersect with an optional tolerance
 */
function boxesIntersect(b1, b2, tolerance = 0.01) {
  return !(
    b2.x >= getRight(b1) - tolerance ||
    getRight(b2) <= b1.x + tolerance ||
    b2.y >= getBottom(b1) - tolerance ||
    getBottom(b2) <= b1.y + tolerance
  );
}

/**
 * Compute intersection rectangle of two boxes, or null if no intersection
 */
function computeIntersection(b1, b2) {
  const x = Math.max(b1.x, b2.x);
  const y = Math.max(b1.y, b2.y);
  const right = Math.min(getRight(b1), getRight(b2));
  const bottom = Math.min(getBottom(b1), getBottom(b2));

  if (right <= x || bottom <= y) return null;
  return createBox(x, y, right - x, bottom - y);
}

/**
 * Check if outer box completely contains inner box
 */
function containsBox(outer, inner, tolerance = 0.005) {
  return (
    inner.x >= outer.x - tolerance &&
    inner.y >= outer.y - tolerance &&
    getRight(inner) <= getRight(outer) + tolerance &&
    getBottom(inner) <= getBottom(outer) + tolerance
  );
}

module.exports = {
  createBox,
  getRight,
  getBottom,
  getCenterX,
  getCenterY,
  boxesIntersect,
  computeIntersection,
  containsBox
};

"use strict";

/**
 * Verifies that the sum of activity duration minutes exactly matches totalDurationMinutes.
 */
function verifyDurationSum(activities = [], totalDurationMinutes = 35) {
  if (!Array.isArray(activities) || activities.length === 0) {
    return {
      isValid: false,
      sum: 0,
      expected: totalDurationMinutes,
      diff: -totalDurationMinutes
    };
  }

  const sum = activities.reduce((acc, act) => {
    const d = act && typeof act === "object" ? Number(act.durationMinutes || act.duration_minutes || act.duration || 0) : 0;
    return acc + (Number.isFinite(d) ? d : 0);
  }, 0);

  return {
    isValid: sum === totalDurationMinutes,
    sum,
    expected: totalDurationMinutes,
    diff: sum - totalDurationMinutes
  };
}

/**
 * Plans phase durations based on subject profile and target total duration.
 * Strictly guarantees sum(durations) === totalDurationMinutes.
 */
function planActivityDurations({ totalDurationMinutes = 35, subjectProfile = null, count = 4 } = {}) {
  const targetTotal = Math.max(15, Number(totalDurationMinutes) || 35);

  let baseDurations = [];
  if (subjectProfile && Array.isArray(subjectProfile.phases) && subjectProfile.phases.length > 0) {
    baseDurations = subjectProfile.phases.map(p => p.defaultDurationMinutes || 10);
  } else {
    // Default 4 phases: 5, 12, 13, 5
    baseDurations = [5, 12, 13, 5];
  }

  // Adjust count if caller asked for different number of activities
  if (count && count !== baseDurations.length) {
    if (count < baseDurations.length) {
      baseDurations = baseDurations.slice(0, count);
    } else {
      while (baseDurations.length < count) {
        baseDurations.push(5);
      }
    }
  }

  const baseSum = baseDurations.reduce((a, b) => a + b, 0);
  if (baseSum === targetTotal) {
    return [...baseDurations];
  }

  // Scale proportionally and round
  const scaled = baseDurations.map(d => Math.max(1, Math.round((d / baseSum) * targetTotal)));
  let currentSum = scaled.reduce((a, b) => a + b, 0);
  let diff = targetTotal - currentSum;

  if (diff !== 0) {
    // Add/subtract remainder to the largest duration
    let maxIdx = 0;
    for (let i = 1; i < scaled.length; i++) {
      if (scaled[i] > scaled[maxIdx]) {
        maxIdx = i;
      }
    }
    scaled[maxIdx] += diff;
    if (scaled[maxIdx] < 1) {
      scaled[maxIdx] = 1;
    }
  }

  return scaled;
}

/**
 * Adjusts an array of activities so their durationMinutes strictly sum to totalDurationMinutes.
 * Returns a cloned array with updated durationMinutes.
 */
function adjustActivityDurations(activities = [], totalDurationMinutes = 35) {
  if (!Array.isArray(activities) || activities.length === 0) return [];
  const targetTotal = Math.max(15, Number(totalDurationMinutes) || 35);

  const cloned = activities.map(a => (a && typeof a === "object" ? { ...a } : {}));
  const initialSum = cloned.reduce((acc, a) => acc + (Number(a.durationMinutes) || 0), 0);

  if (initialSum === targetTotal) {
    return cloned;
  }

  if (initialSum === 0) {
    const planned = planActivityDurations({ totalDurationMinutes: targetTotal, count: cloned.length });
    for (let i = 0; i < cloned.length; i++) {
      cloned[i].durationMinutes = planned[i] || 5;
    }
    return cloned;
  }

  // Scale each proportionally
  let sumSoFar = 0;
  for (let i = 0; i < cloned.length; i++) {
    const oldDur = Math.max(1, Number(cloned[i].durationMinutes) || 1);
    const newDur = Math.max(1, Math.round((oldDur / initialSum) * targetTotal));
    cloned[i].durationMinutes = newDur;
    sumSoFar += newDur;
  }

  let diff = targetTotal - sumSoFar;
  if (diff !== 0) {
    // Find activity with largest duration to absorb difference
    let targetIdx = 0;
    for (let i = 1; i < cloned.length; i++) {
      if (cloned[i].durationMinutes > cloned[targetIdx].durationMinutes) {
        targetIdx = i;
      }
    }
    cloned[targetIdx].durationMinutes = Math.max(1, cloned[targetIdx].durationMinutes + diff);
  }

  return cloned;
}

module.exports = {
  verifyDurationSum,
  planActivityDurations,
  adjustActivityDurations
};

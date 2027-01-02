/**
 * Pure helpers for drag-and-drop & keyboard column reordering.
 * Kept framework-free so every edge case can be exhaustively unit-tested.
 */

export const DRAG_THRESHOLD_PX = 4;
export const AUTO_SCROLL_EDGE_PX = 56;
export const AUTO_SCROLL_MAX_SPEED_PX = 14;

function isValidIndex(idx, length) {
  return (
    typeof idx === 'number' &&
    Number.isInteger(idx) &&
    idx >= 0 &&
    idx < length
  );
}

/**
 * Immutably move an item from `fromIndex` to `toIndex`.
 * Returns the original array reference when the move is a no-op or invalid.
 */
export function reorderArray(list, fromIndex, toIndex) {
  if (!Array.isArray(list)) return list;
  const len = list.length;
  if (len <= 1) return list;
  if (!isValidIndex(fromIndex, len) || !isValidIndex(toIndex, len)) return list;
  if (fromIndex === toIndex) return list;

  const next = list.slice();
  const [moved] = next.splice(fromIndex, 1);
  next.splice(toIndex, 0, moved);
  return next;
}

/**
 * Decide whether the pointer moved far enough to begin a drag (prevents accidental
 * swaps when a user simply clicks or taps the handle).
 */
export function shouldStartDrag(startY, currentY, threshold = DRAG_THRESHOLD_PX) {
  if (!Number.isFinite(startY) || !Number.isFinite(currentY)) return false;
  return Math.abs(currentY - startY) >= Math.max(0, Number(threshold) || 0);
}

/**
 * Compute exact drop destination and visual insertion line using slot math
 * so dragging UP, DOWN, above row 0, or below row N-1 never suffers off-by-one bugs.
 *
 * Returns:
 *   {
 *     targetIndex: number,              // final index after reorderArray(cols, fromIndex, targetIndex)
 *     indicatorIndex: number | null,    // row index to draw the horizontal line on (null = no-op)
 *     indicatorPosition: 'before' | 'after' | null,
 *   }
 */
export function computeDropIndex(rowRects, pointerY, fromIndex) {
  const noop = {
    targetIndex: fromIndex,
    indicatorIndex: null,
    indicatorPosition: null,
  };
  if (!Array.isArray(rowRects) || rowRects.length <= 1) return noop;
  if (!isValidIndex(fromIndex, rowRects.length)) return noop;
  if (!Number.isFinite(pointerY)) return noop;

  const n = rowRects.length;
  let slot = n;
  for (let i = 0; i < n; i += 1) {
    const rect = rowRects[i];
    if (!rect || !Number.isFinite(rect.top) || !Number.isFinite(rect.bottom)) {
      continue;
    }
    const midY = (rect.top + rect.bottom) / 2;
    if (pointerY < midY) {
      slot = i;
      break;
    }
  }

  // Dropping immediately before or after the dragged row keeps order unchanged.
  if (slot === fromIndex || slot === fromIndex + 1) {
    return noop;
  }

  if (slot < fromIndex) {
    return {
      targetIndex: slot,
      indicatorIndex: slot,
      indicatorPosition: 'before',
    };
  }

  // Moving downward: after splicing out fromIndex, the insertion index shifts left by 1.
  return {
    targetIndex: slot - 1,
    indicatorIndex: slot - 1,
    indicatorPosition: 'after',
  };
}

/**
 * Compute per-row vertical displacement (px) so sibling rows smoothly slide
 * apart and open a live drop slot while dragging.
 *
 * Uses immutable drag-start geometry (`fromIndex`, `targetIndex`, `draggedHeight`)
 * to guarantee zero oscillation / layout flicker.
 */
export function computeSiblingShifts(
  rowCount,
  fromIndex,
  targetIndex,
  draggedHeight,
) {
  const safeCount = Math.max(0, Number.isInteger(rowCount) ? rowCount : 0);
  const shifts = new Array(safeCount).fill(0);
  if (safeCount <= 1) return shifts;
  if (!isValidIndex(fromIndex, safeCount) || !isValidIndex(targetIndex, safeCount)) {
    return shifts;
  }
  if (fromIndex === targetIndex) return shifts;
  if (!Number.isFinite(draggedHeight) || draggedHeight <= 0) return shifts;

  if (fromIndex < targetIndex) {
    // Dragging downward: siblings between (from, target] shift UP
    for (let i = fromIndex + 1; i <= targetIndex; i += 1) {
      shifts[i] = -draggedHeight;
    }
  } else {
    // Dragging upward: siblings between [target, from) shift DOWN
    for (let i = targetIndex; i < fromIndex; i += 1) {
      shifts[i] = draggedHeight;
    }
  }
  return shifts;
}

/**
 * Compute vertical auto-scroll delta (px per animation frame) when pointer
 * approaches the top or bottom edge of the scroll container.
 */
export function computeAutoScrollDelta(
  containerRect,
  pointerY,
  edgeSize = AUTO_SCROLL_EDGE_PX,
  maxSpeed = AUTO_SCROLL_MAX_SPEED_PX,
) {
  if (
    !containerRect ||
    !Number.isFinite(containerRect.top) ||
    !Number.isFinite(containerRect.bottom) ||
    !Number.isFinite(pointerY)
  ) {
    return 0;
  }
  const height = containerRect.bottom - containerRect.top;
  if (height <= 0 || edgeSize <= 0 || maxSpeed <= 0) return 0;

  const effectiveEdge = Math.min(edgeSize, height / 2);
  const topThreshold = containerRect.top + effectiveEdge;
  const bottomThreshold = containerRect.bottom - effectiveEdge;

  if (pointerY < topThreshold) {
    const ratio = Math.min(1, (topThreshold - pointerY) / effectiveEdge);
    return -Math.round(ratio * maxSpeed);
  }
  if (pointerY > bottomThreshold) {
    const ratio = Math.min(1, (pointerY - bottomThreshold) / effectiveEdge);
    return Math.round(ratio * maxSpeed);
  }
  return 0;
}

/**
 * Compute next column index for keyboard reordering on a focused drag handle.
 * Returns null if the key is unsupported or the item cannot move in that direction.
 */
export function computeKeyboardTargetIndex(currentIndex, key, length) {
  if (!Number.isInteger(length) || length <= 1) return null;
  if (!isValidIndex(currentIndex, length)) return null;

  let target = null;
  if (key === 'ArrowUp') target = currentIndex - 1;
  else if (key === 'ArrowDown') target = currentIndex + 1;
  else if (key === 'Home') target = 0;
  else if (key === 'End') target = length - 1;
  else return null;

  if (target < 0 || target >= length || target === currentIndex) return null;
  return target;
}

/**
 * Ensure a parallel array of stable React row IDs matches `length`.
 * Never attaches extra properties to the serialized column objects.
 */
export function syncRowIds(prevIds, length, createId) {
  const safeLen = Math.max(0, Number.isInteger(length) ? length : 0);
  const source = Array.isArray(prevIds) ? prevIds : [];
  if (source.length === safeLen) return source;
  if (source.length > safeLen) return source.slice(0, safeLen);

  const next = source.slice();
  while (next.length < safeLen) {
    next.push(createId());
  }
  return next;
}

import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import vm from 'node:vm';
import {
  AUTO_SCROLL_EDGE_PX,
  AUTO_SCROLL_MAX_SPEED_PX,
  DRAG_THRESHOLD_PX,
  computeAutoScrollDelta,
  computeDropIndex,
  computeKeyboardTargetIndex,
  computeSiblingShifts,
  reorderArray,
  shouldStartDrag,
  syncRowIds,
} from '../src/utils/columnReorder.js';

const ROOT = process.cwd();
const readText = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');

function loadRebuildQuantityCells() {
  const src = readText('src/data/defaultTemplates.js');
  const start = src.indexOf('export function rebuildQuantityCells(');
  const end = src.indexOf('export function buildDefaultSeedData(');
  assert.ok(start !== -1 && end > start, 'Could not locate rebuildQuantityCells');
  const snippet = src.slice(start, end).replace(/\bexport\s+function\b/g, 'function');
  const sandbox = {};
  vm.createContext(sandbox);
  vm.runInContext(`${snippet}\n;globalThis.fn = rebuildQuantityCells;`, sandbox);
  return sandbox.fn;
}

const rebuildQuantityCells = loadRebuildQuantityCells();

// Helper: deterministic PRNG (Mulberry32) so property tests are reproducible
function createRng(seed) {
  let s = seed >>> 0;
  return () => {
    s += 0x6d2b79f5;
    let t = Math.imul(s ^ (s >>> 15), 1 | s);
    t ^= t + Math.imul(t ^ (t >>> 7), 61 | t);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

// ==================== reorderArray ====================

test('reorderArray moves items up, down, adjacent, to start and end immutably', () => {
  const original = ['A', 'B', 'C', 'D', 'E'];

  assert.deepEqual(reorderArray(original, 0, 2), ['B', 'C', 'A', 'D', 'E']);
  assert.deepEqual(reorderArray(original, 0, 4), ['B', 'C', 'D', 'E', 'A']);
  assert.deepEqual(reorderArray(original, 4, 0), ['E', 'A', 'B', 'C', 'D']);
  assert.deepEqual(reorderArray(original, 3, 1), ['A', 'D', 'B', 'C', 'E']);
  assert.deepEqual(reorderArray(original, 1, 2), ['A', 'C', 'B', 'D', 'E']);
  assert.deepEqual(reorderArray(original, 2, 1), ['A', 'C', 'B', 'D', 'E']);

  // Original array must never be mutated
  assert.deepEqual(original, ['A', 'B', 'C', 'D', 'E']);
});

test('reorderArray returns same reference on no-op or invalid inputs', () => {
  const arr = [{id: 1}, {id: 2}, {id: 3}];
  const single = [{id: 1}];
  const empty = [];

  assert.equal(reorderArray(arr, 1, 1), arr);
  assert.equal(reorderArray(arr, -1, 1), arr);
  assert.equal(reorderArray(arr, 1, -1), arr);
  assert.equal(reorderArray(arr, 3, 0), arr);
  assert.equal(reorderArray(arr, 0, 3), arr);
  assert.equal(reorderArray(arr, NaN, 1), arr);
  assert.equal(reorderArray(arr, 0, Infinity), arr);
  assert.equal(reorderArray(arr, 0.5, 2), arr);
  assert.equal(reorderArray(arr, '0', 2), arr);
  assert.equal(reorderArray(single, 0, 0), single);
  assert.equal(reorderArray(empty, 0, 0), empty);
  assert.equal(reorderArray(null, 0, 1), null);
  assert.equal(reorderArray(undefined, 0, 1), undefined);
});

test('reorderArray preserves exact object identity even for duplicate custom column keys', () => {
  const c1 = {key: 'custom', label: 'Ghi chú 1', width: 10};
  const c2 = {key: 'pn', label: 'PN', width: 20};
  const c3 = {key: 'custom', label: 'Ghi chú 2', width: 15};

  const result = reorderArray([c1, c2, c3], 2, 0);
  assert.equal(result[0], c3);
  assert.equal(result[1], c1);
  assert.equal(result[2], c2);
});

// ==================== shouldStartDrag ====================

test('shouldStartDrag ignores micro-jitter and starts cleanly at threshold', () => {
  assert.equal(shouldStartDrag(100, 100), false);
  assert.equal(shouldStartDrag(100, 100 + DRAG_THRESHOLD_PX - 0.1), false);
  assert.equal(shouldStartDrag(100, 100 - (DRAG_THRESHOLD_PX - 0.1)), false);
  assert.equal(shouldStartDrag(100, 100 + DRAG_THRESHOLD_PX), true);
  assert.equal(shouldStartDrag(100, 100 - DRAG_THRESHOLD_PX), true);
  assert.equal(shouldStartDrag(100, 250), true);
  assert.equal(shouldStartDrag(100, 102, 2), true);
  assert.equal(shouldStartDrag(100, 100, 0), true);
  assert.equal(shouldStartDrag(NaN, 100), false);
  assert.equal(shouldStartDrag(100, Infinity), false);
});

// ==================== computeDropIndex ====================

test('computeDropIndex handles every slot accurately for uniform and variable-height rows', () => {
  // Variable heights simulating wrapped multi-line textarea headers
  const rects = [
    {top: 0, bottom: 40},   // mid 20 (row 0)
    {top: 40, bottom: 120}, // mid 80 (row 1 - tall)
    {top: 120, bottom: 160}, // mid 140 (row 2)
    {top: 160, bottom: 220}, // mid 190 (row 3)
  ];

  // Dragging row 1 (B):
  assert.deepEqual(computeDropIndex(rects, -50, 1), {
    targetIndex: 0,
    indicatorIndex: 0,
    indicatorPosition: 'before',
  });
  assert.deepEqual(computeDropIndex(rects, 19.9, 1), {
    targetIndex: 0,
    indicatorIndex: 0,
    indicatorPosition: 'before',
  });
  // Dead zone around row 1 itself
  assert.deepEqual(computeDropIndex(rects, 20, 1), {
    targetIndex: 1,
    indicatorIndex: null,
    indicatorPosition: null,
  });
  assert.deepEqual(computeDropIndex(rects, 80, 1), {
    targetIndex: 1,
    indicatorIndex: null,
    indicatorPosition: null,
  });
  assert.deepEqual(computeDropIndex(rects, 139.9, 1), {
    targetIndex: 1,
    indicatorIndex: null,
    indicatorPosition: null,
  });
  // Moving down past row 2 midpoint -> lands at index 2 (after row 2)
  assert.deepEqual(computeDropIndex(rects, 140, 1), {
    targetIndex: 2,
    indicatorIndex: 2,
    indicatorPosition: 'after',
  });
  // Moving past last row midpoint -> lands at index 3 (after row 3)
  assert.deepEqual(computeDropIndex(rects, 190, 1), {
    targetIndex: 3,
    indicatorIndex: 3,
    indicatorPosition: 'after',
  });
  assert.deepEqual(computeDropIndex(rects, 999, 1), {
    targetIndex: 3,
    indicatorIndex: 3,
    indicatorPosition: 'after',
  });

  // Verify visual line & final array position ALWAYS agree for every (from, probeY)
  const labels = ['A', 'B', 'C', 'D'];
  const probeYs = [-10, 0, 19, 20, 50, 79, 80, 120, 139, 140, 189, 190, 300];
  for (let from = 0; from < labels.length; from += 1) {
    for (const y of probeYs) {
      const drop = computeDropIndex(rects, y, from);
      const next = reorderArray(labels, from, drop.targetIndex);
      if (drop.indicatorIndex === null) {
        assert.deepEqual(next, labels);
      } else {
        assert.equal(next[drop.targetIndex], labels[from]);
        if (drop.indicatorPosition === 'before') {
          assert.equal(drop.indicatorIndex, drop.targetIndex);
          assert.ok(drop.targetIndex < from);
        } else {
          assert.equal(drop.indicatorIndex, drop.targetIndex);
          assert.ok(drop.targetIndex > from);
        }
      }
    }
  }
});

test('computeDropIndex guards against empty, single-row, invalid index, and corrupted rects', () => {
  assert.deepEqual(computeDropIndex([], 50, 0), {
    targetIndex: 0,
    indicatorIndex: null,
    indicatorPosition: null,
  });
  assert.deepEqual(computeDropIndex([{top: 0, bottom: 40}], 10, 0), {
    targetIndex: 0,
    indicatorIndex: null,
    indicatorPosition: null,
  });
  assert.deepEqual(
    computeDropIndex(
      [
        {top: 0, bottom: 40},
        {top: 40, bottom: 80},
      ],
      NaN,
      0,
    ),
    {targetIndex: 0, indicatorIndex: null, indicatorPosition: null},
  );
  assert.deepEqual(
    computeDropIndex(
      [
        {top: 0, bottom: 40},
        {top: 40, bottom: 80},
      ],
      10,
      5,
    ),
    {targetIndex: 5, indicatorIndex: null, indicatorPosition: null},
  );

  // Skips corrupted rect cleanly without crashing
  const res = computeDropIndex(
    [
      {top: 0, bottom: 40},
      null,
      {top: 80, bottom: 120},
    ],
    150,
    0,
  );
  assert.equal(res.targetIndex, 2);
  assert.equal(res.indicatorPosition, 'after');
});

// ==================== computeSiblingShifts ====================

test('computeSiblingShifts opens exact live drop gap for upward, downward, and no-op drags', () => {
  // Dead zone (target === from): no row shifts
  assert.deepEqual(computeSiblingShifts(4, 1, 1, 56), [0, 0, 0, 0]);

  // Dragging row 1 (B, h=56) DOWN to 2 -> row 2 slides UP by -56
  assert.deepEqual(computeSiblingShifts(4, 1, 2, 56), [0, 0, -56, 0]);

  // Dragging row 1 (B, h=56) DOWN to 3 -> rows 2,3 slide UP by -56
  assert.deepEqual(computeSiblingShifts(4, 1, 3, 56), [0, 0, -56, -56]);

  // Dragging row 3 (D, h=48) UP to 1 -> rows 1,2 slide DOWN by +48
  assert.deepEqual(computeSiblingShifts(4, 3, 1, 48), [0, 48, 48, 0]);

  // Dragging last row UP to 0 -> all earlier rows slide DOWN
  assert.deepEqual(computeSiblingShifts(4, 3, 0, 40), [40, 40, 40, 0]);

  // Dragging first row DOWN to last -> all following rows slide UP
  assert.deepEqual(computeSiblingShifts(4, 0, 3, 40), [0, -40, -40, -40]);

  // Invalid inputs return zero shifts safely
  assert.deepEqual(computeSiblingShifts(0, 0, 0, 50), []);
  assert.deepEqual(computeSiblingShifts(1, 0, 0, 50), [0]);
  assert.deepEqual(computeSiblingShifts(4, -1, 2, 50), [0, 0, 0, 0]);
  assert.deepEqual(computeSiblingShifts(4, 1, 9, 50), [0, 0, 0, 0]);
  assert.deepEqual(computeSiblingShifts(4, 1, 2, 0), [0, 0, 0, 0]);
  assert.deepEqual(computeSiblingShifts(4, 1, 2, -20), [0, 0, 0, 0]);
  assert.deepEqual(computeSiblingShifts(4, 1, 2, NaN), [0, 0, 0, 0]);
});

// ==================== computeAutoScrollDelta ====================

test('computeAutoScrollDelta scrolls smoothly near edges and stops in middle', () => {
  const box = {top: 100, bottom: 500}; // height 400

  assert.equal(computeAutoScrollDelta(box, 300), 0);
  assert.equal(computeAutoScrollDelta(box, 100 + AUTO_SCROLL_EDGE_PX), 0);
  assert.equal(computeAutoScrollDelta(box, 500 - AUTO_SCROLL_EDGE_PX), 0);

  // Top edge proportional scroll up
  const midTop = computeAutoScrollDelta(box, 100 + AUTO_SCROLL_EDGE_PX / 2);
  assert.ok(midTop < 0 && midTop > -AUTO_SCROLL_MAX_SPEED_PX);
  assert.equal(computeAutoScrollDelta(box, 100), -AUTO_SCROLL_MAX_SPEED_PX);
  assert.equal(computeAutoScrollDelta(box, 20), -AUTO_SCROLL_MAX_SPEED_PX);

  // Bottom edge proportional scroll down
  const midBot = computeAutoScrollDelta(box, 500 - AUTO_SCROLL_EDGE_PX / 2);
  assert.ok(midBot > 0 && midBot < AUTO_SCROLL_MAX_SPEED_PX);
  assert.equal(computeAutoScrollDelta(box, 500), AUTO_SCROLL_MAX_SPEED_PX);
  assert.equal(computeAutoScrollDelta(box, 700), AUTO_SCROLL_MAX_SPEED_PX);

  // Tiny container clamps effective edge to height / 2
  const tiny = {top: 0, bottom: 40};
  assert.equal(computeAutoScrollDelta(tiny, 20), 0);
  assert.ok(computeAutoScrollDelta(tiny, 5) < 0);
  assert.ok(computeAutoScrollDelta(tiny, 35) > 0);

  // Invalid inputs
  assert.equal(computeAutoScrollDelta(null, 50), 0);
  assert.equal(computeAutoScrollDelta({top: 100, bottom: 100}, 100), 0);
  assert.equal(computeAutoScrollDelta(box, NaN), 0);
  assert.equal(computeAutoScrollDelta(box, 100, 0, 14), 0);
  assert.equal(computeAutoScrollDelta(box, 100, 56, 0), 0);
});

// ==================== computeKeyboardTargetIndex ====================

test('computeKeyboardTargetIndex supports ArrowUp, ArrowDown, Home, End with boundary guards', () => {
  assert.equal(computeKeyboardTargetIndex(0, 'ArrowUp', 5), null);
  assert.equal(computeKeyboardTargetIndex(2, 'ArrowUp', 5), 1);
  assert.equal(computeKeyboardTargetIndex(4, 'ArrowDown', 5), null);
  assert.equal(computeKeyboardTargetIndex(2, 'ArrowDown', 5), 3);
  assert.equal(computeKeyboardTargetIndex(0, 'Home', 5), null);
  assert.equal(computeKeyboardTargetIndex(3, 'Home', 5), 0);
  assert.equal(computeKeyboardTargetIndex(4, 'End', 5), null);
  assert.equal(computeKeyboardTargetIndex(1, 'End', 5), 4);

  // Unsupported keys and invalid lengths
  assert.equal(computeKeyboardTargetIndex(1, 'Enter', 5), null);
  assert.equal(computeKeyboardTargetIndex(1, 'Escape', 5), null);
  assert.equal(computeKeyboardTargetIndex(0, 'ArrowDown', 1), null);
  assert.equal(computeKeyboardTargetIndex(0, 'ArrowDown', 0), null);
  assert.equal(computeKeyboardTargetIndex(10, 'ArrowUp', 5), null);
});

// ==================== syncRowIds ====================

test('syncRowIds keeps stable React keys aligned through add, remove, and reorder', () => {
  let seq = 0;
  const makeId = () => `id-${++seq}`;

  const initial = syncRowIds([], 3, makeId);
  assert.deepEqual(initial, ['id-1', 'id-2', 'id-3']);
  // Same length returns exact reference
  assert.equal(syncRowIds(initial, 3, makeId), initial);
  // Grow preserves existing IDs
  const grown = syncRowIds(initial, 5, makeId);
  assert.deepEqual(grown, ['id-1', 'id-2', 'id-3', 'id-4', 'id-5']);
  // Shrink truncates cleanly
  assert.deepEqual(syncRowIds(grown, 2, makeId), ['id-1', 'id-2']);
  // Reorder stays 1-to-1 aligned
  const reordered = reorderArray(grown, 4, 1);
  assert.deepEqual(reordered, ['id-1', 'id-5', 'id-2', 'id-3', 'id-4']);
  // Invalid inputs
  assert.deepEqual(syncRowIds(null, 2, makeId), ['id-6', 'id-7']);
  assert.deepEqual(syncRowIds(['a'], -3, makeId), []);
});

// ==================== Fuzz / Property test ====================

test('200 random drag sequences preserve column multiset, total width, rowIds alignment & quantityCells span', () => {
  const rng = createRng(20270102);
  let cols = [
    {key: 'no', label: 'No.', width: 5},
    {key: 'dnn', label: 'DNN', width: 12},
    {key: 'plts', label: 'PLTS', width: 8},
    {key: 'loose', label: 'Loose CTNs', width: 12},
    {key: 'custom', label: 'Ghi chú A', width: 9},
    {key: 'pn', label: 'PN', width: 17},
    {key: 'qty', label: 'Qty', width: 9},
    {key: 'custom', label: 'Ghi chú B', width: 10},
    {key: 'weight', label: 'Weight', width: 18},
  ];
  let ids = cols.map((c, i) => `row-${i}-${c.label}`);
  const initialTotalWidth = cols.reduce((s, c) => s + c.width, 0);
  const initialIdByCol = new Map(cols.map((c, i) => [c, ids[i]]));

  for (let step = 0; step < 200; step += 1) {
    const from = Math.floor(rng() * cols.length);
    const to = Math.floor(rng() * cols.length);
    const nextCols = reorderArray(cols, from, to);
    const nextIds = reorderArray(ids, from, to);

    // No lost/duplicated columns
    assert.equal(nextCols.length, cols.length);
    assert.equal(new Set(nextCols).size, cols.length);
    // Total width invariant
    assert.equal(
      nextCols.reduce((s, c) => s + c.width, 0),
      initialTotalWidth,
    );
    // Row IDs follow exact column objects
    for (let i = 0; i < nextCols.length; i += 1) {
      assert.equal(nextIds[i], initialIdByCol.get(nextCols[i]));
    }
    // Never leaks internal _uid or extra fields onto schema columns
    for (const c of nextCols) {
      assert.deepEqual(Object.keys(c).sort(), ['key', 'label', 'width']);
    }
    // Quantity cells span always equals column count
    const qCells = rebuildQuantityCells(nextCols, true);
    const spanSum = qCells.reduce((s, cell) => s + Number(cell.span || 0), 0);
    assert.equal(spanSum, nextCols.length);

    cols = nextCols;
    ids = nextIds;
  }
});

// ==================== TemplateModal & CSS Contract ====================

test('TemplateModal replaces up/down buttons with accessible pointer drag-and-drop and full cleanup', () => {
  const modalSrc = readText('src/components/modals/TemplateModal.jsx');
  const cssSrc = readText('src/styles/template-manager.css');

  // Old arrow buttons removed from column editor
  assert.doesNotMatch(modalSrc, /title="Đẩy lên"/);
  assert.doesNotMatch(modalSrc, /title="Đẩy xuống"/);
  assert.doesNotMatch(modalSrc, /const moveColumn\s*=/);

  // Uses GripVertical drag handle & pure columnReorder helpers
  assert.match(modalSrc, /GripVertical/);
  assert.match(modalSrc, /from '\.\.\/\.\.\/utils\/columnReorder'/);
  assert.match(modalSrc, /className="tm-drag-handle"/);
  assert.match(modalSrc, /onPointerDown=\{\(e\) =>\s*handleColDragStart\(e, idx\)\s*\}/);
  assert.match(modalSrc, /onKeyDown=\{\(e\) =>\s*handleColHandleKeyDown\(e, idx\)\s*\}/);
  assert.match(modalSrc, /disabled=\{draftSchema\.columns\.length <= 1\}/);
  assert.match(modalSrc, /aria-grabbed=\{isDraggingRow\}/);

  // Guards right click, cancels cleanly on Escape (without closing modal), auto-scrolls & cleans up
  assert.match(modalSrc, /e\.pointerType === 'mouse' && e\.button !== 0/);
  assert.match(modalSrc, /keyEvent\.key === 'Escape'/);
  assert.match(modalSrc, /keyEvent\.stopImmediatePropagation\(\)/);
  assert.match(modalSrc, /window\.addEventListener\('pointercancel', onPointerCancel\)/);
  assert.match(modalSrc, /window\.removeEventListener\('pointermove', onPointerMove\)/);
  assert.match(modalSrc, /window\.removeEventListener\('pointerup', onPointerUp\)/);
  assert.match(modalSrc, /window\.removeEventListener\('pointercancel', onPointerCancel\)/);
  assert.match(modalSrc, /window\.removeEventListener\('keydown', onKeyDown, true\)/);
  assert.match(modalSrc, /window\.cancelAnimationFrame\(meta\.rafId\)/);
  assert.match(modalSrc, /document\.body\.classList\.remove\('tm-is-dragging'\)/);
  assert.match(modalSrc, /if \(!open \|\| activeTab !== 'editor'\)\s*\{\s*dragCleanupRef\.current\?\.\(\);/);

  // Reorder rebuilds quantityCells & keeps row keys decoupled from column schema
  assert.match(
    modalSrc,
    /const reorderColumn = useCallback\([\s\S]*?rebuildQuantityCells\(\s*nextColumns,\s*Boolean\(prev\.showWeightColumn\),/,
  );
  assert.match(modalSrc, /key=\{colRowIds\[idx\] \|\| `tm-col-fb-\$\{idx\}`\}/);

  // Uses frozen baseRects snapshot + sibling displacement + drop settle pulse
  assert.match(modalSrc, /const baseRects = rowNodes\.map/);
  assert.match(modalSrc, /computeSiblingShifts\(/);
  assert.match(modalSrc, /scale\(1\.012\)/);
  assert.match(modalSrc, /flashSettledRow\(nextTarget\)/);
  assert.match(modalSrc, /tm-col-row-settled/);
  assert.match(modalSrc, /window\.clearTimeout\(settleTimerRef\.current\)/);

  // CSS rules for smooth touch-safe dragging, sibling slide, glowing dot, settle & reduced-motion
  assert.match(cssSrc, /\.tm-drag-handle\s*\{[^}]*cursor:\s*grab;[^}]*touch-action:\s*none;/s);
  assert.match(cssSrc, /\.tm-drag-handle:active:not\(:disabled\)\s*\{[^}]*cursor:\s*grabbing;/s);
  assert.match(cssSrc, /\.tm-col-tbody-dragging tr:not\(\.tm-col-row-dragging\)/);
  assert.match(cssSrc, /\.tm-col-table tr\.tm-col-row-dragging\s*\{/);
  assert.match(cssSrc, /\.tm-col-table tr\.tm-col-drop-before td\s*\{[^}]*inset 0 2\.5px 0 var\(--primary\)/s);
  assert.match(cssSrc, /\.tm-col-table tr\.tm-col-drop-after td\s*\{[^}]*inset 0 -2\.5px 0 var\(--primary\)/s);
  assert.match(cssSrc, /@keyframes\s+tmRowDropSettle/);
  assert.match(cssSrc, /body\.tm-is-dragging/);
  assert.match(cssSrc, /@media\s*\(prefers-reduced-motion:\s*reduce\)/);
});

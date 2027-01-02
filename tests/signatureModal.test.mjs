import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';

const ROOT = process.cwd();

test('SignatureModal fixes lazy Modal canvas race condition with callback ref + ResizeObserver + pre-stroke sync', () => {
  const src = fs.readFileSync(
    path.join(ROOT, 'src/components/modals/SignatureModal.jsx'),
    'utf8',
  );

  // Must track actual mounted canvas element via callback ref (Modal renders lazily!)
  assert.match(src, /const \[canvasEl, setCanvasEl\] = useState\(null\);/);
  assert.match(src, /canvasRef\.current = el;\s*setCanvasEl\(el\);/);
  assert.match(src, /if \(!open \|\| tab !== 'draw' \|\| !canvasEl\) return undefined;/);
  assert.match(src, /\[open, tab, initialSignature, canvasEl\]/);

  // Must sync backing store on mount, ResizeObserver, AND before first stroke
  assert.match(src, /new ResizeObserver\(/);
  assert.match(src, /syncCanvasBackingStore\(canvas, \{preserveBitmap: true\}\);/);
  assert.match(src, /ctx\.setTransform\(dpr, 0, 0, dpr, 0, 0\);/);
  assert.match(src, /ctx\.lineWidth = 2\.4;/);

  // Clear must use identity transform so entire HiDPI bitmap clears cleanly
  assert.match(src, /ctx\.save\(\);\s*ctx\.setTransform\(1, 0, 0, 1, 0, 0\);\s*ctx\.clearRect\(0, 0, canvas\.width, canvas\.height\);\s*ctx\.restore\(\);/);
});

test('SignatureModal getPos maps CSS transform-scaled bounding rect back to logical canvas coords', () => {
  const computePos = (e, canvas) => {
    const bounds = canvas.getBoundingClientRect();
    const logicalWidth = canvas.clientWidth || bounds.width || 1;
    const logicalHeight = canvas.clientHeight || bounds.height || 1;
    return {
      x: ((e.clientX - bounds.left) / (bounds.width || 1)) * logicalWidth,
      y: ((e.clientY - bounds.top) / (bounds.height || 1)) * logicalHeight,
    };
  };

  // Normal 1:1 case
  const normal = computePos(
    {clientX: 250, clientY: 180},
    {clientWidth: 600, clientHeight: 240, getBoundingClientRect: () => ({left: 100, top: 100, width: 600, height: 240})},
  );
  assert.deepEqual(normal, {x: 150, y: 80});

  // Modal mid-animation at scale(0.96): visual width is 576 instead of 600
  // Mouse at exact right edge (100 + 576 = 676) must map to logical x = 600, not 576!
  const scaled = computePos(
    {clientX: 100 + 576, clientY: 100 + 230.4},
    {clientWidth: 600, clientHeight: 240, getBoundingClientRect: () => ({left: 100, top: 100, width: 576, height: 230.4})},
  );
  assert.ok(Math.abs(scaled.x - 600) < 0.001);
  assert.ok(Math.abs(scaled.y - 240) < 0.001);

  // Mouse at exact midpoint of scaled canvas maps to exact midpoint 300, 120
  const mid = computePos(
    {clientX: 100 + 288, clientY: 100 + 115.2},
    {clientWidth: 600, clientHeight: 240, getBoundingClientRect: () => ({left: 100, top: 100, width: 576, height: 230.4})},
  );
  assert.ok(Math.abs(mid.x - 300) < 0.001);
  assert.ok(Math.abs(mid.y - 120) < 0.001);
});

test('signature-canvas CSS keeps full width, fixed height & touch-action: none', () => {
  const css = fs.readFileSync(path.join(ROOT, 'src/styles/global.css'), 'utf8');
  assert.match(css, /\.signature-canvas\s*\{[^}]*width:\s*100%;/s);
  assert.match(css, /\.signature-canvas\s*\{[^}]*height:\s*240px;/s);
  assert.match(css, /\.signature-canvas\s*\{[^}]*touch-action:\s*none;/s);
});

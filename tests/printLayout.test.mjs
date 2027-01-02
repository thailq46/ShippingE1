import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import {DEFAULT_PAGE_SETUP} from '../src/constants/storageKeys.js';
import {
  A4_HEIGHT_MM,
  A4_WIDTH_MM,
  computePrintMetrics,
  MIN_PRINT_SCALE,
  PRINT_BASE_WIDTH_PX,
  PX_PER_IN,
  PX_PER_MM,
  SAFE_PRINT_MARGIN_IN,
} from '../src/utils/printLayout.js';

const ROOT = process.cwd();

test('A4 portrait & landscape dimensions and @page CSS match exact spec', () => {
  const portrait = computePrintMetrics({pageSetup: {orientation: 'portrait', top: 0, right: 0, bottom: 0, left: 0}});
  assert.equal(portrait.isLandscape, false);
  assert.ok(Math.abs(portrait.pageWidthPx - A4_WIDTH_MM * PX_PER_MM) < 0.01);
  assert.ok(Math.abs(portrait.pageHeightPx - A4_HEIGHT_MM * PX_PER_MM) < 0.01);
  assert.equal(portrait.pageCss, '@page { size: A4 portrait; margin: 0in 0in 0in 0in; }');

  const landscape = computePrintMetrics({pageSetup: {orientation: 'landscape', top: 0.2, right: 0.3, bottom: 0.2, left: 0.3}});
  assert.equal(landscape.isLandscape, true);
  assert.ok(Math.abs(landscape.pageWidthPx - A4_HEIGHT_MM * PX_PER_MM) < 0.01);
  assert.ok(Math.abs(landscape.pageHeightPx - A4_WIDTH_MM * PX_PER_MM) < 0.01);
  assert.equal(landscape.pageCss, '@page { size: A4 landscape; margin: 0.2in 0.3in 0.2in 0.3in; }');
});

test('User real case: 16-row DGF note (~1480px tall) fits strictly on 1 A4 page even with Chrome Default margins', () => {
  const m = computePrintMetrics({
    pageSetup: {orientation: 'portrait', fitToOnePage: true, top: 0, right: 0, bottom: 0, left: 0},
    baseWidthPx: PRINT_BASE_WIDTH_PX,
    naturalHeight: 1480,
  });

  const chromeDefaultPrintableH = A4_HEIGHT_MM * PX_PER_MM - SAFE_PRINT_MARGIN_IN * 2 * PX_PER_IN;
  const chromeDefaultPrintableW = A4_WIDTH_MM * PX_PER_MM - SAFE_PRINT_MARGIN_IN * 2 * PX_PER_IN;

  assert.ok(
    m.scaledHeightPx <= chromeDefaultPrintableH,
    `Scaled height ${m.scaledHeightPx}px must fit inside Chrome default printable height ${chromeDefaultPrintableH}px`,
  );
  assert.ok(
    m.scaledWidthPx <= chromeDefaultPrintableW,
    `Scaled width ${m.scaledWidthPx}px must fit inside Chrome default printable width ${chromeDefaultPrintableW}px`,
  );
  assert.ok(m.scale > 0.6 && m.scale < 0.8, `Expected readable scale (~0.69), got ${m.scale}`);
});

test('Very tall notes (30 rows / 2200px and 50 rows / 3400px) still scale cleanly onto 1 page', () => {
  for (const h of [1800, 2200, 3400]) {
    const m = computePrintMetrics({
      pageSetup: {orientation: 'portrait', fitToOnePage: true, top: 0, right: 0, bottom: 0, left: 0},
      naturalHeight: h,
    });
    assert.ok(m.scaledHeightPx <= m.printableHeightPx, `height=${h}: ${m.scaledHeightPx} > ${m.printableHeightPx}`);
    assert.ok(m.scale >= MIN_PRINT_SCALE);
  }
});

test('Short note (3 rows / 650px) is width-constrained and never upscales above 1', () => {
  const m = computePrintMetrics({
    pageSetup: {orientation: 'portrait', fitToOnePage: true, top: 0, right: 0, bottom: 0, left: 0},
    naturalHeight: 650,
  });
  assert.ok(m.scale <= 1);
  assert.ok(m.scaledWidthPx <= m.printableWidthPx);
  assert.ok(m.scaledHeightPx < m.printableHeightPx);

  // Landscape with huge margin=0 & fit=false & narrow width never exceeds 1
  const wide = computePrintMetrics({
    pageSetup: {orientation: 'landscape', fitToOnePage: false, top: 0, right: 0, bottom: 0, left: 0},
    baseWidthPx: 500,
    naturalHeight: 400,
  });
  assert.equal(wide.scale, 1);
});

test('fitToOnePage=false scales by width only so long documents flow naturally across pages', () => {
  const m = computePrintMetrics({
    pageSetup: {orientation: 'portrait', fitToOnePage: false, top: 0, right: 0, bottom: 0, left: 0},
    naturalHeight: 2800,
  });
  assert.ok(m.scaledHeightPx > m.printableHeightPx);
  assert.ok(m.scaledWidthPx <= m.printableWidthPx);
});

test('Custom margins larger than safe margin are honored exactly & invalid values fall back safely', () => {
  const custom = computePrintMetrics({
    pageSetup: {orientation: 'portrait', fitToOnePage: true, top: 0.8, bottom: 0.8, left: 0.6, right: 0.6},
    naturalHeight: 1400,
  });
  assert.ok(
    Math.abs(custom.printableHeightPx - (A4_HEIGHT_MM * PX_PER_MM - 1.6 * PX_PER_IN)) < 0.01,
  );
  assert.ok(
    Math.abs(custom.printableWidthPx - (A4_WIDTH_MM * PX_PER_MM - 1.2 * PX_PER_IN)) < 0.01,
  );

  // Negative/NaN values should not crash or produce NaN
  const invalid = computePrintMetrics({
    pageSetup: {top: -5, left: 'abc', bottom: NaN, right: null},
    naturalHeight: -100,
  });
  assert.ok(Number.isFinite(invalid.scale));
  assert.equal(invalid.scaledHeightPx, 0);
});

test('DeliveryPage.jsx & delivery-note-paper.css use transform frame instead of flaky CSS zoom', () => {
  const pageSrc = fs.readFileSync(path.join(ROOT, 'src/pages/DeliveryPage.jsx'), 'utf8');
  const css = fs.readFileSync(path.join(ROOT, 'src/styles/delivery-note-paper.css'), 'utf8');

  assert.match(pageSrc, /import \{computePrintMetrics, PRINT_BASE_WIDTH_PX\} from '\.\.\/utils\/printLayout'/);
  assert.match(pageSrc, /paper\.style\.transform = `scale\(\$\{metrics\.scale\}\)`/);
  assert.match(pageSrc, /className="print-page-frame"/);
  assert.doesNotMatch(pageSrc, /paper\.style\.zoom = String\(scale\)/);

  assert.match(css, /\.print-page-frame\s*\{/);
  assert.match(css, /\.print-only-container \.delivery-note-paper\s*\{[^}]*transform-origin:\s*top left;/s);
  assert.match(css, /\.print-page:last-child\s*\{[^}]*break-after:\s*auto;/s);
});

test('DEFAULT_PAGE_SETUP uses balanced A4 Narrow margins & PageSetupModal updates reset label', () => {
  assert.equal(DEFAULT_PAGE_SETUP.orientation, 'portrait');
  assert.equal(DEFAULT_PAGE_SETUP.fitToOnePage, true);
  assert.equal(DEFAULT_PAGE_SETUP.top, 0.3);
  assert.equal(DEFAULT_PAGE_SETUP.bottom, 0.3);
  assert.equal(DEFAULT_PAGE_SETUP.left, 0.25);
  assert.equal(DEFAULT_PAGE_SETUP.right, 0.25);
  assert.equal(DEFAULT_PAGE_SETUP.header, 0.15);
  assert.equal(DEFAULT_PAGE_SETUP.footer, 0.15);
  assert.equal(DEFAULT_PAGE_SETUP.centerHorizontally, true);
  assert.equal(DEFAULT_PAGE_SETUP.centerVertically, false);

  const modalSrc = fs.readFileSync(
    path.join(ROOT, 'src/components/modals/PageSetupModal.jsx'),
    'utf8',
  );
  assert.doesNotMatch(modalSrc, /Mặc định \(lề 0\)/);
  assert.match(modalSrc, /Khôi phục mặc định/);

  const m = computePrintMetrics({
    pageSetup: DEFAULT_PAGE_SETUP,
    naturalHeight: 1480,
  });
  assert.equal(
    m.pageCss,
    '@page { size: A4 portrait; margin: 0.3in 0.25in 0.3in 0.25in; }',
  );
  assert.ok(m.scaledHeightPx <= m.printableHeightPx);
  assert.ok(m.scaledWidthPx <= m.printableWidthPx);
});

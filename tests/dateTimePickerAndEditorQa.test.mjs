import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import {
  addMonths,
  buildCalendarCells,
  buildHourOptions,
  buildMinuteOptions,
  computePopoverPlacement,
  formatDisplayDateVi,
  formatIsoDate,
  formatTime24,
  getNowTime24Local,
  getTodayIsoLocal,
  isIsoDateDisabled,
  MONTH_LABELS_VI,
  parseIsoDate,
  parseTime24,
  WEEKDAY_LABELS_VI,
} from '../src/utils/dateTimeHelpers.js';

const ROOT = process.cwd();
const readText = (rel) => fs.readFileSync(path.join(ROOT, rel), 'utf8');

/* ============================================================================
 * 1. DATE HELPERS (BASIC -> ADVANCED)
 * ========================================================================== */

test('parseIsoDate, formatIsoDate & formatDisplayDateVi handle valid, leap year & invalid inputs', () => {
  assert.deepEqual(parseIsoDate('2026-12-30'), {year: 2026, month: 12, day: 30});
  assert.deepEqual(parseIsoDate('2024-02-29'), {year: 2024, month: 2, day: 29}); // leap year
  assert.deepEqual(parseIsoDate('2028-02-29'), {year: 2028, month: 2, day: 29}); // leap year
  assert.equal(parseIsoDate('2026-02-29'), null); // non-leap year
  assert.equal(parseIsoDate('2026-02-30'), null);
  assert.equal(parseIsoDate('2026-00-10'), null);
  assert.equal(parseIsoDate('2026-13-10'), null);
  assert.equal(parseIsoDate('2026-01-00'), null);
  assert.equal(parseIsoDate('2026-01-32'), null);
  assert.equal(parseIsoDate('1899-12-31'), null);
  assert.equal(parseIsoDate('2200-01-01'), null);
  assert.equal(parseIsoDate('30/12/2026'), null);
  assert.equal(parseIsoDate(''), null);

  assert.equal(formatIsoDate(2027, 1, 5), '2027-01-05');
  assert.equal(formatDisplayDateVi('2026-12-30'), '30/12/2026');
  assert.equal(formatDisplayDateVi('2026-02-30'), '');
  assert.equal(formatDisplayDateVi(''), '');

  assert.equal(getTodayIsoLocal(new Date(2027, 0, 2, 23, 55)), '2027-01-02');
});

test('addMonths handles year rollover, negative multi-year jumps & edge months', () => {
  assert.deepEqual(addMonths(2026, 12, 1), {year: 2027, month: 1});
  assert.deepEqual(addMonths(2027, 1, -1), {year: 2026, month: 12});
  assert.deepEqual(addMonths(2026, 3, -15), {year: 2024, month: 12});
  assert.deepEqual(addMonths(2026, 6, 24), {year: 2028, month: 6});
  assert.deepEqual(addMonths(2026, 6, 0), {year: 2026, month: 6});
});

test('isIsoDateDisabled enforces min/max boundaries inclusively and rejects invalid dates', () => {
  const opts = {minIso: '2026-12-10', maxIso: '2026-12-20'};
  assert.equal(isIsoDateDisabled('2026-12-09', opts), true);
  assert.equal(isIsoDateDisabled('2026-12-10', opts), false); // boundary allowed
  assert.equal(isIsoDateDisabled('2026-12-15', opts), false);
  assert.equal(isIsoDateDisabled('2026-12-20', opts), false); // boundary allowed
  assert.equal(isIsoDateDisabled('2026-12-21', opts), true);
  assert.equal(isIsoDateDisabled('bad-date', opts), true);
});

test('buildCalendarCells generates exact 42-cell Monday-first grid across leap & non-leap years', () => {
  assert.deepEqual(WEEKDAY_LABELS_VI, ['T2', 'T3', 'T4', 'T5', 'T6', 'T7', 'CN']);
  assert.equal(MONTH_LABELS_VI.length, 12);

  // December 2026: Dec 1 is Tuesday -> leading Monday is 2026-11-30
  const dec2026 = buildCalendarCells(2026, 12, {
    selectedIso: '2026-12-30',
    todayIso: '2026-12-31',
    minIso: '2026-12-05',
    maxIso: '2026-12-30',
  });
  assert.equal(dec2026.length, 42);
  assert.equal(dec2026[0].iso, '2026-11-30');
  assert.equal(dec2026[0].inMonth, false);
  assert.equal(dec2026[0].disabled, true);
  assert.equal(dec2026[1].iso, '2026-12-01');
  assert.equal(dec2026[1].inMonth, true);
  assert.equal(dec2026.find((c) => c.iso === '2026-12-30').isSelected, true);
  assert.equal(dec2026.find((c) => c.iso === '2026-12-31').isToday, true);
  assert.equal(dec2026.find((c) => c.iso === '2026-12-31').disabled, true);
  assert.equal(dec2026.find((c) => c.iso === '2027-01-01').inMonth, false);

  // Every month in leap (2024) and non-leap (2026) years produces exactly 42 cells with unique ISOs
  for (const year of [2024, 2026, 2027]) {
    for (let month = 1; month <= 12; month += 1) {
      const cells = buildCalendarCells(year, month);
      assert.equal(cells.length, 42, `${year}-${month} must have 42 cells`);
      assert.equal(new Set(cells.map((c) => c.iso)).size, 42);
      const expectedDays = new Date(year, month, 0).getDate();
      assert.equal(cells.filter((c) => c.inMonth).length, expectedDays);
    }
  }
});

/* ============================================================================
 * 2. TIME HELPERS & SMART POPOVER PLACEMENT
 * ========================================================================== */

test('time helpers validate 24h strings, format padding, step minutes & getNowTime24Local', () => {
  assert.deepEqual(parseTime24('13:00'), {hour: 13, minute: 0});
  assert.deepEqual(parseTime24('0:05'), {hour: 0, minute: 5});
  assert.deepEqual(parseTime24('23:59'), {hour: 23, minute: 59});
  assert.equal(parseTime24('24:00'), null);
  assert.equal(parseTime24('12:60'), null);
  assert.equal(parseTime24('-1:00'), null);
  assert.equal(parseTime24('01:00 PM'), null);
  assert.equal(parseTime24(''), null);

  assert.equal(formatTime24(9, 5), '09:05');
  assert.equal(formatTime24(25, 70), '23:59');
  assert.equal(formatTime24(-2, -5), '00:00');

  assert.equal(getNowTime24Local(new Date(2027, 0, 2, 14, 37), 1), '14:37');
  assert.equal(getNowTime24Local(new Date(2027, 0, 2, 14, 37), 5), '14:35');
  assert.equal(getNowTime24Local(new Date(2027, 0, 2, 14, 37), 15), '14:30');

  const hours = buildHourOptions();
  assert.equal(hours.length, 24);
  assert.equal(hours[0], '00');
  assert.equal(hours[23], '23');

  assert.equal(buildMinuteOptions(1).length, 60);
  assert.equal(buildMinuteOptions(5).length, 12);
  assert.deepEqual(buildMinuteOptions(15), ['00', '15', '30', '45']);
  assert.equal(buildMinuteOptions(0).length, 60); // clamps safely to step=1
});

test('computePopoverPlacement flips above when tight & clamps inside horizontal viewport', () => {
  // Plenty of space below
  const below = computePopoverPlacement(
    {left: 100, top: 100, bottom: 136, width: 200},
    {popoverWidth: 292, popoverHeight: 332, viewportW: 1280, viewportH: 800},
  );
  assert.equal(below.openAbove, false);
  assert.equal(below.top, 142);
  assert.equal(below.bottom, undefined);
  assert.equal(below.left, 100);
  assert.equal(below.transformOrigin, 'top left');

  // Near bottom of viewport -> flips above
  const above = computePopoverPlacement(
    {left: 100, top: 620, bottom: 656, width: 200},
    {popoverWidth: 292, popoverHeight: 332, viewportW: 1280, viewportH: 720},
  );
  assert.equal(above.openAbove, true);
  assert.equal(above.top, undefined);
  assert.equal(above.bottom, 720 - 620 + 6);
  assert.equal(above.transformOrigin, 'bottom left');

  // Near right edge -> clamps horizontally
  const clampedRight = computePopoverPlacement(
    {left: 1180, top: 100, bottom: 136, width: 120},
    {popoverWidth: 292, popoverHeight: 332, viewportW: 1280, viewportH: 800},
  );
  assert.equal(clampedRight.left, 1280 - 292 - 8);

  // Narrow mobile viewport -> shrinks cleanly within margins
  const mobile = computePopoverPlacement(
    {left: 4, top: 100, bottom: 136, width: 200},
    {popoverWidth: 292, popoverHeight: 332, viewportW: 260, viewportH: 700},
  );
  assert.equal(mobile.left, 8);
  assert.equal(mobile.width, 244);
});

/* ============================================================================
 * 3. SHARED COMPONENTS, EDITOR ACCORDION & HEADER FOCUS PARITY
 * ========================================================================== */

test('DatePicker, TimePicker & CSS define portal layering, Escape capture, dark mode & reduced-motion', () => {
  const dpSrc = readText('src/components/common/DatePicker.jsx');
  const tpSrc = readText('src/components/common/TimePicker.jsx');
  const css = readText('src/styles/date-time-picker.css');
  const globalCss = readText('src/styles/global.css');
  const mainSrc = readText('src/main.jsx');

  assert.match(mainSrc, /import '\.\/styles\/date-time-picker\.css';/);

  for (const [name, src] of [['DatePicker', dpSrc], ['TimePicker', tpSrc]]) {
    assert.match(src, /createPortal\(/, `${name} must use portal`);
    assert.match(src, /role="dialog"/, `${name} must expose dialog role`);
    assert.match(src, /aria-expanded=\{open\}/, `${name} must expose aria-expanded`);
    assert.match(src, /window\.addEventListener\('keydown', handleKey, true\)/, `${name} must capture Escape`);
    assert.match(src, /e\.stopPropagation\(\)/, `${name} must stop Escape bubbling to modals`);
    assert.match(src, /document\.addEventListener\('mousedown', handleOutside\)/, `${name} must close on outside click`);
  }

  assert.match(dpSrc, /Hôm nay/);
  assert.match(dpSrc, /setMode\(/); // quick month selector
  assert.match(tpSrc, /Hiện tại/);
  assert.match(tpSrc, /Xong/);
  assert.match(tpSrc, /scrollIntoView\(\{block: 'center'\}\)/);

  // Layering: DateTimePicker (220) > Select (200) > Modal (80)
  const dtpZ = Number((css.match(/\.ui-dtp-popover\s*\{[^}]*z-index:\s*(\d+)/s) || [])[1]);
  const selectZ = Number((globalCss.match(/\.ui-select-menu\s*\{[^}]*z-index:\s*(\d+)/s) || [])[1]);
  const modalZ = Number((globalCss.match(/\.modal-backdrop\s*\{[^}]*z-index:\s*(\d+)/s) || [])[1]);
  assert.ok(dtpZ > selectZ && selectZ > modalZ, `z-index order failed: dtp=${dtpZ}, select=${selectZ}, modal=${modalZ}`);

  assert.match(css, /\.dark \.ui-dtp-popover\s*\{/);
  assert.match(css, /@media \(prefers-reduced-motion: reduce\)/);
});

test('TripDetailsEditor replaces native date/time inputs & uses smooth CSS Grid accordion without hidden jump', () => {
  const editorSrc = readText('src/components/delivery/TripDetailsEditor.jsx');
  const deliveryCss = readText('src/styles/delivery.css');

  assert.doesNotMatch(editorSrc, /type="date"/);
  assert.doesNotMatch(editorSrc, /type="time"/);
  assert.doesNotMatch(editorSrc, /\b(?<!aria-)hidden=\{!open\}/);
  assert.match(editorSrc, /<DatePicker/);
  assert.match(editorSrc, /<TimePicker/);
  assert.match(editorSrc, /trip-details-collapse/);
  assert.match(editorSrc, /aria-hidden=\{!open\}/);
  assert.match(editorSrc, /disabled=\{!open\}/);

  assert.match(deliveryCss, /\.trip-details-collapse\s*\{[^}]*grid-template-rows:\s*0fr;/s);
  assert.match(deliveryCss, /\.trip-details-collapse\.is-open\s*\{[^}]*grid-template-rows:\s*1fr;/s);
  assert.match(deliveryCss, /\.trip-details-collapse\s*\{[^}]*visibility:\s*hidden;/s);
  assert.match(deliveryCss, /@media \(prefers-reduced-motion: reduce\)/);
});

test('Header editable cells match operation input pill focus glow & strip effects in print', () => {
  const paperCss = readText('src/styles/delivery-note-paper.css');

  assert.match(
    paperCss,
    /\.dn-inline-edit-cell\s*\{[^}]*border-radius:\s*7px;[^}]*transition:/s,
  );
  assert.match(
    paperCss,
    /\.dn-inline-edit-cell\[contenteditable='true'\]\s*\{[^}]*border-radius:\s*7px;[^}]*transform:\s*translateY\(-0\.5px\) scale\(1\.012\);[^}]*0 0 0 4px rgba\(108, 95, 230, 0\.12\)/s,
  );
  assert.match(
    paperCss,
    /\.dn-operation-cell-selected\s*\{[^}]*border-radius:\s*7px;[^}]*0 0 0 4px rgba\(108, 95, 230, 0\.12\)/s,
  );
  assert.match(
    paperCss,
    /\.print-only-container \.dn-inline-edit-cell\s*\{[^}]*box-shadow:\s*none !important;/s,
  );
});

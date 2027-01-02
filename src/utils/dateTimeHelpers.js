export const WEEKDAY_LABELS_VI = ['T2', 'T3', 'T4', 'T5', 'T6', 'T7', 'CN'];

export const MONTH_LABELS_VI = [
  'Tháng 1',
  'Tháng 2',
  'Tháng 3',
  'Tháng 4',
  'Tháng 5',
  'Tháng 6',
  'Tháng 7',
  'Tháng 8',
  'Tháng 9',
  'Tháng 10',
  'Tháng 11',
  'Tháng 12',
];

const pad2 = (n) => String(n).padStart(2, '0');

export function parseIsoDate(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || '').trim());
  if (!m) return null;
  const year = Number(m[1]);
  const month = Number(m[2]);
  const day = Number(m[3]);
  if (year < 1900 || year > 2199 || month < 1 || month > 12 || day < 1) {
    return null;
  }
  const dt = new Date(year, month - 1, day);
  if (
    dt.getFullYear() !== year ||
    dt.getMonth() !== month - 1 ||
    dt.getDate() !== day
  ) {
    return null;
  }
  return {year, month, day};
}

export function formatIsoDate(year, month, day) {
  return `${String(year).padStart(4, '0')}-${pad2(month)}-${pad2(day)}`;
}

export function formatDisplayDateVi(iso) {
  const parsed = parseIsoDate(iso);
  if (!parsed) return '';
  return `${pad2(parsed.day)}/${pad2(parsed.month)}/${parsed.year}`;
}

export function getTodayIsoLocal(now = new Date()) {
  return formatIsoDate(now.getFullYear(), now.getMonth() + 1, now.getDate());
}

export function addMonths(year, month, delta) {
  const total = year * 12 + (month - 1) + delta;
  const nextYear = Math.floor(total / 12);
  const nextMonth = ((total % 12) + 12) % 12 + 1;
  return {year: nextYear, month: nextMonth};
}

export function isIsoDateDisabled(iso, {minIso = '', maxIso = ''} = {}) {
  if (!parseIsoDate(iso)) return true;
  if (minIso && parseIsoDate(minIso) && iso < minIso) return true;
  if (maxIso && parseIsoDate(maxIso) && iso > maxIso) return true;
  return false;
}

/**
 * Generates an exact 42-cell (6 rows x 7 cols, Monday-first) calendar grid.
 */
export function buildCalendarCells(
  year,
  month,
  {selectedIso = '', todayIso = '', minIso = '', maxIso = ''} = {},
) {
  const firstDay = new Date(year, month - 1, 1);
  // JS getDay(): 0=Sun..6=Sat -> Monday-first offset: 0=Mon..6=Sun
  const leadingOffset = (firstDay.getDay() + 6) % 7;
  const daysInMonth = new Date(year, month, 0).getDate();
  const prev = addMonths(year, month, -1);
  const daysInPrevMonth = new Date(prev.year, prev.month, 0).getDate();
  const next = addMonths(year, month, 1);

  const cells = [];

  for (let i = leadingOffset - 1; i >= 0; i -= 1) {
    const day = daysInPrevMonth - i;
    const iso = formatIsoDate(prev.year, prev.month, day);
    cells.push({
      iso,
      day,
      inMonth: false,
      isSelected: Boolean(selectedIso && iso === selectedIso),
      isToday: Boolean(todayIso && iso === todayIso),
      disabled: isIsoDateDisabled(iso, {minIso, maxIso}),
    });
  }

  for (let day = 1; day <= daysInMonth; day += 1) {
    const iso = formatIsoDate(year, month, day);
    cells.push({
      iso,
      day,
      inMonth: true,
      isSelected: Boolean(selectedIso && iso === selectedIso),
      isToday: Boolean(todayIso && iso === todayIso),
      disabled: isIsoDateDisabled(iso, {minIso, maxIso}),
    });
  }

  let nextDay = 1;
  while (cells.length < 42) {
    const iso = formatIsoDate(next.year, next.month, nextDay);
    cells.push({
      iso,
      day: nextDay,
      inMonth: false,
      isSelected: Boolean(selectedIso && iso === selectedIso),
      isToday: Boolean(todayIso && iso === todayIso),
      disabled: isIsoDateDisabled(iso, {minIso, maxIso}),
    });
    nextDay += 1;
  }

  return cells;
}

export function parseTime24(timeStr) {
  const m = /^(\d{1,2}):(\d{2})$/.exec(String(timeStr || '').trim());
  if (!m) return null;
  const hour = Number(m[1]);
  const minute = Number(m[2]);
  if (hour < 0 || hour > 23 || minute < 0 || minute > 59) return null;
  return {hour, minute};
}

export function formatTime24(hour, minute) {
  const h = Math.min(23, Math.max(0, Math.floor(Number(hour) || 0)));
  const min = Math.min(59, Math.max(0, Math.floor(Number(minute) || 0)));
  return `${pad2(h)}:${pad2(min)}`;
}

export function getNowTime24Local(now = new Date(), minuteStep = 1) {
  const step = Math.max(1, Math.min(30, Math.floor(Number(minuteStep) || 1)));
  const rawMin = now.getMinutes();
  const minute = Math.floor(rawMin / step) * step;
  return formatTime24(now.getHours(), minute);
}

export function buildHourOptions() {
  return Array.from({length: 24}, (_, i) => pad2(i));
}

export function buildMinuteOptions(step = 1) {
  const safeStep = Math.max(1, Math.min(30, Math.floor(Number(step) || 1)));
  const list = [];
  for (let m = 0; m < 60; m += safeStep) {
    list.push(pad2(m));
  }
  return list;
}

/**
 * Smart floating popover positioning (Radix/Antd style) that flips above
 * when viewport bottom is tight and clamps cleanly inside horizontal edges.
 */
export function computePopoverPlacement(
  rect,
  {popoverWidth = 288, popoverHeight = 320, viewportW = 1280, viewportH = 720, gap = 6, margin = 8} = {},
) {
  const spaceBelow = viewportH - rect.bottom - gap - margin;
  const spaceAbove = rect.top - gap - margin;
  const openAbove = spaceBelow < Math.min(popoverHeight, 260) && spaceAbove > spaceBelow;
  const maxLeft = Math.max(margin, viewportW - popoverWidth - margin);
  const left = Math.min(Math.max(margin, rect.left), maxLeft);

  return {
    left,
    width: Math.min(popoverWidth, Math.max(160, viewportW - margin * 2)),
    top: openAbove ? undefined : rect.bottom + gap,
    bottom: openAbove ? viewportH - rect.top + gap : undefined,
    transformOrigin: openAbove ? 'bottom left' : 'top left',
    openAbove,
  };
}

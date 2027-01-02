export const PX_PER_MM = 96 / 25.4;
export const PX_PER_IN = 96;
export const A4_WIDTH_MM = 210;
export const A4_HEIGHT_MM = 297;
export const PRINT_BASE_WIDTH_PX = 1000;
// Reserves safe room when browsers/printers apply "Default" margins (~10mm / 0.4in)
export const SAFE_PRINT_MARGIN_IN = 0.4;
export const MIN_PRINT_SCALE = 0.25;

function toNonNegativeNumber(val, fallback = 0) {
  const n = Number(val);
  return Number.isFinite(n) && n >= 0 ? n : fallback;
}

/**
 * Computes exact A4 print scale & frame dimensions so browser Print Preview
 * matches Excel's "Fit Sheet on One Page" across Chrome/Edge/Firefox/printers.
 */
export function computePrintMetrics({
  pageSetup = {},
  baseWidthPx = PRINT_BASE_WIDTH_PX,
  naturalHeight = 0,
} = {}) {
  const ps = pageSetup || {};
  const isLandscape = ps.orientation === 'landscape';
  const topIn = toNonNegativeNumber(ps.top, 0);
  const rightIn = toNonNegativeNumber(ps.right, 0);
  const bottomIn = toNonNegativeNumber(ps.bottom, 0);
  const leftIn = toNonNegativeNumber(ps.left, 0);
  const centerH = ps.centerHorizontally !== false;
  const centerV = Boolean(ps.centerVertically);
  const fitToOnePage = ps.fitToOnePage !== false;

  const pageWidthPx = (isLandscape ? A4_HEIGHT_MM : A4_WIDTH_MM) * PX_PER_MM;
  const pageHeightPx = (isLandscape ? A4_WIDTH_MM : A4_HEIGHT_MM) * PX_PER_MM;

  // When fitting to 1 page, reserve at least SAFE_PRINT_MARGIN_IN so Default printer margins never spill to page 2
  const effectiveTopIn = fitToOnePage ? Math.max(topIn, SAFE_PRINT_MARGIN_IN) : topIn;
  const effectiveBottomIn = fitToOnePage ? Math.max(bottomIn, SAFE_PRINT_MARGIN_IN) : bottomIn;
  const effectiveLeftIn = fitToOnePage ? Math.max(leftIn, SAFE_PRINT_MARGIN_IN) : leftIn;
  const effectiveRightIn = fitToOnePage ? Math.max(rightIn, SAFE_PRINT_MARGIN_IN) : rightIn;

  const printableWidthPx = Math.max(200, pageWidthPx - (effectiveLeftIn + effectiveRightIn) * PX_PER_IN);
  const printableHeightPx = Math.max(200, pageHeightPx - (effectiveTopIn + effectiveBottomIn) * PX_PER_IN);

  // Small safety slack prevents 1px subpixel border-collapse rounding overflow
  const targetWidthPx = Math.max(180, printableWidthPx - 8);
  const targetHeightPx = Math.max(180, printableHeightPx - 12);

  const safeBaseW = baseWidthPx > 0 ? baseWidthPx : PRINT_BASE_WIDTH_PX;
  const safeNatH = naturalHeight > 0 ? naturalHeight : 0;

  const scaleW = targetWidthPx / safeBaseW;
  const scaleH = fitToOnePage && safeNatH > 0 ? targetHeightPx / safeNatH : 1;
  const rawScale = Math.min(scaleW, scaleH, 1);
  // Floor to 3 decimals so scaled height/width NEVER rounds up past 1 sheet
  const scale = Math.max(MIN_PRINT_SCALE, Math.floor(rawScale * 1000) / 1000);

  const scaledWidthPx = Math.ceil(safeBaseW * scale);
  const scaledHeightPx = safeNatH > 0 ? Math.ceil(safeNatH * scale) : 0;

  return {
    isLandscape,
    fitToOnePage,
    centerH,
    centerV,
    pageWidthPx,
    pageHeightPx,
    printableWidthPx,
    printableHeightPx,
    targetWidthPx,
    targetHeightPx,
    scale,
    scaledWidthPx,
    scaledHeightPx,
    pageCss: `@page { size: A4 ${isLandscape ? 'landscape' : 'portrait'}; margin: ${topIn}in ${rightIn}in ${bottomIn}in ${leftIn}in; }`,
  };
}

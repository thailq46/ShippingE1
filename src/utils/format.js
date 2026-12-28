export function parseNumeric(value) {
  const raw = String(value ?? '').replace(/[,\s]/g, '');
  if (!raw) return 0;
  const n = Number(raw);
  return Number.isFinite(n) ? n : 0;
}

export function formatQuantity(quantity) {
  return Number(quantity || 0).toLocaleString('vi-VN', {
    maximumFractionDigits: 2,
  });
}

export function dateToInputValue(dateStr) {
  const match = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(
    String(dateStr || '').trim(),
  );
  if (!match) return '';
  return `${match[3]}-${match[2].padStart(2, '0')}-${match[1].padStart(2, '0')}`;
}

export function dateFromInputValue(dateValue) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(dateValue || ''));
  if (!match) return '';
  return `${match[3]}/${match[2]}/${match[1]}`;
}

export function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, (ch) => {
    const map = {
      '&': '&amp;',
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
      "'": '&#39;',
    };
    return map[ch];
  });
}

export function getOperationCellStyleObject(trip, formatKey) {
  const settings = trip?.operationFormatting?.[formatKey];
  if (!settings) return undefined;
  const style = {};
  if (settings.fontFamily) style.fontFamily = settings.fontFamily;
  if (settings.fontSize) style.fontSize = `${settings.fontSize}px`;
  if (settings.bold !== undefined) style.fontWeight = settings.bold ? 700 : 400;
  if (settings.italic !== undefined)
    style.fontStyle = settings.italic ? 'italic' : 'normal';
  if (settings.underline !== undefined)
    style.textDecoration = settings.underline ? 'underline' : 'none';
  if (settings.alignment) style.textAlign = settings.alignment;
  if (settings.fontColor) style.color = settings.fontColor;
  if (settings.fillColor) style.backgroundColor = settings.fillColor;
  return style;
}

export function mixColor(hex, amount) {
  const value = hex.slice(1);
  const channels = [
    parseInt(value.slice(0, 2), 16),
    parseInt(value.slice(2, 4), 16),
    parseInt(value.slice(4, 6), 16),
  ];
  const mixed = channels.map((channel) =>
    amount >= 0
      ? Math.round(channel + (255 - channel) * amount)
      : Math.round(channel * (1 + amount)),
  );
  return `#${mixed.map((c) => c.toString(16).padStart(2, '0')).join('')}`.toUpperCase();
}

export function hslToHex(hue, saturation, lightness) {
  const chroma = (1 - Math.abs(2 * lightness - 1)) * saturation;
  const section = hue / 60;
  const secondary = chroma * (1 - Math.abs((section % 2) - 1));
  let channels;
  if (section < 1) channels = [chroma, secondary, 0];
  else if (section < 2) channels = [secondary, chroma, 0];
  else if (section < 3) channels = [0, chroma, secondary];
  else if (section < 4) channels = [0, secondary, chroma];
  else if (section < 5) channels = [secondary, 0, chroma];
  else channels = [chroma, 0, secondary];
  const offset = lightness - chroma / 2;
  return `#${channels
    .map((channel) =>
      Math.round((channel + offset) * 255)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')}`.toUpperCase();
}

import {useState} from 'react';
import {AlignCenter, AlignLeft, AlignRight} from 'lucide-react';
import {ExcelColorMenu} from './ExcelColorMenu';

export function ExcelMiniToolbar({
  position,
  format,
  onApplyFormat,
  onToggleFormat,
}) {
  const [palette, setPalette] = useState(null);

  if (!position) return null;

  const fontColor = format?.fontColor || '#000000';
  const fillColor = format?.fillColor || '';

  return (
    <>
      <div
        className="excel-mini-toolbar is-visible"
        style={{left: position.left, top: position.top}}
        role="toolbar"
        aria-label="Định dạng ô"
        onClick={(e) => e.stopPropagation()}
      >
        <select
          aria-label="Phông chữ"
          title="Phông chữ"
          value={format?.fontFamily || ''}
          onChange={(e) => onApplyFormat('fontFamily', e.target.value)}
        >
          <option value="">Mặc định</option>
          <option value="Arial">Arial</option>
          <option value="Calibri">Calibri</option>
          <option value="Times New Roman">Times New Roman</option>
        </select>

        <select
          aria-label="Cỡ chữ"
          title="Cỡ chữ"
          value={String(format?.fontSize || '12')}
          onChange={(e) => onApplyFormat('fontSize', e.target.value)}
        >
          {[10, 11, 12, 14, 16, 18, 20].map((s) => (
            <option key={s} value={s}>
              {s}
            </option>
          ))}
        </select>

        <span className="mini-toolbar-divider" />

        <button
          type="button"
          className={`mini-format-button${format?.bold ? ' is-active' : ''}`}
          title="In đậm"
          onClick={() => onToggleFormat('bold')}
        >
          <strong>B</strong>
        </button>
        <button
          type="button"
          className={`mini-format-button${format?.italic ? ' is-active' : ''}`}
          title="In nghiêng"
          onClick={() => onToggleFormat('italic')}
        >
          <em>I</em>
        </button>
        <button
          type="button"
          className={`mini-format-button${format?.underline ? ' is-active' : ''}`}
          title="Gạch chân"
          onClick={() => onToggleFormat('underline')}
        >
          <u>U</u>
        </button>

        <span className="mini-toolbar-divider" />

        <button
          type="button"
          className={`mini-format-button mini-alignment-button${format?.alignment === 'left' ? ' is-active' : ''}`}
          title="Căn trái"
          onClick={() => onApplyFormat('alignment', 'left')}
        >
          <AlignLeft size={16} />
        </button>
        <button
          type="button"
          className={`mini-format-button mini-alignment-button${format?.alignment === 'center' ? ' is-active' : ''}`}
          title="Căn giữa"
          onClick={() => onApplyFormat('alignment', 'center')}
        >
          <AlignCenter size={16} />
        </button>
        <button
          type="button"
          className={`mini-format-button mini-alignment-button${format?.alignment === 'right' ? ' is-active' : ''}`}
          title="Căn phải"
          onClick={() => onApplyFormat('alignment', 'right')}
        >
          <AlignRight size={16} />
        </button>

        <button
          type="button"
          className="mini-color-control"
          title="Màu chữ"
          onClick={(e) => {
            e.stopPropagation();
            const rect = e.currentTarget.getBoundingClientRect();
            setPalette((prev) =>
              prev?.kind === 'fontColor' ? null : {kind: 'fontColor', rect},
            );
          }}
        >
          <strong>A</strong>
          <span
            className="mini-color-indicator"
            style={{backgroundColor: fontColor}}
          />
          <svg
            className="mini-color-chevron"
            viewBox="0 0 12 12"
            aria-hidden="true"
          >
            <path d="m3 4.5 3 3 3-3" />
          </svg>
        </button>

        <button
          type="button"
          className="mini-color-control"
          title="Màu nền"
          onClick={(e) => {
            e.stopPropagation();
            const rect = e.currentTarget.getBoundingClientRect();
            setPalette((prev) =>
              prev?.kind === 'fillColor' ? null : {kind: 'fillColor', rect},
            );
          }}
        >
          <svg
            className="mini-fill-icon"
            viewBox="0 0 20 20"
            aria-hidden="true"
          >
            <path d="m6 3 9 9-3 3-9-9 3-3Zm-4 14h12l-2 2H2v-2Zm12-7 3 3-3 3-3-3 3-3Z" />
            <path d="M14 16h4v3h-4z" />
          </svg>
          <span
            className="mini-color-indicator"
            style={{backgroundColor: fillColor || '#ffffff'}}
          />
          <svg
            className="mini-color-chevron"
            viewBox="0 0 12 12"
            aria-hidden="true"
          >
            <path d="m3 4.5 3 3 3-3" />
          </svg>
        </button>
      </div>

      {palette && (
        <ExcelColorMenu
          kind={palette.kind}
          anchorRect={palette.rect}
          currentColor={palette.kind === 'fontColor' ? fontColor : fillColor}
          onPickColor={(color) => onApplyFormat(palette.kind, color)}
          onClose={() => setPalette(null)}
        />
      )}
    </>
  );
}

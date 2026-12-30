import {useMemo, useState} from 'react';
import {hslToHex, mixColor} from '../../utils/format';

const THEME_COLORS = [
  '#FFFFFF',
  '#000000',
  '#E7E6E6',
  '#44546A',
  '#5B9BD5',
  '#ED7D31',
  '#A5A5A5',
  '#FFC000',
  '#4472C4',
  '#70AD47',
];

const STANDARD_COLORS = [
  '#C00000',
  '#FF0000',
  '#FFC000',
  '#FFFF00',
  '#92D050',
  '#00B050',
  '#00B0F0',
  '#0070C0',
  '#002060',
  '#7030A0',
];

const THEME_TINTS = [0.82, 0.64, 0.4, 0.2, 0, -0.25];
const ROW_LENGTHS = [7, 9, 11, 13, 15, 15, 13, 11, 9];

export function ExcelColorMenu({
  kind,
  anchorRect,
  currentColor,
  onPickColor,
  onClose,
}) {
  const [showDialog, setShowDialog] = useState(false);
  const [tab, setTab] = useState('standard');
  const [selectedColor, setSelectedColor] = useState(currentColor || '#000000');

  const themeSwatches = useMemo(
    () =>
      THEME_TINTS.flatMap((tint) =>
        THEME_COLORS.map((base) => mixColor(base, tint)),
      ),
    [],
  );

  const spectrumRows = useMemo(
    () =>
      ROW_LENGTHS.map((count, rowIndex) => {
        const lightness = 0.92 - (rowIndex / (ROW_LENGTHS.length - 1)) * 0.57;
        return Array.from({length: count}, (_, col) =>
          hslToHex((col / count) * 360, 0.82, lightness),
        );
      }),
    [],
  );

  if (!kind || !anchorRect) return null;

  const menuStyle = {
    left: Math.min(
      Math.max(8, anchorRect.left),
      Math.max(8, window.innerWidth - 266),
    ),
    top:
      anchorRect.bottom + 260 > window.innerHeight
        ? Math.max(8, anchorRect.top - 250)
        : anchorRect.bottom + 5,
  };

  return (
    <>
      {!showDialog && (
        <div
          className="excel-color-menu is-visible"
          style={menuStyle}
          role="dialog"
          aria-label="Color palette"
          onClick={(e) => e.stopPropagation()}
        >
          <div className="excel-color-section-title">Theme Colors</div>
          <div className="excel-color-grid">
            {themeSwatches.map((color, idx) => (
              <button
                key={`${color}-${idx}`}
                type="button"
                className="excel-color-swatch"
                style={{backgroundColor: color}}
                title={color}
                onClick={() => {
                  onPickColor(color);
                  onClose();
                }}
              />
            ))}
          </div>

          <div className="excel-color-section-title" style={{marginTop: 10}}>
            Standard Colors
          </div>
          <div className="excel-color-grid">
            {STANDARD_COLORS.map((color) => (
              <button
                key={color}
                type="button"
                className="excel-color-swatch"
                style={{backgroundColor: color}}
                title={color}
                onClick={() => {
                  onPickColor(color);
                  onClose();
                }}
              />
            ))}
          </div>

          <div className="excel-color-menu-divider" />
          <button
            type="button"
            className="excel-color-menu-action"
            onClick={() => {
              setSelectedColor(
                /^#[0-9a-f]{6}$/i.test(currentColor || '')
                  ? currentColor.toUpperCase()
                  : kind === 'fillColor'
                    ? '#FFFFFF'
                    : '#000000',
              );
              setShowDialog(true);
            }}
          >
            <span className="excel-color-action-icon" aria-hidden="true" />
            More Colors...
          </button>

          {kind === 'fontColor' ? (
            <button
              type="button"
              className="excel-color-menu-action"
              onClick={() => {
                onPickColor('#000000');
                onClose();
              }}
            >
              <span className="excel-color-action-icon" aria-hidden="true" />
              Automatic
            </button>
          ) : (
            <button
              type="button"
              className="excel-color-menu-action"
              onClick={() => {
                onPickColor('');
                onClose();
              }}
            >
              <span className="excel-color-action-icon" aria-hidden="true" />
              No Fill
            </button>
          )}
        </div>
      )}

      {showDialog && (
        <div
          className="excel-colors-overlay"
          onClick={(e) => {
            if (e.target === e.currentTarget) {
              setShowDialog(false);
              onClose();
            }
          }}
        >
          <section
            className="excel-colors-dialog"
            role="dialog"
            aria-modal="true"
            aria-label="Colors"
          >
            <header className="excel-colors-titlebar">
              <span>Colors</span>
              <button
                type="button"
                className="excel-colors-close"
                onClick={() => {
                  setShowDialog(false);
                  onClose();
                }}
              >
                ×
              </button>
            </header>
            <div className="excel-colors-body">
              <div>
                <div className="excel-color-tabs" role="tablist">
                  <button
                    type="button"
                    className={`excel-color-tab${tab === 'standard' ? ' is-active' : ''}`}
                    onClick={() => setTab('standard')}
                  >
                    Standard
                  </button>
                  <button
                    type="button"
                    className={`excel-color-tab${tab === 'custom' ? ' is-active' : ''}`}
                    onClick={() => setTab('custom')}
                  >
                    Custom
                  </button>
                </div>

                {tab === 'standard' ? (
                  <div className="excel-color-panel">
                    <div className="excel-color-section-title">
                      Select a color
                    </div>
                    <div className="excel-spectrum">
                      {spectrumRows.map((row, rIdx) => (
                        <div className="excel-spectrum-row" key={rIdx}>
                          {row.map((color) => (
                            <button
                              key={color}
                              type="button"
                              className={`excel-spectrum-swatch${color === selectedColor ? ' is-selected' : ''}`}
                              style={{backgroundColor: color}}
                              onClick={() => setSelectedColor(color)}
                            />
                          ))}
                        </div>
                      ))}
                    </div>
                  </div>
                ) : (
                  <div className="excel-color-panel">
                    <div className="excel-color-section-title">
                      Custom color
                    </div>
                    <div className="excel-color-custom-picker">
                      <input
                        type="color"
                        value={selectedColor}
                        onChange={(e) =>
                          setSelectedColor(e.target.value.toUpperCase())
                        }
                      />
                      <span>Hex value</span>
                    </div>
                    <input
                      className="excel-color-hex-field"
                      type="text"
                      maxLength={7}
                      value={selectedColor}
                      onChange={(e) => {
                        const val = e.target.value.trim();
                        if (/^#[0-9a-f]{6}$/i.test(val)) {
                          setSelectedColor(val.toUpperCase());
                        }
                      }}
                    />
                  </div>
                )}

                <div className="excel-color-current-new">
                  <div>
                    New
                    <div
                      className="excel-color-preview"
                      style={{backgroundColor: selectedColor}}
                    />
                  </div>
                  <div>
                    Current
                    <div
                      className="excel-color-preview"
                      style={{backgroundColor: currentColor || '#ffffff'}}
                    />
                  </div>
                </div>
              </div>

              <div className="excel-color-buttons">
                <button
                  type="button"
                  className="excel-color-dialog-button is-primary"
                  onClick={() => {
                    onPickColor(selectedColor);
                    setShowDialog(false);
                    onClose();
                  }}
                >
                  OK
                </button>
                <button
                  type="button"
                  className="excel-color-dialog-button"
                  onClick={() => {
                    setShowDialog(false);
                    onClose();
                  }}
                >
                  Cancel
                </button>
              </div>
            </div>
          </section>
        </div>
      )}
    </>
  );
}

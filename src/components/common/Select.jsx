import {Check, ChevronDown, Search} from 'lucide-react';
import {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import {createPortal} from 'react-dom';

function splitCodeLabel(label) {
  const str = String(label ?? '');
  const parts = str.split(' — ');
  if (parts.length === 2 && parts[0].trim().length <= 14) {
    return {code: parts[0].trim(), text: parts[1].trim()};
  }
  return {code: '', text: str};
}

export function Select({
  id,
  value,
  options = [],
  onChange,
  placeholder = 'Chọn...',
  disabled = false,
  className = '',
  size = 'default', // 'default' | 'compact' | 'pill'
  searchable,
  searchPlaceholder = 'Tìm nhanh...',
  ariaLabel,
  menuMinWidth = 220,
  menuClassName = '',
}) {
  const triggerRef = useRef(null);
  const menuRef = useRef(null);
  const searchInputRef = useRef(null);
  const activeOptionRef = useRef(null);

  const [open, setOpen] = useState(false);
  const [visible, setVisible] = useState(false);
  const [menuStyle, setMenuStyle] = useState(null);
  const [query, setQuery] = useState('');
  const [highlightedIdx, setHighlightedIdx] = useState(0);

  const enableSearch = searchable ?? options.length >= 8;

  const normalizedOptions = useMemo(
    () =>
      options.map((opt) => {
        if (typeof opt === 'string') {
          return {value: opt, label: opt, code: '', text: opt, badge: ''};
        }
        const split =
          opt.code !== undefined
            ? {code: opt.code, text: opt.text ?? opt.label}
            : splitCodeLabel(opt.label);
        return {
          value: opt.value,
          label: opt.label,
          code: split.code,
          text: split.text,
          badge: opt.badge || '',
          dot: opt.dot || '',
          disabled: Boolean(opt.disabled),
        };
      }),
    [options],
  );

  const selectedOption = useMemo(
    () => normalizedOptions.find((o) => o.value === value) || null,
    [normalizedOptions, value],
  );

  const filteredOptions = useMemo(() => {
    const kw = query.trim().toLowerCase();
    if (!kw) return normalizedOptions;
    return normalizedOptions.filter(
      (o) =>
        String(o.label).toLowerCase().includes(kw) ||
        String(o.value).toLowerCase().includes(kw) ||
        String(o.text).toLowerCase().includes(kw) ||
        String(o.code).toLowerCase().includes(kw),
    );
  }, [normalizedOptions, query]);

  const computePosition = useCallback(() => {
    const trigger = triggerRef.current;
    if (!trigger) return;
    const rect = trigger.getBoundingClientRect();
    const gap = 6;
    const viewportH = window.innerHeight;
    const viewportW = window.innerWidth;
    const spaceBelow = viewportH - rect.bottom - gap - 10;
    const spaceAbove = rect.top - gap - 10;
    const desiredMaxH = Math.min(
      320,
      enableSearch ? 340 : normalizedOptions.length * 40 + 16,
    );
    const openAbove = spaceBelow < 210 && spaceAbove > spaceBelow;
    const maxHeight = Math.max(
      140,
      Math.min(desiredMaxH, openAbove ? spaceAbove : spaceBelow),
    );
    const width = Math.max(rect.width, menuMinWidth);
    const maxLeft = Math.max(8, viewportW - width - 8);
    const left = Math.min(Math.max(8, rect.left), maxLeft);

    setMenuStyle({
      left,
      width,
      maxHeight,
      top: openAbove ? undefined : rect.bottom + gap,
      bottom: openAbove ? viewportH - rect.top + gap : undefined,
      transformOrigin: openAbove ? 'bottom left' : 'top left',
    });
  }, [enableSearch, menuMinWidth, normalizedOptions.length]);

  const closeMenu = useCallback(() => {
    setVisible(false);
    setOpen(false);
    setQuery('');
  }, []);

  const openMenu = useCallback(() => {
    if (disabled) return;
    computePosition();
    setQuery('');
    const idx = Math.max(
      0,
      normalizedOptions.findIndex((o) => o.value === value),
    );
    setHighlightedIdx(idx);
    setOpen(true);
    requestAnimationFrame(() => setVisible(true));
  }, [disabled, computePosition, normalizedOptions, value]);

  useEffect(() => {
    if (!open) return undefined;
    const handleOutside = (e) => {
      if (
        triggerRef.current?.contains(e.target) ||
        menuRef.current?.contains(e.target)
      ) {
        return;
      }
      closeMenu();
    };
    const handleKey = (e) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        closeMenu();
        triggerRef.current?.focus();
      }
    };
    const handleReposition = (e) => {
      if (menuRef.current?.contains(e.target)) return;
      computePosition();
    };

    document.addEventListener('mousedown', handleOutside);
    window.addEventListener('keydown', handleKey, true);
    window.addEventListener('resize', handleReposition);
    window.addEventListener('scroll', handleReposition, true);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      window.removeEventListener('keydown', handleKey, true);
      window.removeEventListener('resize', handleReposition);
      window.removeEventListener('scroll', handleReposition, true);
    };
  }, [open, closeMenu, computePosition]);

  useEffect(() => {
    if (!open) return;
    if (enableSearch) {
      window.setTimeout(() => searchInputRef.current?.focus(), 20);
    } else {
      window.setTimeout(
        () => activeOptionRef.current?.scrollIntoView({block: 'nearest'}),
        20,
      );
    }
  }, [open, enableSearch]);

  useEffect(() => {
    if (highlightedIdx >= filteredOptions.length) {
      setHighlightedIdx(Math.max(0, filteredOptions.length - 1));
    }
  }, [filteredOptions.length, highlightedIdx]);

  const selectOption = (opt) => {
    if (!opt || opt.disabled) return;
    onChange?.(opt.value);
    closeMenu();
    triggerRef.current?.focus();
  };

  const handleKeyNavigation = (e) => {
    if (!open) {
      if (
        e.key === 'ArrowDown' ||
        e.key === 'ArrowUp' ||
        e.key === 'Enter' ||
        e.key === ' '
      ) {
        e.preventDefault();
        openMenu();
      }
      return;
    }

    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setHighlightedIdx((prev) =>
        filteredOptions.length > 0 ? (prev + 1) % filteredOptions.length : 0,
      );
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setHighlightedIdx((prev) =>
        filteredOptions.length > 0
          ? (prev - 1 + filteredOptions.length) % filteredOptions.length
          : 0,
      );
    } else if (e.key === 'Enter') {
      e.preventDefault();
      const target = filteredOptions[highlightedIdx];
      if (target) selectOption(target);
    }
  };

  return (
    <>
      <button
        ref={triggerRef}
        id={id}
        type="button"
        disabled={disabled}
        role="combobox"
        aria-haspopup="listbox"
        aria-expanded={open}
        aria-label={ariaLabel}
        className={`ui-select-trigger is-${size}${open ? ' is-open' : ''}${className ? ` ${className}` : ''}`}
        onClick={() => (open ? closeMenu() : openMenu())}
        onKeyDown={handleKeyNavigation}
      >
        <span className="ui-select-value">
          {selectedOption ? (
            <>
              {selectedOption.dot && (
                <span
                  className="ui-select-dot"
                  style={{backgroundColor: selectedOption.dot}}
                  aria-hidden="true"
                />
              )}
              {selectedOption.code && (
                <span className="ui-select-code">{selectedOption.code}</span>
              )}
              <span className="ui-select-text">
                {selectedOption.code
                  ? selectedOption.text
                  : selectedOption.label}
              </span>
              {selectedOption.badge && (
                <span className="ui-select-badge">{selectedOption.badge}</span>
              )}
            </>
          ) : (
            <span className="ui-select-placeholder">{placeholder}</span>
          )}
        </span>
        <ChevronDown
          size={size === 'pill' ? 13 : 15}
          className="ui-select-chevron"
          aria-hidden="true"
        />
      </button>

      {open &&
        menuStyle &&
        createPortal(
          <div
            ref={menuRef}
            className={`ui-select-menu${visible ? ' is-visible' : ''}${menuClassName ? ` ${menuClassName}` : ''}`}
            style={{
              left: menuStyle.left,
              top: menuStyle.top,
              bottom: menuStyle.bottom,
              width: menuStyle.width,
              maxHeight: menuStyle.maxHeight,
              transformOrigin: menuStyle.transformOrigin,
            }}
            onKeyDown={handleKeyNavigation}
          >
            {enableSearch && (
              <div className="ui-select-search">
                <Search size={14} aria-hidden="true" />
                <input
                  ref={searchInputRef}
                  type="text"
                  placeholder={searchPlaceholder}
                  value={query}
                  onChange={(e) => {
                    setQuery(e.target.value);
                    setHighlightedIdx(0);
                  }}
                />
              </div>
            )}

            <div className="ui-select-list" role="listbox">
              {filteredOptions.length === 0 ? (
                <div className="ui-select-empty">Không có kết quả phù hợp</div>
              ) : (
                filteredOptions.map((opt, idx) => {
                  const isSelected = opt.value === value;
                  const isHighlighted = idx === highlightedIdx;
                  return (
                    <button
                      key={opt.value}
                      ref={isSelected ? activeOptionRef : null}
                      type="button"
                      role="option"
                      aria-selected={isSelected}
                      disabled={opt.disabled}
                      className={`ui-select-option${isSelected ? ' is-selected' : ''}${isHighlighted ? ' is-highlighted' : ''}`}
                      onMouseEnter={() => setHighlightedIdx(idx)}
                      onClick={() => selectOption(opt)}
                    >
                      <span className="ui-select-option-main">
                        {opt.dot && (
                          <span
                            className="ui-select-dot"
                            style={{backgroundColor: opt.dot}}
                            aria-hidden="true"
                          />
                        )}
                        {opt.code && (
                          <span className="ui-select-code is-in-menu">
                            {opt.code}
                          </span>
                        )}
                        <span className="ui-select-option-text">
                          {opt.code ? opt.text : opt.label}
                        </span>
                        {opt.badge && (
                          <span className="ui-select-badge">{opt.badge}</span>
                        )}
                      </span>
                      {isSelected && (
                        <Check
                          size={14}
                          className="ui-select-check"
                          aria-hidden="true"
                        />
                      )}
                    </button>
                  );
                })
              )}
            </div>
          </div>,
          document.body,
        )}
    </>
  );
}

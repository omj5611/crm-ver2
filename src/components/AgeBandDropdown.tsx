import { createPortal } from 'react-dom';
import { useEffect, useLayoutEffect, useRef, useState } from 'react';

type AgeBandDropdownProps = {
  filterKey: string;
  label: string;
  value: string;
  displayValue: string;
  options: readonly string[];
  isOpen: boolean;
  customMin: string;
  customMax: string;
  onToggle: () => void;
  onSelectOption: (option: string) => void;
  onCustomMinChange: (nextValue: string) => void;
  onCustomMaxChange: (nextValue: string) => void;
  onReset: () => void;
  onClose: () => void;
};

type MenuPosition = {
  left: number;
  top: number;
  maxHeight: number;
};

const EDGE_PADDING = 16;
const GAP = 8;
const MIN_MENU_WIDTH = 320;
const MAX_MENU_HEIGHT = 360;

export function AgeBandDropdown({
  filterKey,
  label,
  value,
  displayValue,
  options,
  isOpen,
  customMin,
  customMax,
  onToggle,
  onSelectOption,
  onCustomMinChange,
  onCustomMaxChange,
  onReset,
  onClose,
}: AgeBandDropdownProps) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const [menuPosition, setMenuPosition] = useState<MenuPosition | null>(null);
  const isDirectSelected = value === '직접 설정';

  useEffect(() => {
    if (!isOpen) return;

    const handlePointerDown = (event: PointerEvent) => {
      const target = event.target;
      if (!(target instanceof HTMLElement)) return;
      if (rootRef.current?.contains(target) || menuRef.current?.contains(target)) return;
      onClose();
    };

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') onClose();
    };

    document.addEventListener('pointerdown', handlePointerDown);
    window.addEventListener('keydown', handleKeyDown);

    return () => {
      document.removeEventListener('pointerdown', handlePointerDown);
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [isOpen, onClose]);

  useLayoutEffect(() => {
    if (!isOpen) {
      setMenuPosition(null);
      return;
    }

    const updatePosition = () => {
      const root = rootRef.current;
      const menu = menuRef.current;
      if (!root || !menu) return;

      const rootRect = root.getBoundingClientRect();
      const menuRect = menu.getBoundingClientRect();
      const width = Math.min(Math.max(menuRect.width || MIN_MENU_WIDTH, MIN_MENU_WIDTH), window.innerWidth - EDGE_PADDING * 2);
      const height = Math.min(Math.max(menuRect.height || 0, 0), MAX_MENU_HEIGHT);

      let left = rootRect.left;
      left = Math.min(left, window.innerWidth - width - EDGE_PADDING);
      left = Math.max(left, EDGE_PADDING);

      let top = rootRect.bottom + GAP;
      const preferredBottom = top + height;
      if (preferredBottom > window.innerHeight - EDGE_PADDING) {
        const aboveTop = rootRect.top - GAP - height;
        top = aboveTop >= EDGE_PADDING ? aboveTop : Math.max(EDGE_PADDING, window.innerHeight - height - EDGE_PADDING);
      }

      const maxHeight = Math.max(120, window.innerHeight - top - EDGE_PADDING);
      setMenuPosition({ left, top, maxHeight });
    };

    updatePosition();
    window.addEventListener('resize', updatePosition);
    window.addEventListener('scroll', updatePosition, true);

    return () => {
      window.removeEventListener('resize', updatePosition);
      window.removeEventListener('scroll', updatePosition, true);
    };
  }, [isOpen, value]);

  const menu = isOpen
    ? createPortal(
        <div
          ref={menuRef}
          className="filter-dropdown__menu filter-dropdown__menu--age-band"
          role="menu"
          aria-label={`${label} 메뉴`}
          style={
            menuPosition
              ? {
                  position: 'fixed',
                  left: `${menuPosition.left}px`,
                  top: `${menuPosition.top}px`,
                  maxHeight: `${menuPosition.maxHeight}px`,
                  opacity: 1,
                  transform: 'none',
                  pointerEvents: 'auto',
                }
              : {
                  position: 'fixed',
                  left: '-9999px',
                  top: '-9999px',
                  opacity: 0,
                  pointerEvents: 'none',
                }
          }
        >
          <div className="age-band-dropdown__list">
            {options.map((option) => {
              const isSelected = option === value;
              return (
                <button
                  key={option}
                  type="button"
                  className={`age-band-dropdown__item ${isSelected ? 'age-band-dropdown__item--active' : ''}`}
                  role="menuitem"
                  onClick={() => {
                    onSelectOption(option);
                    if (option !== '직접 설정') onClose();
                  }}
                >
                  {option}
                </button>
              );
            })}
          </div>

          {isDirectSelected ? (
            <div className="age-band-dropdown__direct">
              <div className="age-band-dropdown__heading">직접 설정</div>
              <div className="age-band-dropdown__fields">
                <label className="age-band-dropdown__field">
                  <span className="age-band-dropdown__field-label">최소 나이</span>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={customMin}
                    onChange={(event) => onCustomMinChange(event.target.value.replace(/[^\d]/g, ''))}
                    placeholder="예: 20"
                  />
                </label>
                <label className="age-band-dropdown__field">
                  <span className="age-band-dropdown__field-label">최대 나이</span>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={customMax}
                    onChange={(event) => onCustomMaxChange(event.target.value.replace(/[^\d]/g, ''))}
                    placeholder="예: 29"
                  />
                </label>
              </div>
            </div>
          ) : null}

          <div className="age-band-dropdown__actions">
            <button type="button" className="filter-dropdown__reset" onClick={onReset}>
              초기화
            </button>
            <button type="button" className="filter-dropdown__apply" onClick={onClose}>
              적용
            </button>
          </div>
        </div>,
        document.body,
      )
    : null;

  return (
    <div ref={rootRef} className={`filter-dropdown filter-dropdown--multi ${isOpen ? 'filter-dropdown--open' : ''}`} data-filter-key={filterKey}>
      <button
        type="button"
        className={`filter-chip ${value !== '전체' ? 'filter-chip--active' : ''}`}
        aria-haspopup="menu"
        aria-expanded={isOpen}
        onClick={onToggle}
      >
        <span className="filter-chip__label">{displayValue}</span>
        <span className="filter-chip__arrow" aria-hidden="true">
          ▾
        </span>
      </button>

      {menu}
    </div>
  );
}

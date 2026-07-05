import { createPortal } from 'react-dom';
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';

type InterestGroup = {
  id: string;
  label: string;
  options: string[];
};

type InterestHierarchyDropdownProps = {
  filterKey: string;
  label: string;
  values: string[];
  groups: InterestGroup[];
  isOpen: boolean;
  searchQuery: string;
  activeGroupId: string | null;
  onToggle: () => void;
  onSearchQueryChange: (nextValue: string) => void;
  onActiveGroupChange: (nextGroupId: string) => void;
  onToggleOption: (option: string) => void;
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
const MIN_MENU_WIDTH = 640;
const MAX_MENU_HEIGHT = 360;

export function InterestHierarchyDropdown({
  filterKey,
  label,
  values,
  groups,
  isOpen,
  searchQuery,
  activeGroupId,
  onToggle,
  onSearchQueryChange,
  onActiveGroupChange,
  onToggleOption,
  onReset,
  onClose,
}: InterestHierarchyDropdownProps) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const [menuPosition, setMenuPosition] = useState<MenuPosition | null>(null);
  const normalizedQuery = searchQuery.trim().toLowerCase();

  const visibleGroups = useMemo(
    () =>
      groups.filter((group) => {
        if (!normalizedQuery) return true;
        return group.label.toLowerCase().includes(normalizedQuery) || group.options.some((option) => option.toLowerCase().includes(normalizedQuery));
      }),
    [groups, normalizedQuery],
  );

  const activeGroup =
    visibleGroups.find((group) => group.id === activeGroupId) ??
    groups.find((group) => group.id === activeGroupId) ??
    visibleGroups[0] ??
    groups[0] ??
    null;

  const visibleOptions = useMemo(() => {
    if (!activeGroup) return [];
    return activeGroup.options.filter((option) => !normalizedQuery || option.toLowerCase().includes(normalizedQuery));
  }, [activeGroup, normalizedQuery]);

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
  }, [isOpen, activeGroup?.id, visibleOptions.length, visibleGroups.length]);

  const menu = isOpen
    ? createPortal(
        <div
          ref={menuRef}
          className="filter-dropdown__menu filter-dropdown__menu--interest-hierarchy"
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
          <label className="interest-dropdown__search" aria-label={`${label} 검색`}>
            <img src="/assets/search.svg" alt="" aria-hidden="true" className="interest-dropdown__search-icon" />
            <input
              type="text"
              value={searchQuery}
              onChange={(event) => onSearchQueryChange(event.target.value)}
              placeholder={`${label} 검색`}
            />
          </label>

          <div className="interest-dropdown__layout">
            <div className="interest-dropdown__column interest-dropdown__column--primary">
              <div className="interest-dropdown__heading">1차 카테고리</div>
              <div className="interest-dropdown__list">
                {visibleGroups.length ? (
                  visibleGroups.map((group) => {
                    const isActive = activeGroup?.id === group.id;
                  return (
                    <button
                      key={group.id}
                      type="button"
                      className={`interest-dropdown__item ${isActive ? 'interest-dropdown__item--active' : ''}`}
                        onClick={() => onActiveGroupChange(group.id)}
                      >
                        {group.label}
                      </button>
                    );
                  })
                ) : (
                  <div className="interest-dropdown__empty">검색 결과가 없습니다.</div>
                )}
              </div>
            </div>

            <div className="interest-dropdown__column interest-dropdown__column--secondary">
              <div className="interest-dropdown__heading">2차 카테고리</div>
              <div className="interest-dropdown__list">
                {visibleOptions.length ? (
                  visibleOptions.map((option) => {
                    const isActive = values.includes(option);
                    return (
                      <button
                        key={option}
                        type="button"
                        className={`interest-dropdown__item interest-dropdown__item--secondary ${isActive ? 'interest-dropdown__item--active' : ''}`}
                        role="menuitem"
                        aria-pressed={isActive}
                        onClick={() => onToggleOption(option)}
                      >
                        {option}
                      </button>
                    );
                  })
                ) : (
                  <div className="interest-dropdown__empty">해당 카테고리에 값이 없습니다.</div>
                )}
              </div>
            </div>
          </div>

          <div className="interest-dropdown__actions">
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
        className={`filter-chip ${values.length ? 'filter-chip--active' : ''}`}
        aria-haspopup="menu"
        aria-expanded={isOpen}
        onClick={onToggle}
      >
        <span className="filter-chip__label">{values.length ? (values.length === 1 ? values[0] : `${values[0]} 외 ${values.length - 1}`) : '관심분야'}</span>
        <span className="filter-chip__arrow" aria-hidden="true">
          ▾
        </span>
      </button>

      {menu}
    </div>
  );
}

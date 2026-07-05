import { createPortal } from 'react-dom';
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';

type BusinessCourseGroup = {
  id: string;
  label: string;
  courses: string[];
};

type BusinessCourseMultiSelectDropdownProps = {
  filterKey: string;
  label: string;
  value: string;
  groups: BusinessCourseGroup[];
  isOpen: boolean;
  searchQuery: string;
  selectedOptions: string[];
  activeGroupId: string | null;
  onToggle: () => void;
  onSearchQueryChange: (nextValue: string) => void;
  onActiveGroupChange: (nextGroupId: string) => void;
  onToggleOption: (course: string) => void;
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
const MIN_MENU_WIDTH = 660;
const MAX_MENU_HEIGHT = 380;

export function BusinessCourseMultiSelectDropdown({
  filterKey,
  label,
  value,
  groups,
  isOpen,
  searchQuery,
  selectedOptions,
  activeGroupId,
  onToggle,
  onSearchQueryChange,
  onActiveGroupChange,
  onToggleOption,
  onReset,
  onClose,
}: BusinessCourseMultiSelectDropdownProps) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const [menuPosition, setMenuPosition] = useState<MenuPosition | null>(null);
  const normalizedQuery = searchQuery.trim().toLowerCase();

  const visibleGroups = useMemo(
    () =>
      groups.filter((group) => {
        if (!normalizedQuery) return true;
        return group.label.toLowerCase().includes(normalizedQuery) || group.courses.some((course) => course.toLowerCase().includes(normalizedQuery));
      }),
    [groups, normalizedQuery],
  );

  const activeGroup =
    visibleGroups.find((group) => group.id === activeGroupId) ??
    groups.find((group) => group.id === activeGroupId) ??
    visibleGroups[0] ??
    groups[0] ??
    null;

  const activeCourses = useMemo(() => {
    if (!activeGroup) return [];
    return activeGroup.courses.filter((course) => !normalizedQuery || course.toLowerCase().includes(normalizedQuery));
  }, [activeGroup, normalizedQuery]);

  const selectedCountByGroup = (group: BusinessCourseGroup) => group.courses.filter((course) => selectedOptions.includes(course)).length;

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
  }, [isOpen, activeGroup?.id, activeCourses.length, visibleGroups.length]);

  const menu = isOpen
    ? createPortal(
        <div
          ref={menuRef}
          className="filter-dropdown__menu filter-dropdown__menu--business-course"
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
                  zIndex: 6400,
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
          <label className="business-course-picker__search" aria-label={`${label} 검색`}>
            <img src="/assets/search.svg" alt="" aria-hidden="true" className="business-course-picker__search-icon" />
            <input
              type="text"
              value={searchQuery}
              onChange={(event) => onSearchQueryChange(event.target.value)}
              placeholder={`${label} 검색`}
            />
          </label>

          <div className="business-course-picker__layout">
            <div className="business-course-picker__column business-course-picker__column--business">
              <div className="business-course-picker__heading">사업</div>
              <div className="business-course-picker__list">
                {visibleGroups.length ? (
                  visibleGroups.map((group) => {
                    const isActive = activeGroup?.id === group.id;
                    const selectedCount = selectedCountByGroup(group);
                    return (
                      <button
                        key={group.id}
                        type="button"
                        className={`business-course-picker__item ${isActive ? 'business-course-picker__item--active' : ''}`}
                        onClick={() => onActiveGroupChange(group.id)}
                      >
                        <span className="business-course-picker__item-label">{group.label}</span>
                        {selectedCount ? <span className="business-course-picker__count">{selectedCount}</span> : null}
                      </button>
                    );
                  })
                ) : (
                  <div className="business-course-picker__empty">검색 결과가 없습니다.</div>
                )}
              </div>
            </div>

            <div className="business-course-picker__column business-course-picker__column--course">
              <div className="business-course-picker__heading">교육과정</div>
              <div className="business-course-picker__list">
                {activeCourses.length ? (
                  activeCourses.map((course) => {
                    const isChecked = selectedOptions.includes(course);
                    return (
                      <label
                        key={course}
                        className={`business-course-picker__course ${isChecked ? 'business-course-picker__course--active' : ''}`}
                      >
                        <input type="checkbox" checked={isChecked} onChange={() => onToggleOption(course)} />
                        <span className="business-course-picker__checkbox" aria-hidden="true" />
                        <span className="business-course-picker__course-label">{course}</span>
                      </label>
                    );
                  })
                ) : (
                  <div className="business-course-picker__empty">등록된 교육과정이 없습니다.</div>
                )}
              </div>
            </div>
          </div>

          <div className="business-course-picker__actions">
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
        className={`filter-chip ${selectedOptions.length ? 'filter-chip--active' : ''}`}
        aria-haspopup="menu"
        aria-expanded={isOpen}
        onClick={onToggle}
      >
        <span className="filter-chip__label">{value}</span>
        <span className="filter-chip__arrow" aria-hidden="true">
          ▾
        </span>
      </button>

      {menu}
    </div>
  );
}

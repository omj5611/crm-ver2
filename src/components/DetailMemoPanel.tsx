import { createPortal } from 'react-dom';
import { useEffect, useLayoutEffect, useRef, useState, type KeyboardEvent, type RefObject } from 'react';

export type DetailMemoPanelItem = {
  id: string;
  date: string;
  author: string;
  body: string;
  onEdit?: () => void;
  onDelete?: () => void;
};

type TextareaComposer = {
  mode: 'textarea';
  title: string;
  submitLabel: string;
  value: string;
  onChange: (value: string) => void;
  onSubmit: () => void;
  placeholder: string;
  rows?: number;
  inputRef?: RefObject<HTMLTextAreaElement>;
  onKeyDown?: (event: KeyboardEvent<HTMLTextAreaElement>) => void;
};

type ActionComposer = {
  mode: 'action';
  title: string;
  submitLabel: string;
  onSubmit: () => void;
};

type DetailMemoPanelComposer = TextareaComposer | ActionComposer;

function MemoTooltipButton({
  className,
  ariaLabel,
  tooltip,
  onClick,
  pressed,
  children,
}: {
  className: string;
  ariaLabel: string;
  tooltip: string;
  onClick: () => void;
  pressed?: boolean;
  children: React.ReactNode;
}) {
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const tooltipRef = useRef<HTMLDivElement | null>(null);
  const [isTooltipOpen, setIsTooltipOpen] = useState(false);
  const [tooltipStyle, setTooltipStyle] = useState<{ left: number; top: number } | null>(null);

  const updateTooltipPosition = () => {
    const anchor = buttonRef.current;
    const tooltipElement = tooltipRef.current;
    if (!anchor || !tooltipElement || typeof window === 'undefined') return;

    const anchorRect = anchor.getBoundingClientRect();
    const tooltipRect = tooltipElement.getBoundingClientRect();
    const viewportGap = 12;
    const offset = 10;
    const maxLeft = Math.max(viewportGap, window.innerWidth - viewportGap - tooltipRect.width);
    const maxTop = Math.max(viewportGap, window.innerHeight - viewportGap - tooltipRect.height);

    let left = anchorRect.left + anchorRect.width / 2 - tooltipRect.width / 2;
    left = Math.min(Math.max(left, viewportGap), maxLeft);

    let top = anchorRect.top - tooltipRect.height - offset;
    if (top < viewportGap) {
      top = anchorRect.bottom + offset;
    }
    top = Math.min(Math.max(top, viewportGap), maxTop);

    setTooltipStyle({ left, top });
  };

  useLayoutEffect(() => {
    if (!isTooltipOpen) return;
    updateTooltipPosition();
  }, [isTooltipOpen, tooltip]);

  useEffect(() => {
    if (!isTooltipOpen) return;

    const handleViewportChange = () => updateTooltipPosition();

    window.addEventListener('resize', handleViewportChange);
    window.addEventListener('scroll', handleViewportChange, true);

    return () => {
      window.removeEventListener('resize', handleViewportChange);
      window.removeEventListener('scroll', handleViewportChange, true);
    };
  }, [isTooltipOpen, tooltip]);

  return (
    <>
      <button
        ref={buttonRef}
        type="button"
        className={className}
        aria-label={ariaLabel}
        aria-pressed={pressed ?? false}
        onClick={onClick}
        onMouseEnter={() => setIsTooltipOpen(true)}
        onFocus={() => setIsTooltipOpen(true)}
        onMouseLeave={() => setIsTooltipOpen(false)}
        onBlur={() => setIsTooltipOpen(false)}
      >
        {children}
      </button>
      {isTooltipOpen && typeof document !== 'undefined'
        ? createPortal(
            <div
              ref={tooltipRef}
              className="company-detail__memo-floating-tooltip"
              style={{
                left: `${tooltipStyle?.left ?? 0}px`,
                top: `${tooltipStyle?.top ?? 0}px`,
                visibility: tooltipStyle ? 'visible' : 'hidden',
              }}
              role="tooltip"
            >
              {tooltip}
            </div>,
            document.body,
          )
        : null}
    </>
  );
}

export function DetailMemoPanel({
  ariaLabel,
  title = '메모',
  note,
  items,
  emptyMessage,
  collapsed,
  onToggleCollapsed,
  loading = false,
  composer,
}: {
  ariaLabel: string;
  title?: string;
  note?: string;
  items: DetailMemoPanelItem[];
  emptyMessage: string;
  collapsed: boolean;
  onToggleCollapsed: (next: boolean) => void;
  loading?: boolean;
  composer?: DetailMemoPanelComposer;
}) {
  return (
    <aside className={`company-detail-memo-panel ${collapsed ? 'company-detail-memo-panel--collapsed' : ''}`} aria-label={ariaLabel}>
      {collapsed ? (
        <MemoTooltipButton
          className="company-detail__memo-floating-toggle company-detail__memo-floating-toggle--collapsed"
          ariaLabel="메모 열기"
          tooltip="메모 열기"
          pressed={collapsed}
          onClick={() => onToggleCollapsed(false)}
        >
          <img src="/assets/pannel.svg" alt="" aria-hidden="true" className="company-detail__memo-floating-toggle-icon" />
        </MemoTooltipButton>
      ) : null}

      <div className="company-detail__memo-section">
        <div className="company-detail__memo-title-row">
          <div className="company-detail__memo-title">{title}</div>
          <MemoTooltipButton
            className="company-detail__memo-toggle"
            ariaLabel="메모 닫기"
            tooltip="메모 닫기"
            onClick={() => onToggleCollapsed(true)}
          >
            <img src="/assets/pannel.svg" alt="" aria-hidden="true" className="company-detail__memo-toggle-icon" />
          </MemoTooltipButton>
        </div>

        {note ? <div className="company-detail__memo-note">{note}</div> : null}

        {!collapsed ? (
          <>
            <div className="company-detail__memo-list">
              {loading ? (
                <div className="company-detail__memo-empty">메모를 불러오는 중입니다.</div>
              ) : items.length ? (
                items.map((item) => (
                  <article key={item.id} className="company-detail__memo-item">
                    <div className="company-detail__memo-head">
                      <div className="company-detail__memo-meta">
                        <span className="company-detail__memo-date">{item.date}</span>
                        <span className="company-detail__memo-author">{item.author}</span>
                      </div>
                      {item.onEdit || item.onDelete ? (
                        <div className="company-detail__memo-actions">
                          {item.onEdit ? (
                            <button type="button" className="company-detail__memo-action" aria-label="메모 편집" onClick={item.onEdit}>
                              <img src="/assets/edit.svg" alt="" aria-hidden="true" className="company-detail__memo-action-icon" />
                            </button>
                          ) : null}
                          {item.onDelete ? (
                            <button type="button" className="company-detail__memo-action" aria-label="메모 삭제" onClick={item.onDelete}>
                              <img src="/assets/trash.svg" alt="" aria-hidden="true" className="company-detail__memo-action-icon" />
                            </button>
                          ) : null}
                        </div>
                      ) : null}
                    </div>
                    <div className="company-detail__memo-body">{item.body}</div>
                  </article>
                ))
              ) : (
                <div className="company-detail__memo-empty">{emptyMessage}</div>
              )}
            </div>

            {composer ? (
              <div className="company-detail__memo-editor">
                <div className="company-detail__memo-editor-head">
                  <div className="company-detail__memo-editor-title">{composer.title}</div>
                  <button type="button" className="company-detail__memo-submit" onClick={composer.onSubmit}>
                    {composer.submitLabel}
                  </button>
                </div>

                {composer.mode === 'textarea' ? (
                  <textarea
                    ref={composer.inputRef}
                    className="company-detail__memo-input"
                    value={composer.value}
                    onChange={(event) => composer.onChange(event.target.value)}
                    onKeyDown={composer.onKeyDown}
                    placeholder={composer.placeholder}
                    rows={composer.rows ?? 4}
                  />
                ) : null}
              </div>
            ) : null}
          </>
        ) : null}
      </div>
    </aside>
  );
}

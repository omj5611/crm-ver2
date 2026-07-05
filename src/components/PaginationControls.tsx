import type { MouseEvent } from 'react';

const PAGE_SIZE_OPTIONS = [10, 20, 50, 100] as const;

type PaginationControlsProps = {
  totalCount: number;
  pageSize: number;
  currentPage: number;
  pageCount: number;
  startIndex: number;
  endIndex: number;
  onPageSizeChange: (nextSize: number) => void;
  onPreviousPage: () => void;
  onNextPage: () => void;
  hasPreviousPage: boolean;
  hasNextPage: boolean;
  label?: string;
  className?: string;
};

export function PaginationControls({
  totalCount,
  pageSize,
  currentPage,
  pageCount,
  startIndex,
  endIndex,
  onPageSizeChange,
  onPreviousPage,
  onNextPage,
  hasPreviousPage,
  hasNextPage,
  label = '페이지네이션',
  className = '',
}: PaginationControlsProps) {
  const safeStart = totalCount > 0 ? startIndex + 1 : 0;
  const safeEnd = Math.min(endIndex, totalCount);

  const handlePageSizeClick = (nextSize: number) => (event: MouseEvent<HTMLButtonElement>) => {
    event.preventDefault();
    onPageSizeChange(nextSize);
  };

  return (
    <div className={`table-pagination ${className}`.trim()} aria-label={label}>
      <div className="table-pagination__summary">
        <span className="table-pagination__summary-count">{totalCount.toLocaleString('ko-KR')}개</span>
        <span className="table-pagination__summary-range">{totalCount ? `${safeStart.toLocaleString('ko-KR')} - ${safeEnd.toLocaleString('ko-KR')}` : '0 - 0'}</span>
      </div>

      <div className="table-pagination__sizes" role="group" aria-label="표시 개수 선택">
        {PAGE_SIZE_OPTIONS.map((option) => (
          <button
            key={option}
            type="button"
            className={`table-pagination__size-button ${pageSize === option ? 'table-pagination__size-button--active' : ''}`}
            onClick={handlePageSizeClick(option)}
          >
            {option}개씩 보기
          </button>
        ))}
      </div>

      <div className="table-pagination__nav" aria-label="페이지 이동">
        <button
          type="button"
          className="table-pagination__nav-button"
          aria-label="이전 페이지"
          disabled={!hasPreviousPage}
          onClick={onPreviousPage}
        >
          <img src="/assets/arrow-left.svg" alt="" aria-hidden="true" className="table-pagination__nav-icon" />
        </button>
        <div className="table-pagination__page-indicator">
          <strong>{pageCount ? currentPage + 1 : 0}</strong>
          <span>/ {pageCount}</span>
        </div>
        <button
          type="button"
          className="table-pagination__nav-button"
          aria-label="다음 페이지"
          disabled={!hasNextPage}
          onClick={onNextPage}
        >
          <img src="/assets/arrow-right.svg" alt="" aria-hidden="true" className="table-pagination__nav-icon" />
        </button>
      </div>
    </div>
  );
}

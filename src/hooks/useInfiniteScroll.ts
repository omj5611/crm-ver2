import { useCallback, useEffect, useMemo, useRef, useState } from 'react';

type UseInfiniteScrollOptions = {
  initialCount?: number;
  step?: number;
  rootMargin?: string;
  resetKey?: string | number;
};

const normalizePageSize = (value: number, fallback: number) => {
  if (!Number.isFinite(value) || value <= 0) return fallback;
  return Math.max(1, Math.floor(value));
};

export function useInfiniteScroll<T>(items: readonly T[], options: UseInfiniteScrollOptions = {}) {
  const { initialCount = 20, resetKey } = options;
  const sentinelRef = useRef<HTMLDivElement | null>(null);
  const [pageSize, setPageSizeState] = useState(() => normalizePageSize(initialCount, 20));
  const [pageIndex, setPageIndex] = useState(0);

  useEffect(() => {
    setPageIndex(0);
  }, [initialCount, resetKey]);

  const pageCount = Math.max(1, Math.ceil(items.length / pageSize));

  useEffect(() => {
    setPageIndex((current) => Math.min(current, pageCount - 1));
  }, [pageCount]);

  const setPageSize = useCallback((nextSize: number) => {
    setPageSizeState(normalizePageSize(nextSize, pageSize));
    setPageIndex(0);
  }, [pageSize]);

  const goToPreviousPage = useCallback(() => {
    setPageIndex((current) => Math.max(0, current - 1));
  }, []);

  const goToNextPage = useCallback(() => {
    setPageIndex((current) => Math.min(pageCount - 1, current + 1));
  }, [pageCount]);

  const startIndex = pageIndex * pageSize;
  const endIndex = Math.min(items.length, startIndex + pageSize);
  const visibleItems = useMemo(() => items.slice(startIndex, endIndex), [items, startIndex, endIndex]);
  const hasMore = pageIndex < pageCount - 1;

  return {
    visibleItems,
    visibleCount: visibleItems.length,
    totalCount: items.length,
    pageSize,
    setPageSize,
    currentPage: pageIndex,
    setCurrentPage: setPageIndex,
    pageCount,
    startIndex,
    endIndex,
    hasMore,
    hasPreviousPage: pageIndex > 0,
    hasNextPage: pageIndex < pageCount - 1,
    goToPreviousPage,
    goToNextPage,
    sentinelRef,
  };
}

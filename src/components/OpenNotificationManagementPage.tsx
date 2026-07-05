import { createPortal } from 'react-dom';
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type CSSProperties } from 'react';
import * as XLSX from 'xlsx';

import { BusinessCourseMultiSelectDropdown } from './BusinessCourseMultiSelectDropdown';
import { MemberDetailPage } from './MemberDetailPage';
import { DropdownSelect } from './DropdownSelect';
import { TagToggleAction } from './TagToggleAction';
import { TagDialog } from './TagDialog';
import { PaginationControls } from './PaginationControls';
import { useInfiniteScroll } from '../hooks/useInfiniteScroll';
import {
  getMemberWorkspaceBrand,
  loadOpenNotificationManagementRows,
  persistMemberMemos,
  persistMemberMarketingConsent,
  persistMemberTagState,
  type MemberMemoRecord,
  type MemberOpenNotificationRow,
  type MemberViewRow,
  type MemberWorkspace,
} from '../services/memberManagement';

type OpenNotificationManagementPageProps = {
  workspace: MemberWorkspace;
  currentUser?: {
    id: string;
    name: string;
    brand: string | null;
    organization: string | null;
  } | null;
  onOpenMemberDetailTab?: (memberId: string, memberName: string) => void;
};

const SORT_OPTIONS = [
  { label: '최근 신청순', value: 'recent' },
  { label: '이름순(가나다)', value: 'name' },
] as const;

const OPEN_NOTIFICATION_CATEGORY_OPTIONS = ['경영 사무', '영상 디자인', '프론트엔드', '백엔드', '콘텐츠 디자인', '마케팅', 'UXUI 디자인', '기타(직접작성)'] as const;

type MemberMemoEntry = {
  id: string;
  date: string;
  author: string;
  body: string;
  isMine: boolean;
};

type MemberMemoPopoverPosition = {
  left: number;
  top: number;
  maxHeight: number;
};

type DateRangeValue = {
  start: string;
  end: string;
};

const MEMO_POPOVER_EDGE_PADDING = 16;
const MEMO_POPOVER_GAP = 8;
const MEMO_POPOVER_WIDTH = 280;
const MEMO_POPOVER_HEIGHT = 260;

export function OpenNotificationManagementPage({
  workspace,
  currentUser,
  onOpenMemberDetailTab,
}: OpenNotificationManagementPageProps) {
  const brand = getMemberWorkspaceBrand(workspace);
  const [rows, setRows] = useState<MemberOpenNotificationRow[]>([]);
  const [linkedMembers, setLinkedMembers] = useState<MemberViewRow[]>([]);
  const [isLoading, setIsLoading] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [loadWarning, setLoadWarning] = useState<string | null>(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [sortOrder, setSortOrder] = useState<'recent' | 'name'>('recent');
  const [isMarketingConsentFilterEnabled, setIsMarketingConsentFilterEnabled] = useState(false);
  const [selectedCategories, setSelectedCategories] = useState<string[]>([]);
  const [notificationCategorySearchQuery, setNotificationCategorySearchQuery] = useState('');
  const [notificationCategoryBusinessId, setNotificationCategoryBusinessId] = useState<string | null>('open-notification-categories');
  const [notificationCategoryOpen, setNotificationCategoryOpen] = useState(false);
  const [notificationDateRangeOpen, setNotificationDateRangeOpen] = useState(false);
  const [notificationDateRangePickerMonth, setNotificationDateRangePickerMonth] = useState(() => new Date());
  const [notificationDateRange, setNotificationDateRange] = useState<DateRangeValue>({ start: '', end: '' });
  const [selectedRowIds, setSelectedRowIds] = useState<string[]>([]);
  const [selectedMemberId, setSelectedMemberId] = useState<string | null>(null);
  const memberMemoHideTimerRef = useRef<number | null>(null);
  const [memberTagDialogMemberId, setMemberTagDialogMemberId] = useState<string | null>(null);
  const [memberTagDialogMode, setMemberTagDialogMode] = useState<'add' | 'remove' | null>(null);
  const [memberTagMemoDraft, setMemberTagMemoDraft] = useState('');
  const [activeMemoMemberId, setActiveMemoMemberId] = useState<string | null>(null);
  const [memberMemoDialogMemberId, setMemberMemoDialogMemberId] = useState<string | null>(null);
  const [memberMemoDraft, setMemberMemoDraft] = useState('');
  const [memberMemoEditTargetId, setMemberMemoEditTargetId] = useState<string | null>(null);
  const [memberMemoPopoverPosition, setMemberMemoPopoverPosition] = useState<MemberMemoPopoverPosition | null>(null);
  const memberMemoActionRefs = useRef<Record<string, HTMLDivElement | null>>({});
  const [toastMessage, setToastMessage] = useState('');
  const [toastVisible, setToastVisible] = useState(false);
  const toastTimerRef = useRef<number | null>(null);

  const refreshRows = useCallback(async () => {
    setIsLoading(true);
    setLoadError(null);
    setLoadWarning(null);

    try {
      const result = await loadOpenNotificationManagementRows(workspace);
      setRows(result.rows);
      setLinkedMembers(result.linkedMembers);
      setLoadWarning(result.warning ?? null);
    } catch {
      setRows([]);
      setLinkedMembers([]);
      setLoadError('오픈 알림 지원자 데이터를 불러오지 못했습니다.');
    } finally {
      setIsLoading(false);
    }
  }, [workspace]);

  useEffect(() => {
    void refreshRows();
  }, [refreshRows]);

  useEffect(() => {
    setSelectedRowIds((current) => current.filter((id) => rows.some((row) => row.id === id)));
  }, [rows]);

  useEffect(() => {
    setNotificationCategoryBusinessId((current) => current ?? 'open-notification-categories');
  }, []);

  const showToast = useCallback((message: string) => {
    if (toastTimerRef.current !== null) {
      window.clearTimeout(toastTimerRef.current);
      toastTimerRef.current = null;
    }
    setToastMessage(message);
    setToastVisible(true);
    toastTimerRef.current = window.setTimeout(() => {
      setToastVisible(false);
      toastTimerRef.current = null;
    }, 1800);
  }, []);

  const copyValue = useCallback(async (value: string) => {
    try {
      await navigator.clipboard.writeText(value);
    } catch {
      const textarea = document.createElement('textarea');
      textarea.value = value;
      textarea.setAttribute('readonly', 'true');
      textarea.style.position = 'fixed';
      textarea.style.opacity = '0';
      document.body.appendChild(textarea);
      textarea.select();
      document.execCommand('copy');
      document.body.removeChild(textarea);
    }
    showToast('복사되었습니다.');
  }, [showToast]);

  const normalizedQuery = searchQuery.trim().toLowerCase();
  const visibleRows = useMemo(() => {
    const nextRows = rows.filter((row) => {
      const linkedMember =
        (row.linkedMemberId ? linkedMembers.find((member) => member.id === row.linkedMemberId) ?? null : null) ??
        linkedMembers.find((member) => member.name === row.name && member.phone === row.phone) ??
        null;
      const rowCategories = row.categories
        .split(',')
        .map((value) => value.trim())
        .filter(Boolean);
      const appliedAtDate = row.appliedAt.slice(0, 10).replace(/\./g, '-');
      const matchesQuery =
        !normalizedQuery ||
        [row.name, row.phone, row.email, row.categories, row.expectation, row.appliedAtLabel]
          .join(' ')
          .toLowerCase()
          .includes(normalizedQuery);
      const matchesCategories =
        !selectedCategories.length || selectedCategories.some((category) => rowCategories.includes(category));
      const matchesDateRange =
        (!notificationDateRange.start || appliedAtDate >= notificationDateRange.start) &&
        (!notificationDateRange.end || appliedAtDate <= notificationDateRange.end);
      const matchesMarketingConsent = !isMarketingConsentFilterEnabled || linkedMember?.smsConsent === true;
      return matchesQuery && matchesCategories && matchesDateRange && matchesMarketingConsent;
    });

    return [...nextRows].sort((left, right) => {
      if (sortOrder === 'name') return left.name.localeCompare(right.name, 'ko');
      return right.appliedAt.localeCompare(left.appliedAt, 'ko');
    });
  }, [isMarketingConsentFilterEnabled, linkedMembers, notificationDateRange.end, notificationDateRange.start, normalizedQuery, rows, selectedCategories, sortOrder]);

  const {
    visibleItems: visibleNotificationRows,
    pageSize: notificationPageSize,
    setPageSize: setNotificationPageSize,
    currentPage: notificationCurrentPage,
    pageCount: notificationPageCount,
    startIndex: notificationStartIndex,
    endIndex: notificationEndIndex,
    hasPreviousPage: hasPreviousNotificationPage,
    hasNextPage: hasNextNotificationPage,
    goToPreviousPage: goToPreviousNotificationPage,
    goToNextPage: goToNextNotificationPage,
  } = useInfiniteScroll(visibleRows, {
    initialCount: 20,
    step: 20,
    resetKey: `${sortOrder}|${searchQuery}|${selectedCategories.join(',')}|${notificationDateRange.start}|${notificationDateRange.end}|${visibleRows
      .map((row) => row.id)
      .join(',')}`,
  });

  const selectedMember = selectedMemberId ? linkedMembers.find((member) => member.id === selectedMemberId) ?? null : null;
  const visibleRowsToExport = selectedRowIds.length ? visibleRows.filter((row) => selectedRowIds.includes(row.id)) : visibleRows;
  const selectedVisibleCount = visibleNotificationRows.filter((row) => selectedRowIds.includes(row.id)).length;
  const allVisibleSelected = visibleNotificationRows.length > 0 && selectedVisibleCount === visibleNotificationRows.length;
  const someVisibleSelected = selectedVisibleCount > 0 && selectedVisibleCount < visibleNotificationRows.length;
  const notificationCategoryDisplayLabel = selectedCategories.length
    ? `${selectedCategories[0]}${selectedCategories.length > 1 ? ` 외 ${selectedCategories.length - 1}` : ''}`
    : '신청분야';
  const downloadButtonLabel = selectedRowIds.length
    ? `선택한 회원 엑셀로 다운로드(${selectedRowIds.length})`
    : '엑셀로 전체 다운로드';

  const updateLinkedMember = useCallback((memberId: string, updater: (member: MemberViewRow) => MemberViewRow) => {
    setLinkedMembers((current) => current.map((member) => (member.id === memberId ? updater(member) : member)));
  }, []);

  const clearMemberMemoHideTimer = () => {
    if (memberMemoHideTimerRef.current !== null) {
      window.clearTimeout(memberMemoHideTimerRef.current);
      memberMemoHideTimerRef.current = null;
    }
  };

  const updateMemberMemoPopoverPosition = (memberId: string) => {
    const anchor = memberMemoActionRefs.current[memberId];
    if (!anchor) {
      setMemberMemoPopoverPosition(null);
      return;
    }

    const anchorRect = anchor.getBoundingClientRect();
    const width = Math.min(MEMO_POPOVER_WIDTH, window.innerWidth - MEMO_POPOVER_EDGE_PADDING * 2);

    let left = anchorRect.right - width;
    left = Math.min(left, window.innerWidth - width - MEMO_POPOVER_EDGE_PADDING);
    left = Math.max(left, MEMO_POPOVER_EDGE_PADDING);

    let top = anchorRect.bottom + MEMO_POPOVER_GAP;
    const preferredBottom = top + MEMO_POPOVER_HEIGHT;
    if (preferredBottom > window.innerHeight - MEMO_POPOVER_EDGE_PADDING) {
      const aboveTop = anchorRect.top - MEMO_POPOVER_GAP - MEMO_POPOVER_HEIGHT;
      top =
        aboveTop >= MEMO_POPOVER_EDGE_PADDING
          ? aboveTop
          : Math.max(MEMO_POPOVER_EDGE_PADDING, window.innerHeight - MEMO_POPOVER_HEIGHT - MEMO_POPOVER_EDGE_PADDING);
    }

    const maxHeight = Math.max(120, window.innerHeight - top - MEMO_POPOVER_EDGE_PADDING);
    setMemberMemoPopoverPosition({ left, top, maxHeight });
  };

  useLayoutEffect(() => {
    if (!activeMemoMemberId) {
      setMemberMemoPopoverPosition(null);
      return;
    }

    const refreshPosition = () => updateMemberMemoPopoverPosition(activeMemoMemberId);
    refreshPosition();

    window.addEventListener('resize', refreshPosition);
    window.addEventListener('scroll', refreshPosition, true);

    return () => {
      window.removeEventListener('resize', refreshPosition);
      window.removeEventListener('scroll', refreshPosition, true);
    };
  }, [activeMemoMemberId]);

  const openMemberTagDialog = (memberId: string, nextTagged: boolean) => {
    setMemberTagDialogMemberId(memberId);
    setMemberTagDialogMode(nextTagged ? 'add' : 'remove');
    setMemberTagMemoDraft('');
  };

  const closeMemberTagDialog = () => {
    setMemberTagDialogMemberId(null);
    setMemberTagDialogMode(null);
    setMemberTagMemoDraft('');
  };

  const confirmMemberTagDialog = async () => {
    if (!memberTagDialogMemberId || !memberTagDialogMode) return;

    const nextTagged = memberTagDialogMode === 'add';
    const nextMemo = memberTagMemoDraft.trim();
    const previousRows = linkedMembers;
    const nextMemoRecord =
      nextTagged && nextMemo
        ? {
            id: crypto.randomUUID(),
            brand,
            content: nextMemo,
            authorId: currentUser?.id ?? '',
            authorOrg: currentUser?.organization ?? '',
            createdAt: new Date().toISOString(),
            authorName: currentUser?.name ?? '운영자',
          }
        : null;
    const nextTaggedRows = previousRows.map((row) =>
      row.id === memberTagDialogMemberId
        ? {
            ...row,
            tagValue: nextTagged ? 'marked' : null,
          }
        : row,
    );
    const nextRows = nextMemoRecord
      ? nextTaggedRows.map((row) =>
          row.id === memberTagDialogMemberId
            ? {
                ...row,
                memos: [nextMemoRecord, ...(row.memos ?? [])],
              }
            : row,
        )
      : nextTaggedRows;

    setLinkedMembers(nextRows);

    try {
      await persistMemberTagState(memberTagDialogMemberId, nextTagged);
      if (nextMemoRecord) {
        const currentRow = previousRows.find((row) => row.id === memberTagDialogMemberId);
        const nextMemos = [nextMemoRecord, ...(currentRow?.memos ?? [])];
        try {
          await persistMemberMemos(memberTagDialogMemberId, nextMemos);
        } catch {
          setLoadWarning('회원 메모를 저장하지 못했습니다.');
        }
      }
      closeMemberTagDialog();
      showToast(nextTagged ? '태그가 추가되었습니다.' : '태그가 해제되었습니다.');
    } catch {
      setLinkedMembers(previousRows);
      setLoadWarning('회원 태그를 저장하지 못했습니다.');
    }
  };

  const openMemberMemoPopover = (memberId: string) => {
    clearMemberMemoHideTimer();
    setActiveMemoMemberId((current) => (current === memberId ? null : memberId));
    setMemberMemoDraft('');
    setMemberMemoEditTargetId(null);
    setMemberMemoDialogMemberId(null);
    if (activeMemoMemberId !== memberId) {
      window.requestAnimationFrame(() => updateMemberMemoPopoverPosition(memberId));
    }
  };

  const closeMemberMemoPopover = () => {
    clearMemberMemoHideTimer();
    setActiveMemoMemberId(null);
    setMemberMemoDraft('');
    setMemberMemoEditTargetId(null);
    setMemberMemoDialogMemberId(null);
  };

  const openMemberMemoDialog = (memberId: string, memo?: MemberMemoRecord | MemberMemoEntry) => {
    setActiveMemoMemberId(null);
    setMemberMemoDialogMemberId(memberId);
    setMemberMemoEditTargetId(memo ? ('id' in memo ? memo.id : null) : null);
    setMemberMemoDraft(memo ? ('content' in memo ? memo.content : memo.body) : '');
  };

  const closeMemberMemoDialog = () => {
    setMemberMemoDialogMemberId(null);
    setMemberMemoDraft('');
    setMemberMemoEditTargetId(null);
  };

  const scheduleMemberMemoPopoverClose = () => {
    clearMemberMemoHideTimer();
    memberMemoHideTimerRef.current = window.setTimeout(() => {
      setActiveMemoMemberId((current) => (current ? null : current));
    }, 140);
  };

  const saveMemberMemo = async (memberId: string) => {
    const nextMemo = memberMemoDraft.trim();
    if (!nextMemo) return;

    const currentRow = linkedMembers.find((row) => row.id === memberId);
    if (!currentRow) return;

    const nextMemos = memberMemoEditTargetId
      ? currentRow.memos.map((memo) =>
          memo.id === memberMemoEditTargetId
            ? {
                ...memo,
                content: nextMemo,
              }
            : memo,
        )
      : [
          {
            id: crypto.randomUUID(),
            brand,
            content: nextMemo,
            authorId: currentUser?.id ?? '',
            authorOrg: currentUser?.organization ?? '',
            createdAt: new Date().toISOString(),
            authorName: currentUser?.name ?? '운영자',
          },
          ...currentRow.memos,
        ];

    updateLinkedMember(memberId, (member) => ({ ...member, memos: nextMemos }));

    try {
      await persistMemberMemos(memberId, nextMemos);
      closeMemberMemoDialog();
      showToast(memberMemoEditTargetId ? '메모가 수정되었습니다.' : '메모가 추가되었습니다.');
    } catch {
      setLoadWarning('회원 메모를 저장하지 못했습니다.');
    }
  };

  const deleteMemberMemo = async (memberId: string, memoId: string) => {
    const currentRow = linkedMembers.find((row) => row.id === memberId);
    if (!currentRow) return;

    const nextMemos = currentRow.memos.filter((memo) => memo.id !== memoId);
    updateLinkedMember(memberId, (member) => ({ ...member, memos: nextMemos }));

    try {
      await persistMemberMemos(memberId, nextMemos);
      if (memberMemoEditTargetId === memoId) {
        setMemberMemoEditTargetId(null);
        setMemberMemoDraft('');
      }
      showToast('메모가 삭제되었습니다.');
    } catch {
      setLoadWarning('회원 메모를 삭제하지 못했습니다.');
    }
  };

  const openMemberDetail = (row: MemberOpenNotificationRow) => {
    const linkedMember =
      (row.linkedMemberId ? linkedMembers.find((member) => member.id === row.linkedMemberId) ?? null : null) ??
      linkedMembers.find((member) => member.name === row.name && member.phone === row.phone) ??
      null;
    if (!linkedMember) {
      showToast('연결된 가입 회원을 찾지 못했습니다.');
      return;
    }

    if (onOpenMemberDetailTab) {
      onOpenMemberDetailTab(linkedMember.id, linkedMember.name ?? row.name);
      return;
    }

    setSelectedMemberId(linkedMember.id);
  };

  const downloadOpenNotificationExcel = () => {
    if (!visibleRowsToExport.length) {
      showToast('다운로드할 오픈 알림 지원자가 없습니다.');
      return;
    }

    const workbook = XLSX.utils.book_new();
    const sheetRows = [
      ['이름', '전화번호', '이메일', '가입여부', '마케팅수신동의', '신청일', '신청분야', '기대하는점', '모집전형 상태'],
      ...visibleRowsToExport.map((row) => {
        const linkedMember =
          (row.linkedMemberId ? linkedMembers.find((member) => member.id === row.linkedMemberId) ?? null : null) ??
          linkedMembers.find((member) => member.name === row.name && member.phone === row.phone) ??
          null;
        return [
          row.name,
          row.phone,
          row.email,
          linkedMember?.signupStatus ?? '미가입',
          linkedMember?.smsConsent === true ? '동의' : linkedMember?.smsConsent === false ? '미동의' : '미확인',
          row.appliedAtLabel,
          row.categories,
          row.expectation,
          '오픈 알림',
        ];
      }),
    ];
    const sheet = XLSX.utils.aoa_to_sheet(sheetRows);
    sheet['!cols'] = [{ wch: 16 }, { wch: 18 }, { wch: 28 }, { wch: 12 }, { wch: 14 }, { wch: 18 }, { wch: 24 }, { wch: 24 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(workbook, sheet, '오픈알림지원자');
    XLSX.writeFile(workbook, 'open_notification_applicants.xlsx');
    showToast('엑셀 다운로드가 완료되었습니다.');
  };

  if (selectedMember) {
    return (
      <>
        <MemberDetailPage
          member={selectedMember}
          isTagged={selectedMember.tagValue === 'marked'}
          onBack={() => setSelectedMemberId(null)}
          onCopyValue={(value) => void copyValue(value)}
          onShowToast={showToast}
          onOpenTag={() => {
            const nextTagged = selectedMember.tagValue !== 'marked';
            updateLinkedMember(selectedMember.id, (member) => ({
              ...member,
              tagValue: nextTagged ? 'marked' : null,
            }));
            void persistMemberTagState(selectedMember.id, nextTagged);
            showToast(nextTagged ? '태그가 추가되었습니다.' : '태그가 해제되었습니다.');
          }}
          onMemoAdd={(memo) => {
            const nextMemo: MemberMemoRecord = {
              id: crypto.randomUUID(),
              brand,
              content: memo,
              authorId: currentUser?.id ?? '',
              authorOrg: currentUser?.organization ?? '',
              createdAt: new Date().toISOString(),
              authorName: currentUser?.name ?? '운영자',
            };
            updateLinkedMember(selectedMember.id, (member) => ({ ...member, memos: [nextMemo, ...(member.memos ?? [])] }));
            void persistMemberMemos(selectedMember.id, [nextMemo, ...(selectedMember.memos ?? [])]);
          }}
          onMemoEdit={(memoId, nextMemo) => {
            const nextMemos = selectedMember.memos.map((memo) => (memo.id === memoId ? { ...memo, content: nextMemo } : memo));
            updateLinkedMember(selectedMember.id, (member) => ({ ...member, memos: nextMemos }));
            void persistMemberMemos(selectedMember.id, nextMemos);
          }}
          onMemoDelete={(memoId) => {
            const nextMemos = selectedMember.memos.filter((memo) => memo.id !== memoId);
            updateLinkedMember(selectedMember.id, (member) => ({ ...member, memos: nextMemos }));
            void persistMemberMemos(selectedMember.id, nextMemos);
          }}
          onRevokeMarketingConsent={async () => {
            updateLinkedMember(selectedMember.id, (member) => ({ ...member, smsConsent: false, rawMetadata: { ...member.rawMetadata, sms_consent: false } }));
            await persistMemberMarketingConsent(selectedMember.id, false);
          }}
        />
      </>
    );
  }

  return (
    <section className="member-page" aria-label="오픈 알림 지원자">
      <div className="member-page__hero">
        <div className="member-page__hero-copy">
          <h1 className="member-page__title">오픈 알림 지원자</h1>
        </div>

        <div className="member-page__summary">
          <article className="member-page__summary-card">
            <span className="member-page__summary-label">활성 브랜드</span>
            <strong className="member-page__summary-value">{brand}</strong>
            <span className="member-page__summary-note">{workspace}</span>
          </article>
          <article className="member-page__summary-card">
            <span className="member-page__summary-label">조회 지원자</span>
            <strong className="member-page__summary-value">{visibleRows.length}명</strong>
            <span className="member-page__summary-note">오픈 알림 신청자</span>
          </article>
          <article className="member-page__summary-card">
            <span className="member-page__summary-label">연결 회원</span>
            <strong className="member-page__summary-value">{linkedMembers.length}명</strong>
            <span className="member-page__summary-note">가입 회원 상세 연결</span>
          </article>
        </div>
      </div>

      <div className="member-page__filters">
        <label className="member-page__field member-page__field--search">
          <span className="member-page__field-label">검색</span>
          <input
            type="search"
            className="member-page__control"
            placeholder="이름, 전화번호, 이메일, 신청분야, 기대하는점 검색"
            value={searchQuery}
            onChange={(event) => setSearchQuery(event.target.value)}
          />
        </label>

        <label className="member-page__field">
          <span className="member-page__field-label">신청분야</span>
          <BusinessCourseMultiSelectDropdown
            filterKey="open-notification-categories"
            label="신청분야"
            value={notificationCategoryDisplayLabel}
            groups={[
              {
                id: 'open-notification-categories',
                label: '신청 분야',
                courses: Array.from(OPEN_NOTIFICATION_CATEGORY_OPTIONS),
              },
            ]}
            isOpen={notificationCategoryOpen}
            searchQuery={notificationCategorySearchQuery}
            selectedOptions={selectedCategories}
            activeGroupId={notificationCategoryBusinessId}
            onToggle={() => {
              setNotificationDateRangeOpen(false);
              setNotificationCategoryOpen((current) => !current);
            }}
            onSearchQueryChange={setNotificationCategorySearchQuery}
            onActiveGroupChange={setNotificationCategoryBusinessId}
            onToggleOption={(category) =>
              setSelectedCategories((current) =>
                current.includes(category) ? current.filter((item) => item !== category) : [...current, category],
              )
            }
            onReset={() => setSelectedCategories([])}
            onClose={() => setNotificationCategoryOpen(false)}
          />
        </label>

        <OpenNotificationDateRangePicker
          value={notificationDateRange}
          open={notificationDateRangeOpen}
          activeMonth={notificationDateRangePickerMonth}
          onToggle={() => {
            setNotificationCategoryOpen(false);
            setNotificationDateRangeOpen((current) => !current);
          }}
          onMonthChange={setNotificationDateRangePickerMonth}
          onChange={setNotificationDateRange}
          onReset={() => setNotificationDateRange({ start: '', end: '' })}
        />

        <label className="member-page__field">
          <span className="member-page__field-label">정렬</span>
          <DropdownSelect
            label="정렬"
            value={sortOrder}
            placeholder="최근 신청순"
            options={SORT_OPTIONS.map((option) => ({ label: option.label, value: option.value }))}
            onChange={(nextValue) => setSortOrder(nextValue as 'recent' | 'name')}
          />
        </label>
      </div>

      <div className="member-page__filter-actions">
        <button
          type="button"
          className="member-page__secondary-button"
          onClick={() => {
            setSearchQuery('');
            setSelectedCategories([]);
            setNotificationDateRange({ start: '', end: '' });
            setNotificationCategorySearchQuery('');
            setNotificationCategoryBusinessId('open-notification-categories');
            setNotificationCategoryOpen(false);
            setNotificationDateRangeOpen(false);
          }}
        >
          필터 초기화
        </button>
        <button type="button" className="member-page__secondary-button" onClick={() => showToast('문자 보내기 기능은 준비 중입니다.')}>
          문자 보내기
        </button>
      </div>

      {loadError ? <div className="member-page__alert member-page__alert--error">{loadError}</div> : null}
      {loadWarning ? <div className="member-page__alert member-page__alert--warning">{loadWarning}</div> : null}

      <div className="member-page__table-card">
        <div className="member-page__table-head">
          <div className="member-page__table-summary">
            <div className={`member-page__status ${isLoading ? 'member-page__status--loading' : ''}`}>
              {isLoading ? '불러오는 중' : `전체 ${visibleRows.length}명`}
            </div>
          </div>
          <div className="member-page__table-actions">
            <label className="member-page__marketing-filter" aria-label="마케팅수신동의 필터">
              <span className="selection-checkbox">
                <input
                  type="checkbox"
                  checked={isMarketingConsentFilterEnabled}
                  onChange={(event) => setIsMarketingConsentFilterEnabled(event.target.checked)}
                />
                <span />
              </span>
              <span className="member-page__marketing-filter-label">마케팅수신동의</span>
            </label>
            <button type="button" className="member-page__secondary-button" onClick={downloadOpenNotificationExcel}>
              {downloadButtonLabel}
            </button>
          </div>
        </div>

      <div className="member-page__table-wrap">
        <PaginationControls
          totalCount={visibleRows.length}
          pageSize={notificationPageSize}
          currentPage={notificationCurrentPage}
          pageCount={notificationPageCount}
          startIndex={notificationStartIndex}
          endIndex={notificationEndIndex}
          hasPreviousPage={hasPreviousNotificationPage}
          hasNextPage={hasNextNotificationPage}
          onPageSizeChange={setNotificationPageSize}
          onPreviousPage={goToPreviousNotificationPage}
          onNextPage={goToNextNotificationPage}
          label="오픈 알림 지원자 페이지네이션"
          className="member-page__pagination"
        />
        <table className="member-page__table">
            <thead>
              <tr>
                <th className="member-page__th member-page__th--check">
                  <input
                    type="checkbox"
                    aria-label="현재 목록 전체 선택"
                    checked={allVisibleSelected}
                    ref={(element) => {
                      if (element) {
                        element.indeterminate = someVisibleSelected;
                      }
                    }}
                    onChange={(event) => {
                      const nextChecked = event.target.checked;
                      setSelectedRowIds((current) => {
                        const visibleIds = visibleNotificationRows.map((row) => row.id);
                        if (!nextChecked) {
                          return current.filter((id) => !visibleIds.includes(id));
                        }
                        return Array.from(new Set([...current, ...visibleIds]));
                      });
                    }}
                  />
                </th>
                <th className="member-page__th">이름 / 나이</th>
                <th className="member-page__th">전화번호</th>
                <th className="member-page__th">이메일</th>
                <th className="member-page__th">신청분야</th>
                <th className="member-page__th">기대하는점</th>
                <th className="member-page__th">마케팅수신동의</th>
                <th className="member-page__th">점태그와 메모</th>
                <th className="member-page__th">신청일자</th>
              </tr>
            </thead>
            <tbody>
              {!isLoading && visibleNotificationRows.length === 0 ? (
                <tr>
                  <td className="member-page__empty" colSpan={9}>
                    현재 조건에 맞는 오픈 알림 지원자가 없습니다.
                  </td>
                </tr>
              ) : null}
              {visibleNotificationRows.map((row) => {
                const linkedMember =
                  (row.linkedMemberId ? linkedMembers.find((member) => member.id === row.linkedMemberId) ?? null : null) ??
                  linkedMembers.find((member) => member.name === row.name && member.phone === row.phone) ??
                  null;
                const isTagged = row.tagValue === 'marked';
                const isSelected = selectedRowIds.includes(row.id);
                return (
                  <tr
                    key={row.id}
                    className={isSelected ? 'member-page__row member-page__row--selected' : 'member-page__row'}
                    role="button"
                    tabIndex={0}
                    onClick={() => openMemberDetail(row)}
                    onKeyDown={(event) => {
                      if (event.key === 'Enter' || event.key === ' ') {
                        event.preventDefault();
                        openMemberDetail(row);
                      }
                    }}
                  >
                    <td className="member-page__td">
                      <label className="selection-checkbox" onClick={(event) => event.stopPropagation()}>
                        <input
                          type="checkbox"
                          checked={isSelected}
                          onChange={(event) => {
                            const nextChecked = event.target.checked;
                            setSelectedRowIds((current) =>
                              nextChecked ? Array.from(new Set([...current, row.id])) : current.filter((id) => id !== row.id),
                            );
                          }}
                        />
                        <span />
                      </label>
                    </td>
                    <td className="member-page__td">
                      <div className="member-page__name-cell">
                        <strong className="member-page__name">{row.name}</strong>
                        <span className="member-page__meta">{row.ageLabel}</span>
                      </div>
                    </td>
                    <td className="member-page__td">
                      <div className="member-page__copy-cell">
                        <span>{row.phone}</span>
                        {row.phone && row.phone !== '미기재' ? (
                          <button
                            type="button"
                            className="company-detail__copy-button member-page__copy-button"
                            aria-label={`${row.name} 연락처 복사`}
                            onClick={(event) => {
                              event.stopPropagation();
                              void copyValue(row.phone);
                            }}
                          >
                            <img src="/assets/copy.svg" alt="" aria-hidden="true" className="company-detail__copy-icon" />
                          </button>
                        ) : null}
                      </div>
                    </td>
                    <td className="member-page__td">
                      <div className="member-page__copy-cell">
                        <span className="member-page__meta">{row.email || '-'}</span>
                        {row.email && row.email !== '-' ? (
                          <button
                            type="button"
                            className="company-detail__copy-button member-page__copy-button"
                            aria-label={`${row.name} 이메일 복사`}
                            onClick={(event) => {
                              event.stopPropagation();
                              void copyValue(row.email);
                            }}
                          >
                            <img src="/assets/copy.svg" alt="" aria-hidden="true" className="company-detail__copy-icon" />
                          </button>
                        ) : null}
                      </div>
                    </td>
                    <td className="member-page__td">
                      <span className="member-page__history-item">{row.categories}</span>
                    </td>
                    <td className="member-page__td">
                      <span className="member-page__meta">{row.expectation}</span>
                    </td>
                    <td className="member-page__td">
                      <span className={`member-page__chip ${row.agreePersonal ? 'member-page__chip--active' : ''}`}>
                        {row.agreePersonal ? '동의' : '미동의'}
                      </span>
                    </td>
                    <td className="member-page__td member-page__td--tag-memo">
                      <div className="company-card__meta-right">
                        <TagToggleAction
                          isTagged={isTagged}
                          dotMode="decorative"
                          dotClassName="company-card__reply-tag-dot"
                          dotActiveClassName="company-card__reply-tag-dot--active"
                          markClassName="company-card__tag-dot-mark"
                          labelClassName="company-card__tag-action"
                          labelActiveClassName="company-card__tag-action--active"
                          ariaLabel={`${row.name} ${isTagged ? '태그 해제' : '태그 추가'}`}
                          onClick={() => openMemberTagDialog(row.id, !isTagged)}
                        />

                        <div
                          ref={(node) => {
                            memberMemoActionRefs.current[row.id] = node;
                          }}
                          className={`company-card__reply-wrap ${activeMemoMemberId === row.id ? 'company-card__reply-wrap--open' : ''}`}
                          onMouseEnter={() => {
                            clearMemberMemoHideTimer();
                            setActiveMemoMemberId(row.id);
                            window.requestAnimationFrame(() => updateMemberMemoPopoverPosition(row.id));
                          }}
                          onMouseLeave={scheduleMemberMemoPopoverClose}
                        >
                          <button
                            type="button"
                            className="company-card__reply-count"
                            aria-label={`${row.name} 메모 ${row.memoCount}개 보기`}
                            aria-expanded={activeMemoMemberId === row.id}
                            onClick={() => openMemberMemoPopover(row.id)}
                          >
                            <img src="/assets/chat.svg" alt="" aria-hidden="true" className="company-card__reply-icon" />
                            <span>{row.memoCount}</span>
                          </button>

                          {activeMemoMemberId === row.id && memberMemoPopoverPosition
                            ? createPortal(
                                <div
                                  className="company-card__reply-popover company-card__reply-popover--floating"
                                  role="tooltip"
                                  style={
                                    {
                                      position: 'fixed',
                                      left: `${memberMemoPopoverPosition.left}px`,
                                      top: `${memberMemoPopoverPosition.top}px`,
                                      maxHeight: `${memberMemoPopoverPosition.maxHeight}px`,
                                      opacity: 1,
                                      transform: 'none',
                                      pointerEvents: 'auto',
                                    } as CSSProperties
                                  }
                                  onMouseEnter={clearMemberMemoHideTimer}
                                  onMouseLeave={scheduleMemberMemoPopoverClose}
                                >
                                  <div className="company-card__reply-popover-head">
                                    <div className="company-card__reply-popover-title">메모</div>
                                    <button type="button" className="company-card__reply-add" onClick={() => openMemberMemoDialog(row.id)}>
                                      메모 추가
                                    </button>
                                  </div>
                                  {linkedMember?.memos?.length ? (
                                    <div className="company-card__reply-popover-list">
                                      {linkedMember.memos.map((memo) => {
                                        const isMine = memo.authorId === currentUser?.id;
                                        const memoModel: MemberMemoEntry = {
                                          id: memo.id,
                                          date: new Date(memo.createdAt).toLocaleDateString('ko-KR', { year: 'numeric', month: '2-digit', day: '2-digit' }),
                                          author: memo.authorName || '운영자',
                                          body: memo.content,
                                          isMine,
                                        };

                                        return (
                                          <div key={memo.id} className="company-card__reply-popover-item">
                                            <div className="company-card__reply-popover-meta">
                                              <span>{memo.authorName || '운영자'}</span>
                                              <span>
                                                {new Date(memo.createdAt).toLocaleDateString('ko-KR', {
                                                  year: 'numeric',
                                                  month: '2-digit',
                                                  day: '2-digit',
                                                })}
                                              </span>
                                            </div>
                                            <p>{memo.content}</p>
                                            {isMine ? (
                                              <div className="company-card__reply-popover-actions">
                                                <button type="button" onClick={() => openMemberMemoDialog(row.id, memoModel)}>
                                                  수정
                                                </button>
                                                <button type="button" onClick={() => void deleteMemberMemo(row.id, memo.id)}>
                                                  삭제
                                                </button>
                                              </div>
                                            ) : null}
                                          </div>
                                        );
                                      })}
                                    </div>
                                  ) : (
                                    <p className="company-card__reply-popover-empty">남긴 메모가 없습니다.</p>
                                  )}
                                </div>,
                                document.body,
                              )
                            : null}
                        </div>
                      </div>
                    </td>
                    <td className="member-page__td">
                      <span className="member-page__meta">{row.appliedAtLabel}</span>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      {memberTagDialogMemberId && memberTagDialogMode ? (
        <TagDialog
          titleId="open-notification-tag-dialog-title"
          eyebrow={memberTagDialogMode === 'remove' ? '태그 해제' : '태그 추가'}
          title={memberTagDialogMode === 'remove' ? '태그를 해제하시겠습니까?' : '태그를 설정하시겠습니까?'}
          description={
            memberTagDialogMode === 'remove'
              ? '태그를 해제하면 점 표시만 회색으로 돌아갑니다.'
              : '메모는 선택 사항입니다. 필요하면 태그와 함께 참고 메모를 남겨두세요.'
          }
          isRemoval={memberTagDialogMode === 'remove'}
          showField={memberTagDialogMode === 'add'}
          value={memberTagMemoDraft}
          label="메모"
          placeholder="예: 이번 분기 우선 연락"
          confirmLabel={memberTagDialogMode === 'remove' ? '확인' : '저장'}
          onChange={setMemberTagMemoDraft}
          onClose={closeMemberTagDialog}
          onConfirm={() => void confirmMemberTagDialog()}
        />
      ) : null}

      {memberMemoDialogMemberId ? (
        <TagDialog
          titleId="open-notification-memo-dialog-title"
          eyebrow={memberMemoEditTargetId ? '메모 수정' : '메모 추가'}
          title={memberMemoEditTargetId ? '메모를 수정하시겠습니까?' : '메모를 작성하시겠습니까?'}
          description={memberMemoEditTargetId ? '수정한 메모는 기존 메모를 덮어씁니다.' : '메모를 남기면 툴팁에서 다시 확인할 수 있습니다.'}
          isRemoval={false}
          showField
          value={memberMemoDraft}
          label="메모"
          placeholder="예: 이번 분기 우선 연락"
          confirmLabel={memberMemoEditTargetId ? '수정' : '저장'}
          onChange={setMemberMemoDraft}
          onClose={closeMemberMemoDialog}
          onConfirm={() => void saveMemberMemo(memberMemoDialogMemberId)}
        />
      ) : null}

      {toastVisible ? (
        <div className="copy-toast copy-toast--visible" role="status" aria-live="polite">
          {toastMessage}
        </div>
      ) : null}
    </section>
  );
}

function OpenNotificationDateRangePicker({
  value,
  open,
  activeMonth,
  onToggle,
  onMonthChange,
  onChange,
  onReset,
}: {
  value: DateRangeValue;
  open: boolean;
  activeMonth: Date;
  onToggle: () => void;
  onMonthChange: (nextMonth: Date) => void;
  onChange: (nextRange: DateRangeValue) => void;
  onReset: () => void;
}) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const calendarDays = useMemo(() => buildOpenNotificationCalendarDays(activeMonth), [activeMonth]);
  const displayLabel = value.start || value.end ? `${formatOpenNotificationDateDisplay(value.start || '')}${value.end ? ` ~ ${formatOpenNotificationDateDisplay(value.end)}` : ''}` : '신청일(기간)';

  useEffect(() => {
    if (!open) return;

    const handlePointerDown = (event: PointerEvent) => {
      const target = event.target;
      if (!(target instanceof HTMLElement)) return;
      if (rootRef.current?.contains(target)) return;
      onToggle();
    };

    document.addEventListener('pointerdown', handlePointerDown);
    return () => document.removeEventListener('pointerdown', handlePointerDown);
  }, [open, onToggle]);

  const selectDay = (date: Date) => {
    const nextValue = formatOpenNotificationDateKey(date);

    if (!value.start || (value.start && value.end)) {
      onChange({ start: nextValue, end: '' });
      return;
    }

    if (nextValue < value.start) {
      onChange({ start: nextValue, end: value.start });
      return;
    }

    onChange({ start: value.start, end: nextValue });
  };

  return (
    <div className="member-page__field member-page__field--date-range" ref={rootRef}>
      <span className="member-page__field-label">신청일(기간)</span>
      <button
        type="button"
        className={`member-page__control member-page__control--picker ${value.start || value.end ? 'member-page__control--picker-active' : ''}`}
        onClick={onToggle}
      >
        <span>{displayLabel}</span>
        <span className={`member-page__control-chevron ${open ? 'member-page__control-chevron--open' : ''}`} aria-hidden="true">
          ▾
        </span>
      </button>

      {open ? (
        <div className="member-page__date-popover" role="dialog" aria-label="신청일 기간 선택">
          <div className="member-page__date-popover-head">
            <strong>{formatOpenNotificationMonthLabel(activeMonth)}</strong>
            <div className="member-page__date-popover-nav">
              <button type="button" onClick={() => onMonthChange(addOpenNotificationMonths(activeMonth, -1))} aria-label="이전 달">
                ‹
              </button>
              <button type="button" onClick={() => onMonthChange(addOpenNotificationMonths(activeMonth, 1))} aria-label="다음 달">
                ›
              </button>
            </div>
          </div>

          <div className="member-page__date-weekdays" aria-hidden="true">
            {['일', '월', '화', '수', '목', '금', '토'].map((weekday) => (
              <span key={weekday}>{weekday}</span>
            ))}
          </div>

          <div className="member-page__date-grid">
            {calendarDays.map((date, index) => {
              if (!date) {
                return <span key={`empty-${index}`} className="member-page__date-cell member-page__date-cell--empty" aria-hidden="true" />;
              }

              const key = formatOpenNotificationDateKey(date);
              const isSelectedStart = value.start === key;
              const isSelectedEnd = value.end === key;
              const isInRange = Boolean(value.start && value.end) && key > value.start && key < value.end;
              const isDisabled = date > getOpenNotificationTodayEnd();

              return (
                <button
                  key={key}
                  type="button"
                  className={`member-page__date-cell ${isSelectedStart || isSelectedEnd ? 'member-page__date-cell--selected' : ''} ${
                    isInRange ? 'member-page__date-cell--range' : ''
                  } ${isDisabled ? 'member-page__date-cell--disabled' : ''}`}
                  onClick={() => !isDisabled && selectDay(date)}
                  disabled={isDisabled}
                  aria-label={`${date.getDate()}일`}
                >
                  {date.getDate()}
                </button>
              );
            })}
          </div>

          <div className="member-page__date-popover-footer">
            <div className="member-page__date-summary">
              <span>시작</span>
              <strong>{value.start ? formatOpenNotificationDateDisplay(value.start) : '-'}</strong>
            </div>
            <div className="member-page__date-summary">
              <span>종료</span>
              <strong>{value.end ? formatOpenNotificationDateDisplay(value.end) : '-'}</strong>
            </div>
            <button type="button" className="member-page__date-reset" onClick={onReset}>
              초기화
            </button>
          </div>
        </div>
      ) : null}
    </div>
  );
}

function buildOpenNotificationCalendarDays(month: Date) {
  const year = month.getFullYear();
  const monthIndex = month.getMonth();
  const firstDay = new Date(year, monthIndex, 1);
  const lastDay = new Date(year, monthIndex + 1, 0);
  const totalCells = firstDay.getDay() + lastDay.getDate();
  const cells: Array<Date | null> = [];

  for (let index = 0; index < totalCells; index += 1) {
    if (index < firstDay.getDay()) {
      cells.push(null);
      continue;
    }

    cells.push(new Date(year, monthIndex, index - firstDay.getDay() + 1));
  }

  return cells;
}

function addOpenNotificationMonths(date: Date, months: number) {
  const nextDate = new Date(date);
  nextDate.setMonth(nextDate.getMonth() + months);
  return nextDate;
}

function formatOpenNotificationDateKey(date: Date) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;
}

function formatOpenNotificationDateDisplay(value: string) {
  if (!value) return '-';
  return value.replace(/-/g, '.');
}

function formatOpenNotificationMonthLabel(date: Date) {
  return `${date.getFullYear()}년 ${date.getMonth() + 1}월`;
}

function getOpenNotificationTodayEnd() {
  const today = new Date();
  today.setHours(23, 59, 59, 999);
  return today;
}

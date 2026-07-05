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
  loadApplicantManagementRows,
  persistMemberMemos,
  persistMemberMarketingConsent,
  persistMemberTagState,
  type MemberCourseGroup,
  type MemberMemoRecord,
  type MemberPreApplicantRow,
  type MemberViewRow,
  type MemberWorkspace,
} from '../services/memberManagement';

type PreApplicantManagementPageProps = {
  workspace: MemberWorkspace;
  applicationType?: 'pre' | 'formal';
  currentUser?: {
    id: string;
    name: string;
    brand: string | null;
    organization: string | null;
  } | null;
  onOpenMemberDetailTab?: (memberId: string, memberName: string) => void;
};

const SORT_OPTIONS = [
  { label: '최근 지원순', value: 'recent' },
  { label: '이름순(가나다)', value: 'name' },
] as const;

type PreApplicantFilters = {
  query: string;
  supportPrograms: string[];
  referralSource: string;
  stage: string;
  supportDateStart: string;
  supportDateEnd: string;
};

type DateRangeValue = {
  start: string;
  end: string;
};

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

const MEMO_POPOVER_EDGE_PADDING = 16;
const MEMO_POPOVER_GAP = 8;
const MEMO_POPOVER_WIDTH = 280;
const MEMO_POPOVER_HEIGHT = 260;

export function PreApplicantManagementPage({
  workspace,
  applicationType = 'pre',
  currentUser,
  onOpenMemberDetailTab,
}: PreApplicantManagementPageProps) {
  const brand = getMemberWorkspaceBrand(workspace);
  const [rows, setRows] = useState<MemberPreApplicantRow[]>([]);
  const [linkedMembers, setLinkedMembers] = useState<MemberViewRow[]>([]);
  const [programGroups, setProgramGroups] = useState<MemberCourseGroup[]>([]);
  const [isLoading, setIsLoading] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [loadWarning, setLoadWarning] = useState<string | null>(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [sortOrder, setSortOrder] = useState<'recent' | 'name'>('recent');
  const [filters, setFilters] = useState<PreApplicantFilters>({
    query: '',
    supportPrograms: [],
    referralSource: '전체',
    stage: '전체',
    supportDateStart: '',
    supportDateEnd: '',
  });
  const [supportProgramSearchQuery, setSupportProgramSearchQuery] = useState('');
  const [supportProgramBusinessId, setSupportProgramBusinessId] = useState<string | null>(null);
  const [supportProgramOpen, setSupportProgramOpen] = useState(false);
  const [supportDateRangeOpen, setSupportDateRangeOpen] = useState(false);
  const [supportDateRangePickerMonth, setSupportDateRangePickerMonth] = useState(() => new Date());
  const [selectedMemberId, setSelectedMemberId] = useState<string | null>(null);
  const [selectedRowIds, setSelectedRowIds] = useState<string[]>([]);
  const [isMarketingConsentFilterEnabled, setIsMarketingConsentFilterEnabled] = useState(false);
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
      const result = await loadApplicantManagementRows(workspace, applicationType);
      setRows(result.rows);
      setLinkedMembers(result.linkedMembers);
      setProgramGroups(result.programGroups ?? []);
      setLoadWarning(result.warning ?? null);
    } catch {
      setRows([]);
      setLinkedMembers([]);
      setProgramGroups([]);
      setLoadError(applicationType === 'formal' ? '정식 지원자 데이터를 불러오지 못했습니다.' : '사전 지원자 데이터를 불러오지 못했습니다.');
    } finally {
      setIsLoading(false);
    }
  }, [applicationType, workspace]);

  useEffect(() => {
    void refreshRows();
  }, [refreshRows]);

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

  const linkedMemberById = useMemo(() => new Map(linkedMembers.map((member) => [member.id, member])), [linkedMembers]);
  const linkedMemberByContact = useMemo(
    () =>
      new Map(
        linkedMembers.map((member) => [
          `${member.name.trim()}|${member.phone.replace(/[^\d]/g, '')}`,
          member,
        ]),
      ),
    [linkedMembers],
  );

  useEffect(() => {
    setSupportProgramBusinessId((current) => {
      if (current && programGroups.some((group) => group.id === current)) return current;
      return programGroups[0]?.id ?? null;
    });
  }, [programGroups]);

  useEffect(() => {
    setSelectedRowIds((current) => current.filter((id) => rows.some((row) => row.id === id)));
  }, [rows]);

  const normalizedQuery = filters.query.trim().toLowerCase();
  const visibleRows = useMemo(() => {
    const nextRows = rows.filter((row) => {
      const linkedMember = row.linkedMemberId ? linkedMemberById.get(row.linkedMemberId) ?? null : null;
      const contactKey = `${row.name.trim()}|${row.phone.replace(/[^\d]/g, '')}`;
      const fallbackLinkedMember = linkedMember ?? linkedMemberByContact.get(contactKey) ?? null;
      const marketingConsent = fallbackLinkedMember?.smsConsent;
      const matchesQuery =
        !normalizedQuery ||
        [row.name, row.phone, row.email, row.programName, row.referralSource, row.stage, row.appliedAtLabel]
          .join(' ')
          .toLowerCase()
          .includes(normalizedQuery);
      const matchesSupportPrograms =
        !filters.supportPrograms.length || filters.supportPrograms.some((course) => row.programName === course);
      const matchesReferralSource = filters.referralSource === '전체' || row.referralSource === filters.referralSource;
      const matchesStage = filters.stage === '전체' || row.stage === filters.stage;
      const matchesSupportDate =
        (!filters.supportDateStart || row.appliedAtDate >= filters.supportDateStart) &&
        (!filters.supportDateEnd || row.appliedAtDate <= filters.supportDateEnd);
      const matchesMarketingConsent = !isMarketingConsentFilterEnabled || marketingConsent === true;
      return matchesQuery && matchesSupportPrograms && matchesReferralSource && matchesStage && matchesSupportDate && matchesMarketingConsent && Boolean(fallbackLinkedMember || row.linkedMemberId);
    });

    return [...nextRows].sort((left, right) => {
      if (sortOrder === 'name') return left.name.localeCompare(right.name, 'ko');
      return right.appliedAt.localeCompare(left.appliedAt, 'ko');
    });
  }, [filters.referralSource, filters.stage, filters.supportDateEnd, filters.supportDateStart, filters.supportPrograms, isMarketingConsentFilterEnabled, linkedMemberByContact, linkedMemberById, normalizedQuery, rows, sortOrder]);

  const {
    visibleItems: visibleApplicantRows,
    pageSize: applicantPageSize,
    setPageSize: setApplicantPageSize,
    currentPage: applicantCurrentPage,
    pageCount: applicantPageCount,
    startIndex: applicantStartIndex,
    endIndex: applicantEndIndex,
    hasPreviousPage: hasPreviousApplicantPage,
    hasNextPage: hasNextApplicantPage,
    goToPreviousPage: goToPreviousApplicantPage,
    goToNextPage: goToNextApplicantPage,
  } = useInfiniteScroll(visibleRows, {
    initialCount: 20,
    step: 20,
    resetKey: `${sortOrder}|${filters.query}|${filters.supportPrograms.join(',')}|${filters.referralSource}|${filters.stage}|${filters.supportDateStart}|${filters.supportDateEnd}|${visibleRows
      .map((row) => row.id)
      .join(',')}`,
  });

  const supportProgramDisplayLabel = filters.supportPrograms.length
    ? `${filters.supportPrograms[0]}${filters.supportPrograms.length > 1 ? ` 외 ${filters.supportPrograms.length - 1}` : ''}`
    : '지원 교육과정';
  const referralSourceOptions = useMemo(
    () => ['전체', ...Array.from(new Set(rows.map((row) => row.referralSource).filter((value) => value && value !== '-')))],
    [rows],
  );
  const stageOptions = useMemo(
    () => ['전체', ...Array.from(new Set(rows.map((row) => row.stage).filter((value) => value && value !== '-')))],
    [rows],
  );
  const selectedVisibleCount = visibleApplicantRows.filter((row) => selectedRowIds.includes(row.id)).length;
  const allVisibleSelected = visibleApplicantRows.length > 0 && selectedVisibleCount === visibleApplicantRows.length;
  const someVisibleSelected = selectedVisibleCount > 0 && selectedVisibleCount < visibleApplicantRows.length;
  const visibleApplicantRowsToExport = selectedRowIds.length ? rows.filter((row) => selectedRowIds.includes(row.id)) : visibleRows;
  const applicantTitle = applicationType === 'formal' ? '정식 지원자 리스트' : '사전 지원자 리스트';
  const applicantAriaLabel = applicationType === 'formal' ? '정식 지원자 리스트' : '사전 지원자 리스트';
  const downloadButtonLabel = selectedRowIds.length
    ? `선택한 회원 엑셀로 다운로드(${selectedRowIds.length})`
    : '엑셀로 전체 다운로드';
  const downloadFileName = applicationType === 'formal' ? 'formal_applicants.xlsx' : 'pre_applicants.xlsx';
  const downloadSheetName = applicationType === 'formal' ? '정식지원자' : '사전지원자';

  const selectedMember = selectedMemberId ? linkedMembers.find((member) => member.id === selectedMemberId) ?? null : null;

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

  const openMemberDetail = (row: MemberPreApplicantRow) => {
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

  const downloadApplicantExcel = () => {
    if (!visibleApplicantRowsToExport.length) {
      showToast(applicationType === 'formal' ? '다운로드할 정식 지원자가 없습니다.' : '다운로드할 사전 지원자가 없습니다.');
      return;
    }

    const workbook = XLSX.utils.book_new();
    const sheetRows = [
      [
        '이름',
        '전화번호',
        '이메일',
        '가입여부',
        '마케팅수신동의',
        '지원일',
        '지원 교육과정',
        '지원 경로',
        '모집전형 상태',
      ],
      ...visibleApplicantRowsToExport.map((row) => {
        const linkedMember =
          (row.linkedMemberId ? linkedMemberById.get(row.linkedMemberId) ?? null : null) ??
          linkedMemberByContact.get(`${row.name.trim()}|${row.phone.replace(/[^\d]/g, '')}`) ??
          null;
        return [
          row.name,
          row.phone,
          row.email,
          linkedMember?.signupStatus ?? '미가입',
          linkedMember?.smsConsent === true ? '동의' : linkedMember?.smsConsent === false ? '미동의' : '미확인',
          row.appliedAtLabel,
          row.programName,
          row.referralSource,
          row.stage,
        ];
      }),
    ];

    const sheet = XLSX.utils.aoa_to_sheet(sheetRows);
    sheet['!cols'] = [{ wch: 16 }, { wch: 18 }, { wch: 28 }, { wch: 12 }, { wch: 14 }, { wch: 18 }, { wch: 24 }, { wch: 18 }, { wch: 18 }];
    XLSX.utils.book_append_sheet(workbook, sheet, downloadSheetName);
    XLSX.writeFile(workbook, downloadFileName);
    showToast('엑셀 다운로드가 완료되었습니다.');
  };

  const resetFilters = () => {
    setFilters({
      query: '',
      supportPrograms: [],
      referralSource: '전체',
      stage: '전체',
      supportDateStart: '',
      supportDateEnd: '',
    });
    setSearchQuery('');
    setSortOrder('recent');
    setSupportProgramSearchQuery('');
    setSupportProgramBusinessId(programGroups[0]?.id ?? null);
    setSupportProgramOpen(false);
    setSupportDateRangeOpen(false);
    setSupportDateRangePickerMonth(new Date());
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
    <section className="member-page" aria-label={applicantAriaLabel}>
      <div className="member-page__hero">
        <div className="member-page__hero-copy">
          <h1 className="member-page__title">{applicantTitle}</h1>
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
            <span className="member-page__summary-note">{applicationType === 'formal' ? 'formal 모집 지원자' : 'pre 모집 지원자'}</span>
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
            placeholder="이름, 전화번호, 이메일, 지원 프로그램 검색"
            value={filters.query}
            onChange={(event) => {
              setSearchQuery(event.target.value);
              setFilters((current) => ({ ...current, query: event.target.value }));
            }}
          />
        </label>

        <label className="member-page__field">
          <span className="member-page__field-label">지원 교육과정</span>
          <BusinessCourseMultiSelectDropdown
            filterKey="pre-applicant-program"
            label="지원 교육과정"
            value={supportProgramDisplayLabel}
            groups={programGroups}
            isOpen={supportProgramOpen}
            searchQuery={supportProgramSearchQuery}
            selectedOptions={filters.supportPrograms}
            activeGroupId={supportProgramBusinessId}
            onToggle={() => {
              setSupportDateRangeOpen(false);
              setSupportProgramOpen((current) => !current);
            }}
            onSearchQueryChange={setSupportProgramSearchQuery}
            onActiveGroupChange={setSupportProgramBusinessId}
            onToggleOption={(course) =>
              setFilters((current) => {
                const hasCourse = current.supportPrograms.includes(course);
                return {
                  ...current,
                  supportPrograms: hasCourse ? current.supportPrograms.filter((item) => item !== course) : [...current.supportPrograms, course],
                };
              })
            }
            onReset={() => setFilters((current) => ({ ...current, supportPrograms: [] }))}
            onClose={() => setSupportProgramOpen(false)}
          />
        </label>

        <label className="member-page__field">
          <span className="member-page__field-label">지원 경로</span>
          <DropdownSelect
            label="지원 경로"
            value={filters.referralSource}
            placeholder="전체"
            options={referralSourceOptions.map((option) => ({ label: option, value: option }))}
            onChange={(nextValue) => setFilters((current) => ({ ...current, referralSource: nextValue }))}
          />
        </label>

        <label className="member-page__field">
          <span className="member-page__field-label">모집전형</span>
          <DropdownSelect
            label="모집전형"
            value={filters.stage}
            placeholder="전체"
            options={stageOptions.map((option) => ({ label: option, value: option }))}
            onChange={(nextValue) => setFilters((current) => ({ ...current, stage: nextValue }))}
          />
        </label>

        <PreApplicantDateRangePicker
          value={{ start: filters.supportDateStart, end: filters.supportDateEnd }}
          open={supportDateRangeOpen}
          activeMonth={supportDateRangePickerMonth}
          onToggle={() => {
            setSupportProgramOpen(false);
            setSupportDateRangeOpen((current) => !current);
          }}
          onMonthChange={setSupportDateRangePickerMonth}
          onChange={(nextRange) =>
            setFilters((current) => ({
              ...current,
              supportDateStart: nextRange.start,
              supportDateEnd: nextRange.end,
            }))
          }
          onReset={() =>
            setFilters((current) => ({
              ...current,
              supportDateStart: '',
              supportDateEnd: '',
            }))
          }
        />

      </div>

      <div className="member-page__filter-actions">
        <button type="button" className="member-page__secondary-button" onClick={resetFilters}>
          필터 초기화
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
            <label className="member-page__table-sort">
              <span className="member-page__table-sort-label">정렬</span>
              <DropdownSelect
                label="정렬"
                value={sortOrder}
                placeholder="최근 지원순"
                options={SORT_OPTIONS.map((option) => ({ label: option.label, value: option.value }))}
                onChange={(nextValue) => setSortOrder(nextValue as 'recent' | 'name')}
              />
            </label>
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
            {applicationType === 'formal' ? (
              <button type="button" className="member-page__secondary-button" onClick={() => showToast('정식 지원자 업로드 기능은 준비 중입니다.')}>
                정식 지원자 업로드
              </button>
            ) : null}
            <button type="button" className="member-page__secondary-button" onClick={() => showToast('문자 보내기 기능은 준비 중입니다.')}>
              문자 보내기
            </button>
            <button type="button" className="member-page__secondary-button" onClick={downloadApplicantExcel}>
              {downloadButtonLabel}
            </button>
          </div>
        </div>

      <div className="member-page__table-wrap">
        <PaginationControls
          totalCount={visibleRows.length}
          pageSize={applicantPageSize}
          currentPage={applicantCurrentPage}
          pageCount={applicantPageCount}
          startIndex={applicantStartIndex}
          endIndex={applicantEndIndex}
          hasPreviousPage={hasPreviousApplicantPage}
          hasNextPage={hasNextApplicantPage}
          onPageSizeChange={setApplicantPageSize}
          onPreviousPage={goToPreviousApplicantPage}
          onNextPage={goToNextApplicantPage}
          label="사전 지원자 페이지네이션"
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
                        const visibleIds = visibleApplicantRows.map((row) => row.id);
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
                <th className="member-page__th">가입여부</th>
                <th className="member-page__th">마케팅수신동의</th>
                <th className="member-page__th">지원일</th>
                <th className="member-page__th">지원 교육과정</th>
                <th className="member-page__th">지원 경로</th>
                <th className="member-page__th">모집전형 상태</th>
                <th className="member-page__th member-page__th--tag-memo">태그/메모</th>
              </tr>
            </thead>
            <tbody>
              {!isLoading && visibleApplicantRows.length === 0 ? (
                <tr>
                  <td className="member-page__empty" colSpan={11}>
                    {applicationType === 'formal' ? '현재 조건에 맞는 정식 지원자가 없습니다.' : '현재 조건에 맞는 사전 지원자가 없습니다.'}
                  </td>
                </tr>
              ) : null}
              {visibleApplicantRows.map((row) => {
                const linkedMember =
                  (row.linkedMemberId ? linkedMemberById.get(row.linkedMemberId) ?? null : null) ??
                  linkedMemberByContact.get(`${row.name.trim()}|${row.phone.replace(/[^\d]/g, '')}`) ??
                  null;
                const isSelected = selectedRowIds.includes(row.id);
                const isTagged = linkedMember?.tagValue === 'marked';
                const signupStatus = linkedMember?.signupStatus ?? '미가입';
                const marketingConsent =
                  linkedMember?.smsConsent === null ? '미확인' : linkedMember?.smsConsent ? '동의' : '미동의';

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
                      <span className="member-page__chip">{signupStatus}</span>
                    </td>
                    <td className="member-page__td">
                      <span className={`member-page__chip ${linkedMember?.smsConsent ? 'member-page__chip--active' : ''}`}>{marketingConsent}</span>
                    </td>
                    <td className="member-page__td">
                      <span className="member-page__meta">{row.appliedAtLabel}</span>
                    </td>
                    <td className="member-page__td">
                      <span className="member-page__history-item">{row.programName}</span>
                    </td>
                    <td className="member-page__td">
                      <span className="member-page__chip">{row.referralSource}</span>
                    </td>
                    <td className="member-page__td">
                      <span className="member-page__chip">{row.stage}</span>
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
                            aria-label={`${row.name} 메모 ${linkedMember?.memos?.length ?? 0}개 보기`}
                            aria-expanded={activeMemoMemberId === row.id}
                            onClick={() => openMemberMemoPopover(row.id)}
                          >
                            <img src="/assets/chat.svg" alt="" aria-hidden="true" className="company-card__reply-icon" />
                            <span>{linkedMember?.memos?.length ?? 0}</span>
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
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      {memberTagDialogMemberId && memberTagDialogMode ? (
        <TagDialog
          titleId="pre-applicant-tag-dialog-title"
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
          titleId="pre-applicant-memo-dialog-title"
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

function PreApplicantDateRangePicker({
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
  const calendarDays = useMemo(() => buildCalendarDays(activeMonth), [activeMonth]);
  const displayLabel = value.start || value.end ? `${formatDateDisplay(value.start || '')}${value.end ? ` ~ ${formatDateDisplay(value.end)}` : ''}` : '지원일 기간 선택';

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
    const nextValue = formatDateKey(date);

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
      <span className="member-page__field-label">지원일(기간)</span>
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
        <div className="member-page__date-popover" role="dialog" aria-label="지원일 기간 선택">
          <div className="member-page__date-popover-head">
            <strong>{formatMonthLabel(activeMonth)}</strong>
            <div className="member-page__date-popover-nav">
              <button type="button" onClick={() => onMonthChange(addMonths(activeMonth, -1))} aria-label="이전 달">
                ‹
              </button>
              <button type="button" onClick={() => onMonthChange(addMonths(activeMonth, 1))} aria-label="다음 달">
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

              const key = formatDateKey(date);
              const isSelectedStart = value.start === key;
              const isSelectedEnd = value.end === key;
              const isInRange = Boolean(value.start && value.end) && key > value.start && key < value.end;
              const isDisabled = date > getTodayEnd();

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
              <strong>{value.start ? formatDateDisplay(value.start) : '-'}</strong>
            </div>
            <div className="member-page__date-summary">
              <span>종료</span>
              <strong>{value.end ? formatDateDisplay(value.end) : '-'}</strong>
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

function buildCalendarDays(date: Date): Array<Date | null> {
  const firstDay = new Date(date.getFullYear(), date.getMonth(), 1);
  const startIndex = firstDay.getDay();
  const daysInMonth = new Date(date.getFullYear(), date.getMonth() + 1, 0).getDate();
  const totalCells = Math.ceil((startIndex + daysInMonth) / 7) * 7;
  return Array.from({ length: totalCells }, (_, index) => {
    const day = index - startIndex + 1;
    if (day < 1 || day > daysInMonth) return null;
    return new Date(date.getFullYear(), date.getMonth(), day);
  });
}

function formatDateKey(date: Date): string {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function formatDateDisplay(value: string): string {
  if (!value) return '-';
  return value.replace(/-/g, '.');
}

function formatMonthLabel(date: Date): string {
  return new Intl.DateTimeFormat('ko-KR', {
    year: 'numeric',
    month: 'long',
    timeZone: 'Asia/Seoul',
  }).format(date);
}

function addMonths(date: Date, offset: number): Date {
  const next = new Date(date);
  next.setMonth(next.getMonth() + offset);
  return next;
}

function getTodayEnd(): Date {
  const today = new Date();
  today.setHours(23, 59, 59, 999);
  return today;
}

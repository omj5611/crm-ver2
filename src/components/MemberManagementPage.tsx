import { createPortal } from 'react-dom';
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type ChangeEvent } from 'react';
import * as XLSX from 'xlsx';

import { AgeBandDropdown } from './AgeBandDropdown';
import { InterestHierarchyDropdown } from './InterestHierarchyDropdown';
import { TagToggleAction } from './TagToggleAction';
import { TagDialog } from './TagDialog';
import { DropdownSelect } from './DropdownSelect';
import { MemberDetailPage } from './MemberDetailPage';
import { BusinessCourseMultiSelectDropdown } from './BusinessCourseMultiSelectDropdown';
import { PaginationControls } from './PaginationControls';
import { useInfiniteScroll } from '../hooks/useInfiniteScroll';
import { getSupabaseClient, isSupabaseConfigured } from '../lib/supabase';
import {
  getMemberWorkspaceBrand,
  loadMemberManagementRows,
  persistMemberMemos,
  persistMemberMarketingConsent,
  persistMemberTagState,
  type MemberCourseGroup,
  type MemberMemoRecord,
  type MemberViewRow,
  type MemberWorkspace,
} from '../services/memberManagement';

type MemberManagementPageProps = {
  workspace: MemberWorkspace;
  currentUser?: {
    id: string;
    name: string;
    brand: string | null;
    organization: string | null;
  } | null;
  initialSelectedMemberId?: string | null;
  openMemberDetailRequest?: string | null;
};

type MemberFilters = {
  query: string;
  employmentStatus: string;
  supportProgram: string[];
  courseProgram: string[];
  major: string;
  job: string;
  interest: string[];
  joinedDateStart: string;
  joinedDateEnd: string;
  ageBand: string;
  ageBandMin: string;
  ageBandMax: string;
};

type MemberListSortOrder = 'recent_joined' | 'name' | 'oldest_joined';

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

type MemberExcelPreviewRow = {
  name: string;
  phone: string;
  brand: string;
  duplicateStatus: string;
};

type MemberExcelPreview = {
  headers: string[];
  rows: MemberExcelPreviewRow[];
};

type DateRangeValue = {
  start: string;
  end: string;
};

const MEMO_POPOVER_EDGE_PADDING = 16;
const MEMO_POPOVER_GAP = 8;
const MEMO_POPOVER_WIDTH = 280;
const MEMO_POPOVER_HEIGHT = 260;
const MEMBER_EXCEL_TEMPLATE_HEADERS = ['이름', '전화번호', '브랜드값'] as const;

const defaultFilters: MemberFilters = {
  query: '',
  employmentStatus: '',
  supportProgram: [],
  courseProgram: [],
  major: '전공 선택 없음',
  job: '직업 선택 없음',
  interest: [],
  joinedDateStart: '',
  joinedDateEnd: '',
  ageBand: '전체',
  ageBandMin: '',
  ageBandMax: '',
};

const AGE_BANDS = ['전체', '10대', '20대', '30대', '40대', '50대 이상', '직접 설정'] as const;
const EMPLOYMENT_STATUS_OPTIONS = ['미확인', '취업 준비중', '재직중'] as const;
const MAJOR_OPTIONS = ['전공 선택 없음', '경영/경제', '디자인', '컴퓨터공학', '인문/사회', '자연/과학', '예체능', '그 외 전공'] as const;
const JOB_OPTIONS = ['직업 선택 없음', '디자이너', '프론트엔드 개발자', '백엔드 개발자', 'PM/PO', '마케터', 'HR/인사', '그 외 직무'] as const;
const INTEREST_GROUPS = [
  {
    id: 'business-office',
    label: '경영사무/사무',
    options: ['기획/전략/경영', '사무/총무/법무', '인사/노무/교육', '경리/회계/결산', '재무/세무/IR', '사무보조/문서작성'],
  },
  {
    id: 'marketing-publicity',
    label: '마케팅/광고/홍보',
    options: ['AE(광고기획자)', '퍼포먼스마케터', '브랜드마케터', 'CRM마케터', '온라인마케터', '콘텐츠마케터'],
  },
  {
    id: 'production-manufacturing',
    label: '생산/제조',
    options: ['생산관리/공정관리/품질관리', '생산/제조/설비/조립', '포장/가공', '섬유/의류/패션'],
  },
  {
    id: 'research-development',
    label: '연구개발/설계',
    options: ['자동차/조선/기계', '반도체/디스플레이', '화학/에너지/환경', '전기/전자/제어', '기계설계/CAD/CAM', '통신기술/네트워크구축', '바이오/제약/식품'],
  },
  {
    id: 'design',
    label: '디자인',
    options: [
      '그래픽디자이너',
      '3D디자이너',
      '제품디자이너',
      '산업디자이너',
      '광고디자이너',
      '시각디자이너',
      '영상디자이너',
      '웹디자이너',
      'UXUI디자이너',
      '패션디자이너',
      '편집디자이너',
      '실내디자이너',
      '공간디자이너',
      '캐릭터디자이너',
      '환경디자이너',
      '아트디렉터',
      '일러스트레이터',
    ],
  },
  {
    id: 'it-internet',
    label: 'IT/인터넷',
    options: ['웹개발', '응용프로그램개발', 'ERP/시스템개발/설계', '네트워크/서버/보안', 'DBA/데이터베이스', '콘텐츠/사이트운영', '웹기획/PM/웹마케팅', 'HTML/퍼블리싱/UI개발', 'QA', '게임'],
  },
  {
    id: 'trade-distribution',
    label: '무역/유통',
    options: ['무역영업/해외영업', '무역사무/수출입', '구매/자매/재고', '상품기획/MD', '배송/택배/운전', '화물/중장비'],
  },
  {
    id: 'construction',
    label: '건설',
    options: ['건설/설계/인테리어', '시공/현장/감리/공무', '토목/조경/도시/측량', '전기/소방/통신/안전', '환경/플랜드', '부동산/중개/분양/경매'],
  },
] as const;
const SORT_OPTIONS: Array<{ label: string; value: MemberListSortOrder }> = [
  { label: '최근 가입순', value: 'recent_joined' },
  { label: '이름순(가나다)', value: 'name' },
  { label: '오래된순', value: 'oldest_joined' },
];

export function MemberManagementPage({
  workspace,
  currentUser,
  initialSelectedMemberId = null,
  openMemberDetailRequest = null,
}: MemberManagementPageProps) {
  const brand = getMemberWorkspaceBrand(workspace);
  const memberMemoHideTimerRef = useRef<number | null>(null);
  const [rows, setRows] = useState<MemberViewRow[]>([]);
  const [courseGroups, setCourseGroups] = useState<MemberCourseGroup[]>([]);
  const [isLoading, setIsLoading] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [loadWarning, setLoadWarning] = useState<string | null>(null);
  const [filters, setFilters] = useState<MemberFilters>(defaultFilters);
  const [sortOrder, setSortOrder] = useState<MemberListSortOrder>('recent_joined');
  const [selectedMemberIds, setSelectedMemberIds] = useState<string[]>([]);
  const [selectedMemberId, setSelectedMemberId] = useState<string | null>(initialSelectedMemberId);
  const [memberTagDialogMemberId, setMemberTagDialogMemberId] = useState<string | null>(null);
  const [memberTagDialogMode, setMemberTagDialogMode] = useState<'add' | 'remove' | null>(null);
  const [memberTagMemoDraft, setMemberTagMemoDraft] = useState('');
  const [activeMemoMemberId, setActiveMemoMemberId] = useState<string | null>(null);
  const [memberMemoDialogMemberId, setMemberMemoDialogMemberId] = useState<string | null>(null);
  const [memberMemoDraft, setMemberMemoDraft] = useState('');
  const [memberMemoEditTargetId, setMemberMemoEditTargetId] = useState<string | null>(null);
  const [memberMemoPopoverPosition, setMemberMemoPopoverPosition] = useState<MemberMemoPopoverPosition | null>(null);
  const [memberToastMessage, setMemberToastMessage] = useState('복사되었습니다.');
  const [memberToastMounted, setMemberToastMounted] = useState(false);
  const [memberToastVisible, setMemberToastVisible] = useState(false);
  const memberToastFrameRef = useRef<number | null>(null);
  const memberToastTimerRef = useRef<number | null>(null);
  const memberToastExitTimerRef = useRef<number | null>(null);
  const [memberExcelDialogOpen, setMemberExcelDialogOpen] = useState(false);
  const [memberExcelFileName, setMemberExcelFileName] = useState('');
  const [memberExcelPreview, setMemberExcelPreview] = useState<MemberExcelPreview | null>(null);
  const [memberExcelUploadRows, setMemberExcelUploadRows] = useState<MemberExcelPreviewRow[]>([]);
  const [memberExcelError, setMemberExcelError] = useState<string | null>(null);
  const [memberExcelSubmitting, setMemberExcelSubmitting] = useState(false);
  const memberExcelFileInputRef = useRef<HTMLInputElement | null>(null);
  const memberMemoActionRefs = useRef<Record<string, HTMLDivElement | null>>({});
  const [supportProgramSearchQuery, setSupportProgramSearchQuery] = useState('');
  const [courseProgramSearchQuery, setCourseProgramSearchQuery] = useState('');
  const [supportProgramBusinessId, setSupportProgramBusinessId] = useState<string | null>(null);
  const [courseProgramBusinessId, setCourseProgramBusinessId] = useState<string | null>(null);
  const [supportProgramOpen, setSupportProgramOpen] = useState(false);
  const [courseProgramOpen, setCourseProgramOpen] = useState(false);
  const [interestSearchQuery, setInterestSearchQuery] = useState('');
  const [interestOpen, setInterestOpen] = useState(false);
  const [interestActiveGroupId, setInterestActiveGroupId] = useState<string | null>(INTEREST_GROUPS[0]?.id ?? null);
  const [ageBandOpen, setAgeBandOpen] = useState(false);
  const [joinedDateRangeOpen, setJoinedDateRangeOpen] = useState(false);
  const [joinedDateRangePickerMonth, setJoinedDateRangePickerMonth] = useState(() => new Date());
  const [isMarketingConsentFilterEnabled, setIsMarketingConsentFilterEnabled] = useState(false);

  const refreshRows = useCallback(async () => {
    setIsLoading(true);
    setLoadError(null);
    setLoadWarning(null);

    try {
      const result = await loadMemberManagementRows(workspace);
      setRows(result.rows);
      setCourseGroups(result.programGroups ?? []);
      setLoadWarning(result.warning ?? null);
    } catch {
      setRows([]);
      setCourseGroups([]);
      setLoadError('가입 회원 데이터를 불러오지 못했습니다.');
    } finally {
      setIsLoading(false);
    }
  }, [workspace]);

  useEffect(() => {
    let cancelled = false;

    void (async () => {
      if (cancelled) return;
      await refreshRows();
    })();

    return () => {
      cancelled = true;
    };
  }, [refreshRows]);

  const visibleRows = useMemo(() => {
    const normalizedQuery = filters.query.trim().toLowerCase();
    const filteredRows = rows.filter((row) => {
      const matchesQuery =
        !normalizedQuery ||
        [
          row.name,
          row.email,
          row.phone,
          row.status,
          row.interest,
          row.major,
          row.job,
          row.signupLabel,
          row.supportPrograms.join(' '),
          row.courseHistory.join(' '),
        ]
          .join(' ')
          .toLowerCase()
          .includes(normalizedQuery);

      const matchesEmployment = !filters.employmentStatus || row.status === filters.employmentStatus;
      const matchesSupport = !filters.supportProgram.length || filters.supportProgram.some((course) => row.supportPrograms.includes(course));
      const matchesCourse = !filters.courseProgram.length || filters.courseProgram.some((course) => row.courseHistory.includes(course));
      const matchesMajor = filters.major === '전공 선택 없음' || row.majorCategory === filters.major;
      const matchesJob = filters.job === '직업 선택 없음' || row.jobCategory === filters.job;
      const matchesInterest = !filters.interest.length || filters.interest.includes(row.interest);
      const matchesMarketingConsent = !isMarketingConsentFilterEnabled || row.smsConsent === true;
      const matchesJoinedRange =
        (!filters.joinedDateStart || row.joinedAt >= filters.joinedDateStart) &&
        (!filters.joinedDateEnd || row.joinedAt <= filters.joinedDateEnd);
      const matchesAgeBand =
        filters.ageBand === '전체'
          ? true
          : filters.ageBand === '직접 설정'
            ? matchesAgeDirectRange(row.age, filters.ageBandMin, filters.ageBandMax)
            : getAgeBand(row.age) === filters.ageBand;

      return (
        matchesQuery &&
        matchesEmployment &&
        matchesSupport &&
        matchesCourse &&
        matchesMajor &&
        matchesJob &&
        matchesInterest &&
        matchesMarketingConsent &&
        matchesJoinedRange &&
        matchesAgeBand
      );
    });

    const sortedRows = [...filteredRows].sort((left, right) => {
      if (sortOrder === 'name') {
        return left.name.localeCompare(right.name, 'ko');
      }

      const leftTime = left.joinedAt ? new Date(left.joinedAt).getTime() : 0;
      const rightTime = right.joinedAt ? new Date(right.joinedAt).getTime() : 0;

      return sortOrder === 'oldest_joined' ? leftTime - rightTime : rightTime - leftTime;
    });

    return sortedRows;
  }, [filters, isMarketingConsentFilterEnabled, rows, sortOrder]);
  const {
    visibleItems: visibleMemberRows,
    pageSize: memberPageSize,
    setPageSize: setMemberPageSize,
    currentPage: memberCurrentPage,
    pageCount: memberPageCount,
    startIndex: memberStartIndex,
    endIndex: memberEndIndex,
    hasPreviousPage: hasPreviousMemberPage,
    hasNextPage: hasNextMemberPage,
    goToPreviousPage: goToPreviousMemberPage,
    goToNextPage: goToNextMemberPage,
  } = useInfiniteScroll(visibleRows, {
    initialCount: 20,
    step: 20,
    resetKey: `${sortOrder}|${filters.query}|${filters.employmentStatus}|${filters.supportProgram.join(',')}|${filters.courseProgram.join(',')}|${filters.major}|${filters.job}|${filters.interest.join(',')}|${filters.joinedDateStart}|${filters.joinedDateEnd}|${filters.ageBand}|${filters.ageBandMin}|${filters.ageBandMax}|${isMarketingConsentFilterEnabled}|${visibleRows
      .map((row) => row.id)
      .join(',')}`,
  });

  const supportProgramDisplayLabel = filters.supportProgram.length
    ? `${filters.supportProgram[0]}${filters.supportProgram.length > 1 ? ` 외 ${filters.supportProgram.length - 1}` : ''}`
    : '지원 프로그램';
  const courseProgramDisplayLabel = filters.courseProgram.length
    ? `${filters.courseProgram[0]}${filters.courseProgram.length > 1 ? ` 외 ${filters.courseProgram.length - 1}` : ''}`
    : '수강 프로그램';
  const ageBandDisplayLabel =
    filters.ageBand === '직접 설정'
      ? [filters.ageBandMin, filters.ageBandMax].some(Boolean)
        ? `${filters.ageBandMin || '0'}~${filters.ageBandMax || '∞'}세`
        : '직접 설정'
      : filters.ageBand === '전체'
        ? '나이대'
        : filters.ageBand;
  const interestDisplayLabel = filters.interest.length
    ? `${filters.interest[0]}${filters.interest.length > 1 ? ` 외 ${filters.interest.length - 1}` : ''}`
    : '관심분야';

  const selectedVisibleCount = visibleMemberRows.filter((row) => selectedMemberIds.includes(row.id)).length;
  const allVisibleSelected = visibleMemberRows.length > 0 && selectedVisibleCount === visibleMemberRows.length;
  const someVisibleSelected = selectedVisibleCount > 0 && selectedVisibleCount < visibleMemberRows.length;

  useEffect(() => {
    setSelectedMemberIds((current) => current.filter((id) => rows.some((row) => row.id === id)));
  }, [rows]);

  useEffect(() => {
    if (selectedMemberId && !rows.some((row) => row.id === selectedMemberId)) {
      setSelectedMemberId(null);
    }
  }, [rows, selectedMemberId]);

  useEffect(() => {
    if (!openMemberDetailRequest) return;
    const [memberId] = openMemberDetailRequest.split(':');
    if (memberId) {
      setSelectedMemberId(memberId);
    }
  }, [openMemberDetailRequest]);

  useEffect(() => {
    setSupportProgramBusinessId((current) => {
      if (current && courseGroups.some((group) => group.id === current)) return current;
      return courseGroups[0]?.id ?? null;
    });
    setCourseProgramBusinessId((current) => {
      if (current && courseGroups.some((group) => group.id === current)) return current;
      return courseGroups[0]?.id ?? null;
    });
  }, [courseGroups]);

  const updateFilter = <K extends keyof MemberFilters>(key: K, value: MemberFilters[K]) => {
    setFilters((current) => ({ ...current, [key]: value }));
  };

  const resetFilters = () => {
    setFilters(defaultFilters);
    setSortOrder('recent_joined');
    setSupportProgramSearchQuery('');
    setCourseProgramSearchQuery('');
    setInterestSearchQuery('');
    setInterestActiveGroupId(INTEREST_GROUPS[0]?.id ?? null);
    setSupportProgramBusinessId(courseGroups[0]?.id ?? null);
    setCourseProgramBusinessId(courseGroups[0]?.id ?? null);
    setSupportProgramOpen(false);
    setCourseProgramOpen(false);
    setInterestOpen(false);
    setAgeBandOpen(false);
    setJoinedDateRangeOpen(false);
    setJoinedDateRangePickerMonth(new Date());
  };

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
      top = aboveTop >= MEMO_POPOVER_EDGE_PADDING ? aboveTop : Math.max(MEMO_POPOVER_EDGE_PADDING, window.innerHeight - MEMO_POPOVER_HEIGHT - MEMO_POPOVER_EDGE_PADDING);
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

  const clearMemberToastTimers = () => {
    if (memberToastFrameRef.current !== null) {
      window.cancelAnimationFrame(memberToastFrameRef.current);
      memberToastFrameRef.current = null;
    }

    if (memberToastTimerRef.current !== null) {
      window.clearTimeout(memberToastTimerRef.current);
      memberToastTimerRef.current = null;
    }

    if (memberToastExitTimerRef.current !== null) {
      window.clearTimeout(memberToastExitTimerRef.current);
      memberToastExitTimerRef.current = null;
    }
  };

  const showMemberToast = (message: string) => {
    clearMemberToastTimers();
    setMemberToastMessage(message);
    setMemberToastMounted(true);
    setMemberToastVisible(false);

    memberToastFrameRef.current = window.requestAnimationFrame(() => {
      setMemberToastVisible(true);
      memberToastFrameRef.current = null;
    });

    memberToastTimerRef.current = window.setTimeout(() => {
      setMemberToastVisible(false);
      memberToastExitTimerRef.current = window.setTimeout(() => {
        setMemberToastMounted(false);
        memberToastExitTimerRef.current = null;
      }, 180);
      memberToastTimerRef.current = null;
    }, 2200);
  };

  const copyValueToClipboard = async (value: string, options?: { showToast?: boolean }) => {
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

    if (options?.showToast) {
      showMemberToast('복사되었습니다.');
    }
  };

  useEffect(
    () => () => {
      clearMemberToastTimers();
    },
    [],
  );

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
    const previousRows = rows;
    const nextMemoRecord = nextTagged && nextMemo ? createMemberMemoRecord(nextMemo, currentUser, brand) : null;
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

    setRows(nextRows);

    try {
      await persistMemberTagState(memberTagDialogMemberId, nextTagged);
      if (nextMemoRecord) {
        const currentRow = previousRows.find((row) => row.id === memberTagDialogMemberId);
        const nextMemos = [nextMemoRecord, ...(currentRow?.memos ?? [])];
        try {
          await persistMemberMemos(memberTagDialogMemberId, nextMemos);
        } catch {
          setRows(nextTaggedRows);
          setLoadWarning('회원 메모를 저장하지 못했습니다.');
        }
      }
      closeMemberTagDialog();
    } catch {
      setRows(previousRows);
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

  const beginEditMemberMemo = (memberId: string, memo: MemberMemoEntry) => {
    setActiveMemoMemberId(memberId);
    setMemberMemoDraft(memo.body);
    setMemberMemoEditTargetId(memo.id);
  };

  const saveMemberMemo = async (memberId: string) => {
    const nextMemo = memberMemoDraft.trim();
    if (!nextMemo) return;

    const currentRow = rows.find((row) => row.id === memberId);
    if (!currentRow) return;

    const currentMemos = currentRow.memos ?? [];
    const nextMemos = memberMemoEditTargetId
      ? currentMemos.map((memo) =>
          memo.id === memberMemoEditTargetId
            ? {
                ...memo,
                content: nextMemo,
              }
            : memo,
        )
      : [
          createMemberMemoRecord(nextMemo, currentUser, brand),
          ...currentMemos,
        ];

    const previousRows = rows;
    setRows((current) => current.map((row) => (row.id === memberId ? { ...row, memos: nextMemos } : row)));

    try {
      await persistMemberMemos(memberId, nextMemos);
      closeMemberMemoDialog();
    } catch {
      setRows(previousRows);
      setLoadWarning('회원 메모를 저장하지 못했습니다.');
    }
  };

  const deleteMemberMemo = async (memberId: string, memoId: string) => {
    const currentRow = rows.find((row) => row.id === memberId);
    if (!currentRow) return;

    const nextMemos = (currentRow.memos ?? []).filter((memo) => memo.id !== memoId);
    const previousRows = rows;
    setRows((current) => current.map((row) => (row.id === memberId ? { ...row, memos: nextMemos } : row)));

    try {
      await persistMemberMemos(memberId, nextMemos);
      if (memberMemoEditTargetId === memoId) {
        setMemberMemoEditTargetId(null);
        setMemberMemoDraft('');
      }
    } catch {
      setRows(previousRows);
      setLoadWarning('회원 메모를 삭제하지 못했습니다.');
    }
  };

  const addMemberDetailMemo = async (memberId: string, nextMemo: string) => {
    const currentRow = rows.find((row) => row.id === memberId);
    if (!currentRow) return;

    const nextMemos = [createMemberMemoRecord(nextMemo, currentUser, brand), ...(currentRow.memos ?? [])];
    const previousRows = rows;
    setRows((current) => current.map((row) => (row.id === memberId ? { ...row, memos: nextMemos } : row)));

    try {
      await persistMemberMemos(memberId, nextMemos);
    } catch {
      setRows(previousRows);
      setLoadWarning('회원 메모를 저장하지 못했습니다.');
    }
  };

  const editMemberDetailMemo = async (memberId: string, memoId: string, nextMemo: string) => {
    const currentRow = rows.find((row) => row.id === memberId);
    if (!currentRow) return;

    const nextMemos = (currentRow.memos ?? []).map((memo) =>
      memo.id === memoId
        ? {
            ...memo,
            content: nextMemo,
          }
        : memo,
    );

    const previousRows = rows;
    setRows((current) => current.map((row) => (row.id === memberId ? { ...row, memos: nextMemos } : row)));

    try {
      await persistMemberMemos(memberId, nextMemos);
    } catch {
      setRows(previousRows);
      setLoadWarning('회원 메모를 저장하지 못했습니다.');
    }
  };

  const deleteMemberDetailMemo = async (memberId: string, memoId: string) => {
    const currentRow = rows.find((row) => row.id === memberId);
    if (!currentRow) return;

    const nextMemos = (currentRow.memos ?? []).filter((memo) => memo.id !== memoId);
    const previousRows = rows;
    setRows((current) => current.map((row) => (row.id === memberId ? { ...row, memos: nextMemos } : row)));

    try {
      await persistMemberMemos(memberId, nextMemos);
    } catch {
      setRows(previousRows);
      setLoadWarning('회원 메모를 삭제하지 못했습니다.');
    }
  };

  const revokeMemberMarketingConsent = async (memberId: string) => {
    const previousRows = rows;
    setRows((current) =>
      current.map((row) =>
        row.id === memberId
          ? {
              ...row,
              smsConsent: false,
              rawMetadata: {
                ...row.rawMetadata,
                sms_consent: false,
              },
            }
          : row,
      ),
    );

    try {
      await persistMemberMarketingConsent(memberId, false);
      showMemberToast('마케팅 수신 거부가 완료되었습니다.');
    } catch {
      setRows(previousRows);
      setLoadWarning('마케팅 수신 동의를 변경하지 못했습니다.');
    }
  };

  const openMemberExcelDialog = () => {
    setMemberExcelDialogOpen(true);
    setMemberExcelFileName('');
    setMemberExcelPreview(null);
    setMemberExcelUploadRows([]);
    setMemberExcelError(null);
    if (memberExcelFileInputRef.current) {
      memberExcelFileInputRef.current.value = '';
    }
  };

  const closeMemberExcelDialog = () => {
    setMemberExcelDialogOpen(false);
    setMemberExcelFileName('');
    setMemberExcelPreview(null);
    setMemberExcelUploadRows([]);
    setMemberExcelError(null);
    if (memberExcelFileInputRef.current) {
      memberExcelFileInputRef.current.value = '';
    }
  };

  const downloadMemberExcelTemplate = () => {
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([Array.from(MEMBER_EXCEL_TEMPLATE_HEADERS)]);
    sheet['!cols'] = [{ wch: 18 }, { wch: 18 }, { wch: 24 }];
    XLSX.utils.book_append_sheet(workbook, sheet, '회원 템플릿');
    XLSX.writeFile(workbook, 'member_excel_template.xlsx');
    showMemberToast('템플릿이 다운로드되었습니다.');
  };

  const downloadMemberExcel = () => {
    const exportRows = selectedMemberIds.length
      ? rows.filter((row) => selectedMemberIds.includes(row.id))
      : visibleRows;

    if (!exportRows.length) {
      showMemberToast('다운로드할 회원이 없습니다.');
      return;
    }

    const workbook = XLSX.utils.book_new();
    const sheetRows = [
      [
        '이름',
        '전화번호',
        '이메일',
        '가입여부',
        '가입경로',
        '상태',
        '관심분야',
        '전공',
        '직무',
        '가입일',
        '지원이력',
        '수강이력',
      ],
      ...exportRows.map((row) => [
        row.name,
        row.phone,
        row.email,
        row.signupStatus,
        row.signupLabel,
        row.status,
        row.interest,
        row.major,
        row.job,
        row.joinedAtLabel,
        row.applicationHistory
          .map((application) => `${application.courseName} (${application.appliedAt})`)
          .join('\n'),
        row.courseHistory.join(', '),
      ]),
    ];
    const sheet = XLSX.utils.aoa_to_sheet(sheetRows);
    sheet['!cols'] = [
      { wch: 16 },
      { wch: 16 },
      { wch: 24 },
      { wch: 12 },
      { wch: 16 },
      { wch: 12 },
      { wch: 16 },
      { wch: 16 },
      { wch: 16 },
      { wch: 16 },
      { wch: 36 },
      { wch: 28 },
    ];
    XLSX.utils.book_append_sheet(workbook, sheet, '회원 목록');
    const fileName = `member_list_${formatExcelDateStamp(new Date())}.xlsx`;
    XLSX.writeFile(workbook, fileName);
    showMemberToast('엑셀 다운로드가 완료되었습니다.');
  };

  const parseMemberExcelFile = async (file: File) => {
    setMemberExcelFileName(file.name);
    setMemberExcelError(null);

    try {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: 'array' });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      if (!sheet) {
        setMemberExcelPreview(null);
        setMemberExcelUploadRows([]);
        setMemberExcelError('엑셀 시트를 읽을 수 없습니다.');
        return;
      }

      const rawRows = XLSX.utils.sheet_to_json<string[]>(sheet, { header: 1, defval: '' }) as string[][];
      const [headerRow = [], ...bodyRows] = rawRows;
      const normalizedHeaders = headerRow.map((value) => String(value).trim());
      const expectedHeaders = Array.from(MEMBER_EXCEL_TEMPLATE_HEADERS);
      const hasHeaderMismatch = expectedHeaders.some((header, index) => normalizedHeaders[index] !== header);

      const parsedRows = bodyRows
        .map((row) => {
          const name = String(row[0] ?? '').trim();
          const phone = String(row[1] ?? '').trim();
          const brand = String(row[2] ?? '').trim().toUpperCase();
          if (!name && !phone && !brand) return null;

          return {
            name,
            phone,
            brand,
            duplicateStatus: '',
          } satisfies MemberExcelPreviewRow;
        })
        .filter(Boolean) as MemberExcelPreviewRow[];

      const existingKeys = new Set(rows.map((row) => makeMemberExcelKey(row.name, row.phone, row.brand)));
      const seenKeys = new Set<string>();
      const previewRows = parsedRows.map((row) => {
        const key = makeMemberExcelKey(row.name, row.phone, row.brand);
        const duplicateInFile = seenKeys.has(key);
        const duplicateWithExisting = existingKeys.has(key);
        const duplicateStatus = duplicateInFile
          ? '파일 내 중복'
          : duplicateWithExisting
            ? '기존 회원 중복'
            : row.brand !== 'SNIPERFACTORY' && row.brand !== 'INSIDEOUT'
              ? '브랜드 오류'
              : !row.name || !row.phone
                ? '필수값 누락'
                : '정상';
        seenKeys.add(key);
        return { ...row, duplicateStatus };
      });

      setMemberExcelPreview({
        headers: normalizedHeaders.length ? normalizedHeaders : expectedHeaders,
        rows: previewRows,
      });
      setMemberExcelUploadRows(previewRows);

      if (hasHeaderMismatch) {
        setMemberExcelError('템플릿 컬럼은 이름 / 전화번호 / 브랜드값이어야 합니다.');
      } else if (!previewRows.length) {
        setMemberExcelError('업로드할 데이터가 없습니다.');
      } else if (previewRows.some((row) => row.duplicateStatus !== '정상')) {
        setMemberExcelError('중복 또는 잘못된 값이 있습니다. 업로드 전에 확인해 주세요.');
      }
    } catch {
      setMemberExcelPreview(null);
      setMemberExcelUploadRows([]);
      setMemberExcelError('엑셀 파일을 읽지 못했습니다.');
    }
  };

  const handleMemberExcelFileChange = (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;
    void parseMemberExcelFile(file);
  };

  const handleMemberExcelSubmit = async () => {
    const invalidRows = memberExcelUploadRows.filter(
      (row) => row.duplicateStatus !== '정상' || !row.name || !row.phone || (row.brand !== 'SNIPERFACTORY' && row.brand !== 'INSIDEOUT'),
    );

    if (!memberExcelUploadRows.length) {
      setMemberExcelError('업로드할 데이터가 없습니다.');
      return;
    }

    if (invalidRows.length) {
      setMemberExcelError('중복 또는 잘못된 값이 있습니다. 업로드 전에 확인해 주세요.');
      return;
    }

    const payload = memberExcelUploadRows.map((row) => ({
      id: crypto.randomUUID(),
      name: row.name,
      phone: row.phone,
      email: null,
      role: 'USER',
      brand: row.brand,
      organization: null,
      company_id: null,
      position: null,
      status: '미가입',
      tag: null,
      memos: [],
      metadata: {
        sms_consent: false,
      },
    }));

    setMemberExcelSubmitting(true);

    try {
      if (isSupabaseConfigured) {
        const client = getSupabaseClient();
        const { error } = await client.from('users').insert(payload);
        if (error) throw error;
      }

      setRows((current) => [
        ...payload.map((item) => createImportedMemberRow(item)),
        ...current,
      ]);
      showMemberToast('엑셀 일괄 등록이 완료되었습니다.');
      closeMemberExcelDialog();
      if (isSupabaseConfigured) {
        void refreshRows();
      }
    } catch {
      setMemberExcelError('엑셀 일괄 등록에 실패했습니다.');
    } finally {
      setMemberExcelSubmitting(false);
    }
  };

  const selectedMember = selectedMemberId ? rows.find((row) => row.id === selectedMemberId) ?? null : null;

  if (selectedMember) {
    return (
      <>
        <MemberDetailPage
          member={selectedMember}
          isTagged={selectedMember.tagValue === 'marked'}
          onBack={() => setSelectedMemberId(null)}
          onCopyValue={(value) => void copyValueToClipboard(value)}
          onShowToast={showMemberToast}
          onOpenTag={() => openMemberTagDialog(selectedMember.id, selectedMember.tagValue !== 'marked')}
          onMemoAdd={(memo) => void addMemberDetailMemo(selectedMember.id, memo)}
          onMemoEdit={(memoId, nextMemo) => void editMemberDetailMemo(selectedMember.id, memoId, nextMemo)}
          onMemoDelete={(memoId) => void deleteMemberDetailMemo(selectedMember.id, memoId)}
          onRevokeMarketingConsent={() => revokeMemberMarketingConsent(selectedMember.id)}
        />

        {memberTagDialogMemberId && memberTagDialogMode ? (
          <TagDialog
            titleId="member-tag-dialog-title"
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

        {memberToastMounted ? (
          <div className={`copy-toast ${memberToastVisible ? 'copy-toast--visible' : 'copy-toast--hidden'}`} role="status" aria-live="polite">
            {memberToastMessage}
          </div>
        ) : null}
      </>
    );
  }

  return (
    <section className="member-page" aria-label="회원 리스트">
      <div className="member-page__hero">
        <div className="member-page__hero-copy">
          <h1 className="member-page__title">회원 리스트</h1>
        </div>

        <div className="member-page__summary">
          <article className="member-page__summary-card">
            <span className="member-page__summary-label">활성 브랜드</span>
            <strong className="member-page__summary-value">{brand}</strong>
            <span className="member-page__summary-note">{workspace}</span>
          </article>
          <article className="member-page__summary-card">
            <span className="member-page__summary-label">조회 회원</span>
            <strong className="member-page__summary-value">{visibleRows.length}명</strong>
            <span className="member-page__summary-note">필터 적용 결과</span>
          </article>
          <article className="member-page__summary-card">
            <span className="member-page__summary-label">선택 회원</span>
            <strong className="member-page__summary-value">{selectedVisibleCount}명</strong>
            <span className="member-page__summary-note">현재 목록에서 선택</span>
          </article>
        </div>
      </div>

      <div className="member-page__filters" aria-label="회원 필터">
        <label className="member-page__field member-page__field--search">
          <span className="member-page__field-label">검색</span>
          <input
            type="search"
            className="member-page__control"
            placeholder="이름, 전화번호, 관심분야 검색"
            value={filters.query}
            onChange={(event) => updateFilter('query', event.target.value)}
          />
        </label>

        <label className="member-page__field">
          <span className="member-page__field-label">취업/재직 상태</span>
          <DropdownSelect
            label="취업/재직 상태"
            value={filters.employmentStatus}
            placeholder="취업/재직 상태"
            options={EMPLOYMENT_STATUS_OPTIONS.map((option) => ({ label: option, value: option }))}
            onChange={(nextValue) => updateFilter('employmentStatus', nextValue)}
          />
        </label>

        <BusinessCourseMultiSelectDropdown
          filterKey="member-support"
          label="지원 프로그램"
          value={supportProgramDisplayLabel}
          groups={courseGroups}
          isOpen={supportProgramOpen}
          searchQuery={supportProgramSearchQuery}
          activeGroupId={supportProgramBusinessId}
          selectedOptions={filters.supportProgram}
          onActiveGroupChange={setSupportProgramBusinessId}
          onSearchQueryChange={setSupportProgramSearchQuery}
          onToggle={() => {
            setCourseProgramOpen(false);
            setJoinedDateRangeOpen(false);
            setInterestOpen(false);
            setAgeBandOpen(false);
            setSupportProgramOpen((current) => !current);
          }}
          onToggleOption={(option) =>
            updateFilter(
              'supportProgram',
              filters.supportProgram.includes(option)
                ? filters.supportProgram.filter((item) => item !== option)
                : [...filters.supportProgram, option],
            )
          }
          onReset={() => updateFilter('supportProgram', [])}
          onClose={() => setSupportProgramOpen(false)}
        />

        <BusinessCourseMultiSelectDropdown
          filterKey="member-course"
          label="수강 프로그램"
          value={courseProgramDisplayLabel}
          groups={courseGroups}
          isOpen={courseProgramOpen}
          searchQuery={courseProgramSearchQuery}
          activeGroupId={courseProgramBusinessId}
          selectedOptions={filters.courseProgram}
          onActiveGroupChange={setCourseProgramBusinessId}
          onSearchQueryChange={setCourseProgramSearchQuery}
          onToggle={() => {
            setSupportProgramOpen(false);
            setJoinedDateRangeOpen(false);
            setInterestOpen(false);
            setAgeBandOpen(false);
            setCourseProgramOpen((current) => !current);
          }}
          onToggleOption={(option) =>
            updateFilter(
              'courseProgram',
              filters.courseProgram.includes(option)
                ? filters.courseProgram.filter((item) => item !== option)
                : [...filters.courseProgram, option],
            )
          }
          onReset={() => updateFilter('courseProgram', [])}
          onClose={() => setCourseProgramOpen(false)}
        />

        <label className="member-page__field">
          <span className="member-page__field-label">전공</span>
          <DropdownSelect
            label="전공"
            value={filters.major}
            placeholder="전공"
            options={MAJOR_OPTIONS.map((option) => ({ label: option, value: option }))}
            onChange={(nextValue) => updateFilter('major', nextValue)}
          />
        </label>

        <label className="member-page__field">
          <span className="member-page__field-label">직무</span>
          <DropdownSelect
            label="직무"
            value={filters.job}
            placeholder="직무"
            options={JOB_OPTIONS.map((option) => ({ label: option, value: option }))}
            onChange={(nextValue) => updateFilter('job', nextValue)}
          />
        </label>

        <label className="member-page__field">
          <span className="member-page__field-label">관심분야</span>
          <InterestHierarchyDropdown
            filterKey="member-interest"
            label="관심분야"
            values={filters.interest}
            groups={INTEREST_GROUPS.map((group) => ({ id: group.id, label: group.label, options: [...group.options] }))}
            isOpen={interestOpen}
            searchQuery={interestSearchQuery}
            activeGroupId={interestActiveGroupId}
            onToggle={() => {
              setSupportProgramOpen(false);
              setCourseProgramOpen(false);
              setJoinedDateRangeOpen(false);
              setAgeBandOpen(false);
              setInterestOpen((current) => !current);
            }}
            onSearchQueryChange={setInterestSearchQuery}
            onActiveGroupChange={setInterestActiveGroupId}
            onToggleOption={(nextValue) =>
              setFilters((current) => {
                const exists = current.interest.includes(nextValue);
                return {
                  ...current,
                  interest: exists ? current.interest.filter((item) => item !== nextValue) : [...current.interest, nextValue],
                };
              })
            }
            onReset={() => updateFilter('interest', [])}
            onClose={() => setInterestOpen(false)}
          />
        </label>

        <MemberDateRangePicker
          value={{ start: filters.joinedDateStart, end: filters.joinedDateEnd }}
          open={joinedDateRangeOpen}
          activeMonth={joinedDateRangePickerMonth}
          onToggle={() => {
            setSupportProgramOpen(false);
            setCourseProgramOpen(false);
            setInterestOpen(false);
            setAgeBandOpen(false);
            setJoinedDateRangeOpen((current) => !current);
          }}
          onMonthChange={setJoinedDateRangePickerMonth}
          onChange={(nextRange) => {
            updateFilter('joinedDateStart', nextRange.start);
            updateFilter('joinedDateEnd', nextRange.end);
          }}
          onReset={() => {
            updateFilter('joinedDateStart', '');
            updateFilter('joinedDateEnd', '');
          }}
        />

        <label className="member-page__field">
          <span className="member-page__field-label">나이대</span>
          <AgeBandDropdown
            filterKey="member-age-band"
            label="나이대"
            value={filters.ageBand}
            displayValue={ageBandDisplayLabel}
            options={AGE_BANDS}
            isOpen={ageBandOpen}
            customMin={filters.ageBandMin}
            customMax={filters.ageBandMax}
            onToggle={() => {
              setSupportProgramOpen(false);
              setCourseProgramOpen(false);
              setInterestOpen(false);
              setJoinedDateRangeOpen(false);
              setAgeBandOpen((current) => !current);
            }}
            onSelectOption={(nextValue) => {
              updateFilter('ageBand', nextValue);
              if (nextValue !== '직접 설정') {
                updateFilter('ageBandMin', '');
                updateFilter('ageBandMax', '');
              }
            }}
            onCustomMinChange={(nextValue) => updateFilter('ageBandMin', nextValue)}
            onCustomMaxChange={(nextValue) => updateFilter('ageBandMax', nextValue)}
            onReset={() => {
              updateFilter('ageBand', '전체');
              updateFilter('ageBandMin', '');
              updateFilter('ageBandMax', '');
            }}
            onClose={() => setAgeBandOpen(false)}
          />
        </label>

        <div className="member-page__filter-actions">
          <button type="button" className="member-page__secondary-button" onClick={resetFilters}>
            필터 초기화
          </button>
        </div>
      </div>

      <div className="member-page__table-card">
        <div className="member-page__table-head">
          <div className="member-page__table-summary">
            <div className={`member-page__status ${isLoading ? 'member-page__status--loading' : ''}`}>
              {isLoading ? '불러오는 중' : loadError ? '오류' : `전체 ${visibleRows.length}명`}
            </div>
            <label className="member-page__table-sort">
              <span className="member-page__table-sort-label">정렬</span>
              <DropdownSelect
                label="정렬"
                value={sortOrder}
                placeholder="최근 가입순"
                options={SORT_OPTIONS.map((option) => ({ label: option.label, value: option.value }))}
                onChange={(nextValue) => setSortOrder(nextValue as MemberListSortOrder)}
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
            <button type="button" className="member-page__secondary-button" onClick={() => showMemberToast('문자 보내기 기능은 준비 중입니다.')}>
              문자 보내기
            </button>
            <button type="button" className="member-page__secondary-button" onClick={downloadMemberExcel}>
              {selectedMemberIds.length ? `선택 회원 엑셀로 다운로드(${selectedMemberIds.length})` : '엑셀로 전체 다운로드'}
            </button>
            <button type="button" className="member-page__primary-button" onClick={openMemberExcelDialog}>
              엑셀로 일괄 등록하기
            </button>
          </div>
        </div>

        {loadError ? <div className="member-page__alert member-page__alert--error">{loadError}</div> : null}
      {loadWarning ? <div className="member-page__alert member-page__alert--warning">{loadWarning}</div> : null}
        <PaginationControls
          totalCount={visibleRows.length}
          pageSize={memberPageSize}
          currentPage={memberCurrentPage}
          pageCount={memberPageCount}
          startIndex={memberStartIndex}
          endIndex={memberEndIndex}
          hasPreviousPage={hasPreviousMemberPage}
          hasNextPage={hasNextMemberPage}
          onPageSizeChange={setMemberPageSize}
          onPreviousPage={goToPreviousMemberPage}
          onNextPage={goToNextMemberPage}
          label="회원 리스트 페이지네이션"
          className="member-page__pagination"
        />

        <div className="member-page__table-wrap">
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
                      setSelectedMemberIds((current) => {
                        const visibleIds = visibleMemberRows.map((row) => row.id);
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
                <th className="member-page__th">상태</th>
                <th className="member-page__th">관심분야</th>
                <th className="member-page__th">마케팅수신동의</th>
                <th className="member-page__th">가입여부 및 가입경로</th>
                <th className="member-page__th">지원이력</th>
                <th className="member-page__th">수강이력</th>
                <th className="member-page__th member-page__th--tag-memo">태그/메모</th>
              </tr>
            </thead>
            <tbody>
              {!isLoading && visibleRows.length === 0 ? (
                <tr>
                  <td className="member-page__empty" colSpan={11}>
                    현재 조건에 맞는 회원이 없습니다.
                  </td>
                </tr>
              ) : null}
              {visibleMemberRows.map((row) => {
                const isSelected = selectedMemberIds.includes(row.id);
                const isTagged = row.tagValue === 'marked';
                const memberMemos = row.memos ?? [];
                const isMemoOpen = activeMemoMemberId === row.id;
                const memberTagActionLabel = isTagged ? '태그 해제' : '태그 추가';
                return (
                  <tr
                    key={row.id}
                    className={isSelected ? 'member-page__row member-page__row--selected' : 'member-page__row'}
                    role="button"
                    tabIndex={0}
                    onClick={(event) => {
                      const target = event.target as HTMLElement;
                      if (target.closest('button, input, label, a')) return;
                      setSelectedMemberId(row.id);
                    }}
                    onKeyDown={(event) => {
                      if (event.key === 'Enter' || event.key === ' ') {
                        const target = event.target as HTMLElement;
                        if (target.closest('button, input, label, a')) return;
                        event.preventDefault();
                        setSelectedMemberId(row.id);
                      }
                    }}
                  >
                    <td className="member-page__td member-page__td--check">
                      <input
                        type="checkbox"
                        aria-label={`${row.name} 선택`}
                        checked={isSelected}
                        onChange={(event) => {
                          const nextChecked = event.target.checked;
                          setSelectedMemberIds((current) =>
                            nextChecked ? Array.from(new Set([...current, row.id])) : current.filter((id) => id !== row.id),
                          );
                        }}
                      />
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
                            void copyValueToClipboard(row.phone);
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
                        {row.email ? (
                          <button
                            type="button"
                            className="company-detail__copy-button member-page__copy-button"
                          aria-label={`${row.name} 이메일 복사`}
                          onClick={(event) => {
                            event.stopPropagation();
                            void copyValueToClipboard(row.email);
                          }}
                        >
                            <img src="/assets/copy.svg" alt="" aria-hidden="true" className="company-detail__copy-icon" />
                          </button>
                        ) : null}
                      </div>
                    </td>
                    <td className="member-page__td">
                      <span className="member-page__chip">{row.status}</span>
                    </td>
                    <td className="member-page__td">
                      <span className="member-page__meta">{row.interest}</span>
                    </td>
                    <td className="member-page__td">
                      <span className={`member-page__badge ${row.smsConsent ? 'member-page__badge--positive' : 'member-page__badge--neutral'}`}>
                        {row.smsConsent ? '동의' : '미동의'}
                      </span>
                    </td>
                    <td className="member-page__td">
                      <div className="member-page__joined">
                        <span className="member-page__chip">{row.signupStatus}</span>
                        {row.signupStatus === '가입 완료' ? (
                          <>
                            <span className="member-page__meta">{row.signupLabel}</span>
                            <span className="member-page__joined-date">{row.joinedAtLabel}</span>
                          </>
                        ) : null}
                      </div>
                    </td>
                    <td className="member-page__td">
                      {row.supportPrograms.length ? (
                        <div className="member-page__history-stack">
                          {row.supportPrograms.map((program) => (
                            <span key={program} className="member-page__history-item">
                              {program}
                            </span>
                          ))}
                        </div>
                      ) : (
                        <span className="member-page__empty-text">지원 이력 없음</span>
                      )}
                    </td>
                    <td className="member-page__td">
                      {row.courseHistory.length ? (
                        <div className="member-page__tags">
                          {row.courseHistory.slice(0, 2).map((course) => (
                            <span key={course} className="member-page__tag member-page__tag--soft">
                              {course}
                            </span>
                          ))}
                          {row.courseHistory.length > 2 ? <span className="member-page__tag member-page__tag--muted">+{row.courseHistory.length - 2}</span> : null}
                        </div>
                      ) : (
                        <span className="member-page__empty-text">수강 이력 없음</span>
                      )}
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
                          ariaLabel={`${row.name} ${memberTagActionLabel}`}
                          onClick={() => openMemberTagDialog(row.id, !isTagged)}
                        />

                        <div
                          ref={(node) => {
                            memberMemoActionRefs.current[row.id] = node;
                          }}
                          className={`company-card__reply-wrap ${isMemoOpen ? 'company-card__reply-wrap--open' : ''}`}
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
                            aria-label={`${row.name} 메모 ${memberMemos.length}개 보기`}
                            aria-expanded={isMemoOpen}
                            onClick={() => openMemberMemoPopover(row.id)}
                          >
                            <img src="/assets/chat.svg" alt="" aria-hidden="true" className="company-card__reply-icon" />
                            <span>{memberMemos.length}</span>
                          </button>

                          {isMemoOpen && memberMemoPopoverPosition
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
                                    <button
                                      type="button"
                                      className="company-card__reply-add"
                                      onClick={() => openMemberMemoDialog(row.id)}
                                    >
                                      메모 추가
                                    </button>
                                  </div>
                                  {memberMemos.length ? (
                                    <div className="company-card__reply-popover-list">
                                      {memberMemos.map((memo) => {
                                        const isMine = memo.authorId === currentUser?.id;
                                        const memoModel: MemberMemoEntry = {
                                          id: memo.id,
                                          date: formatMemoDateLabel(memo.createdAt),
                                          author: memo.authorName || '운영자',
                                          body: memo.content,
                                          isMine,
                                        };

                                        return (
                                          <div key={memo.id} className="company-card__reply-popover-item">
                                            <div className="company-card__reply-popover-meta">
                                              <span>{memo.authorName || '운영자'}</span>
                                              <span>{formatMemoDateLabel(memo.createdAt)}</span>
                                            </div>
                                            <p>{memo.content}</p>
                                            {isMine ? (
                                              <div className="company-card__reply-popover-actions">
                                                <button
                                                  type="button"
                                                  onClick={() => openMemberMemoDialog(row.id, memoModel)}
                                                >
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
          titleId="member-tag-dialog-title"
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
          titleId="member-memo-dialog-title"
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

      {memberExcelDialogOpen ? (
        <div className="company-excel-register-dialog" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && closeMemberExcelDialog()}>
          <div className="company-excel-register-dialog__panel" role="dialog" aria-modal="true" aria-labelledby="member-excel-register-title">
            <div className="company-excel-register-dialog__header">
              <div>
                <div className="company-excel-register-dialog__eyebrow">엑셀로 일괄 등록</div>
                <h2 id="member-excel-register-title" className="company-excel-register-dialog__title">
                  가입 회원을 엑셀로 일괄 등록합니다.
                </h2>
              </div>
              <button type="button" className="company-excel-register-dialog__close" onClick={closeMemberExcelDialog} aria-label="엑셀 등록 다이얼로그 닫기">
                <img src="/assets/close.svg" alt="" aria-hidden="true" className="company-excel-register-dialog__close-icon" />
              </button>
            </div>

            <div className="company-excel-register-dialog__body">
              <section className="company-excel-register-dialog__guide" aria-label="업로드 안내">
                <div className="company-excel-register-dialog__guide-title">업로드 전 확인</div>
                <div className="company-excel-register-dialog__guide-list">
                  <div className="company-excel-register-dialog__guide-item">
                    <span className="company-excel-register-dialog__guide-bullet" aria-hidden="true" />
                    <span>필수 컬럼은 이름 / 전화번호 / 브랜드값입니다.</span>
                  </div>
                  <div className="company-excel-register-dialog__guide-item">
                    <span className="company-excel-register-dialog__guide-bullet" aria-hidden="true" />
                    <span>브랜드값은 SNIPERFACTORY 또는 INSIDEOUT만 허용됩니다.</span>
                  </div>
                  <div className="company-excel-register-dialog__guide-item">
                    <span className="company-excel-register-dialog__guide-bullet" aria-hidden="true" />
                    <span>기존 회원과 파일 내 중복은 등록할 수 없습니다.</span>
                  </div>
                </div>

                <div className="company-excel-register-dialog__template-card">
                  <div className="company-excel-register-dialog__template-card-top">
                    <img src="/assets/download.svg" alt="" aria-hidden="true" className="company-excel-register-dialog__template-icon" />
                    <div>
                      <div className="company-excel-register-dialog__template-title">엑셀 템플릿</div>
                      <div className="company-excel-register-dialog__template-subtitle">샘플 컬럼이 들어간 템플릿을 내려받아 사용하세요.</div>
                    </div>
                  </div>
                  <button type="button" className="company-excel-register-dialog__template-button" onClick={downloadMemberExcelTemplate}>
                    템플릿 다운로드
                  </button>
                </div>
              </section>

              <section className="company-excel-register-dialog__upload" aria-label="파일 업로드">
                <input
                  ref={memberExcelFileInputRef}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="company-excel-register-dialog__file-input"
                  onChange={handleMemberExcelFileChange}
                />
                <button
                  type="button"
                  className="company-excel-register-dialog__dropzone"
                  onClick={() => memberExcelFileInputRef.current?.click()}
                >
                  <span className="company-excel-register-dialog__dropzone-icon">
                    <img src="/assets/plus.svg" alt="" aria-hidden="true" className="company-excel-register-dialog__dropzone-icon-symbol" />
                  </span>
                  <div className="company-excel-register-dialog__dropzone-title">{memberExcelFileName || '엑셀 파일 업로드'}</div>
                  <div className="company-excel-register-dialog__dropzone-caption">파일을 선택하면 아래에서 미리보기를 확인할 수 있습니다.</div>
                </button>

                {memberExcelError ? <div className="company-excel-register-dialog__error">{memberExcelError}</div> : null}

                <div className="company-excel-register-dialog__preview">
                  <div className="company-excel-register-dialog__preview-title">
                    미리보기
                    <span className="company-excel-register-dialog__preview-count">{memberExcelUploadRows.length}명</span>
                  </div>
                  {memberExcelPreview ? (
                    <div className="company-excel-register-dialog__sheet-preview">
                      <div className="company-excel-register-dialog__sheet-meta">
                        <div className="company-excel-register-dialog__file-card-top">
                          <span className="company-excel-register-dialog__file-card-icon" aria-hidden="true">
                            <img src="/assets/download-history.svg" alt="" aria-hidden="true" className="company-excel-register-dialog__file-card-icon-symbol" />
                          </span>
                          <div className="company-excel-register-dialog__file-card-meta">
                            <div className="company-excel-register-dialog__file-card-title">{memberExcelFileName || '선택된 파일 없음'}</div>
                            <div className="company-excel-register-dialog__file-card-subtitle">등록 전 데이터 확인</div>
                          </div>
                        </div>
                        <div className="company-excel-register-dialog__sheet-count">총 {memberExcelUploadRows.length}건</div>
                      </div>

                      <div className="company-excel-register-dialog__sheet-table-wrap">
                        <table className="company-excel-register-dialog__sheet-table">
                          <thead>
                            <tr>
                              {memberExcelPreview.headers.map((header) => (
                                <th key={header}>{header}</th>
                              ))}
                              <th>중복/검증</th>
                            </tr>
                          </thead>
                          <tbody>
                            {memberExcelPreview.rows.length ? (
                              memberExcelPreview.rows.map((row, index) => (
                                <tr key={`${row.name}-${row.phone}-${index}`}>
                                  <td>{row.name || '-'}</td>
                                  <td>{row.phone || '-'}</td>
                                  <td>{row.brand || '-'}</td>
                                  <td>
                                    <span
                                      className={
                                        row.duplicateStatus === '정상'
                                          ? 'company-excel-register-dialog__status company-excel-register-dialog__status--success'
                                          : 'company-excel-register-dialog__status company-excel-register-dialog__status--warning'
                                      }
                                    >
                                      {row.duplicateStatus}
                                    </span>
                                  </td>
                                </tr>
                              ))
                            ) : (
                              <tr>
                                <td colSpan={4} className="company-excel-register-dialog__empty">
                                  파일을 첨부하면 여기에서 미리보기가 표시됩니다.
                                </td>
                              </tr>
                            )}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  ) : (
                    <div className="company-excel-register-dialog__preview-empty">파일을 첨부하면 여기에서 미리보기가 표시됩니다.</div>
                  )}
                </div>
              </section>
            </div>

            <div className="company-excel-register-dialog__actions">
              <button type="button" className="company-excel-register-dialog__secondary" onClick={closeMemberExcelDialog}>
                취소
              </button>
              <button
                type="button"
                className="company-excel-register-dialog__primary"
                onClick={handleMemberExcelSubmit}
                disabled={memberExcelSubmitting || !memberExcelUploadRows.length}
              >
                {memberExcelSubmitting ? '등록 중...' : '엑셀 등록하기'}
              </button>
            </div>
          </div>
        </div>
      ) : null}

      {memberToastMounted ? (
        <div className={`copy-toast ${memberToastVisible ? 'copy-toast--visible' : 'copy-toast--hidden'}`} role="status" aria-live="polite">
          {memberToastMessage}
        </div>
      ) : null}
    </section>
  );
}

function collectUnique(values: string[]) {
  return Array.from(new Set(values.map((value) => value.trim()).filter(Boolean))).sort((left, right) => left.localeCompare(right, 'ko'));
}

function getAgeBand(age: number | null) {
  if (age === null) return '전체';
  if (age < 20) return '10대';
  if (age < 30) return '20대';
  if (age < 40) return '30대';
  if (age < 50) return '40대';
  return '50대 이상';
}

function matchesAgeDirectRange(age: number | null, minValue: string, maxValue: string) {
  if (age === null) return false;

  const min = minValue.trim() ? Number(minValue) : null;
  const max = maxValue.trim() ? Number(maxValue) : null;

  if (min !== null && Number.isNaN(min)) return false;
  if (max !== null && Number.isNaN(max)) return false;
  if (min !== null && age < min) return false;
  if (max !== null && age > max) return false;
  return true;
}

function formatMemoDate(date: Date) {
  const year = String(date.getFullYear()).slice(-2);
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}.${month}.${day}`;
}

function formatMemoDateLabel(value: string) {
  if (!value) return '';
  if (/^\d{2}\.\d{2}\.\d{2}$/.test(value)) return value;

  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return value;

  return formatMemoDate(date);
}

function createMemberMemoRecord(nextMemo: string, currentUser: MemberManagementPageProps['currentUser'], brand: string): MemberMemoRecord {
  const now = new Date();
  return {
    id:
      typeof crypto !== 'undefined' && 'randomUUID' in crypto
        ? crypto.randomUUID()
        : `member-memo-${Date.now()}`,
    brand,
    content: nextMemo,
    authorId: currentUser?.id ?? '',
    authorOrg: currentUser?.organization ?? '',
    createdAt: now.toISOString(),
    authorName: currentUser?.name ?? '운영자',
  };
}

function makeMemberExcelKey(name: string, phone: string, brand: string) {
  return `${brand.trim().toUpperCase()}|${name.trim().toLowerCase()}|${phone.replace(/[^\d]/g, '')}`;
}

function formatExcelDateStamp(date: Date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}${month}${day}`;
}

function createImportedMemberRow(record: {
  id: string;
  name: string;
  phone: string;
  email: string | null;
  role: string;
  brand: string;
  organization: string | null;
  company_id: string | null;
  position: string | null;
  status: string;
  tag: string | null;
  memos: unknown;
  metadata: Record<string, unknown>;
}): MemberViewRow {
  const today = new Date();
  const joinedAt = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;

  return {
    id: record.id,
    name: record.name,
    email: record.email ?? '',
    ageLabel: '-',
    age: null,
    phone: record.phone,
    status: '미확인',
    signupStatus: '미가입',
    interest: '미지정',
    smsConsent: false,
    signupLabel: '엑셀 일괄 등록',
    joinedAt,
    joinedAtLabel: joinedAt.replace(/-/g, '.'),
    updatedAt: joinedAt,
    updatedAtLabel: joinedAt.replace(/-/g, '.'),
    birthDate: '',
    birthDateLabel: '-',
    major: '미지정',
    majorCategory: '그 외 전공',
    job: '미지정',
    jobCategory: '그 외 직무',
    supportPrograms: [],
    courseHistory: [],
    brand: record.brand as MemberViewRow['brand'],
    role: record.role,
    tagValue: record.tag,
    memos: [] as MemberMemoRecord[],
    applicationHistory: [],
    rawMetadata: record.metadata,
  };
}

function MemberDateRangePicker({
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
  const displayLabel = value.start || value.end ? `${formatDateDisplay(value.start || '')}${value.end ? ` ~ ${formatDateDisplay(value.end)}` : ''}` : '날짜 범위 선택';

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
      <span className="member-page__field-label">가입일</span>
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
        <div className="member-page__date-popover" role="dialog" aria-label="가입일 기간 선택">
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
              const isInRange =
                Boolean(value.start && value.end) &&
                key > value.start &&
                key < value.end;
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

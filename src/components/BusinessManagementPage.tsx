import { createPortal } from 'react-dom';
import { Fragment } from 'react';
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type ChangeEvent, type MouseEvent } from 'react';
import * as XLSX from 'xlsx';

import { DetailMemoPanel, type DetailMemoPanelItem } from './DetailMemoPanel';
import { MemberDetailPage } from './MemberDetailPage';
import { PaginationControls } from './PaginationControls';
import { TagDialog } from './TagDialog';
import { TagToggleAction } from './TagToggleAction';
import { useInfiniteScroll } from '../hooks/useInfiniteScroll';
import {
  createBusinessOption,
  createBusinessRecord,
  createProgramRecord,
  deleteBusinessOption,
  deleteBusinessRecord,
  deleteProgramRecord,
  loadBusinessManagementData,
  loadProgramsByBrand,
  persistBusinessMemos,
  updateBusinessRecord,
  updateProgramRecord,
  type BusinessManagerRecord,
  type BusinessMemoRecord,
  type BusinessOptionRecord,
  type BusinessRecord,
  type ProgramRecord,
} from '../services/businessManagement';
import { loadStoredOrganizationOptions } from '../services/adminManagement';
import {
  loadCourseApplicantManagementRows,
  persistMemberMemos,
  persistMemberMarketingConsent,
  persistMemberTagState,
  type CourseApplicantRow,
  type MemberMemoRecord,
  type MemberViewRow,
} from '../services/memberManagement';
import { getSupabaseClient, isSupabaseConfigured } from '../lib/supabase';
import { isLockedUserRoleId } from '../lib/userRoleGuards';

type BusinessManagementPageProps = {
  companyOptions: string[];
  instructorOptions: string[];
  mentorOptions: string[];
  workspace: '스팩' | '인사';
  currentUser?: {
    id: string;
    name: string;
    role?: string;
    brand: string | null;
    organization: string | null;
  } | null;
  onOpenMemberDetailTab?: (memberId: string, memberName: string) => void;
  onOpenCourseDetailTab?: (businessId: string, courseId: string, courseName: string) => void;
  onOpenBusinessManagementTab?: () => void;
  initialCourseDetailTarget?: { businessId: string; courseId: string } | null;
};

type BusinessTarget = '청소년' | '청년(구직자)' | '재직자' | '소상공인' | '기타';
type BusinessDraftErrorKey = keyof BusinessDraft | 'ministry' | 'agency' | 'team';
type BusinessCourseFeeMode = 'free' | 'paid';
type BusinessCoursePublicStatus = 'public' | 'private';
type BusinessCourseDetailTab = 'basic' | 'page' | 'applicants' | 'students';
type BusinessDetailPanelTab = 'courses' | 'faq';
type CourseFormalStageValue = '대기' | '면접' | '레벨테스트' | '최종합격' | '불합격' | '중도 포기' | '보류';
type CourseFormalStageOption = {
  value: CourseFormalStageValue;
  label: string;
};
type ExcelColumnMapping = {
  name: string;
  phone: string;
  email: string;
};
type ParsedExcelSheet = {
  headers: string[];
  rows: Array<Record<string, string>>;
};
type ExcelPreviewRow = {
  rowNumber: number;
  values: Record<string, string>;
  mapped: ExcelColumnMapping;
  duplicate: string;
};
type PendingExcelUploadConfirmation = {
  kind: 'formal' | 'student';
  title: string;
  duplicates: ExcelPreviewRow[];
  validRows: ExcelPreviewRow[];
};
type BusinessCourseDraftErrorKey =
  | 'name'
  | 'targetGroups'
  | 'jobFields'
  | 'studentCount'
  | 'goalCount'
  | 'fee'
  | 'publicStatus'
  | 'registrationPeriod'
  | 'totalPeriod'
  | 'managerIds'
  | 'preregistrationPeriod';

type BusinessFilters = {
  query: string;
  team: string[];
  ministry: string[];
  agency: string[];
  target: string[];
};

type BusinessDraft = {
  name: string;
  overview: string;
  targetGroups: BusinessTarget[];
  ministries: string[];
  agencies: string[];
  startDate: string;
  endDate: string;
  budget: string;
  teams: string[];
};

type BusinessCardCourse = {
  id: string;
  name: string;
  businessId: string;
  businessName: string;
  slug: string;
  detailLink: string;
  thumbnail: string;
  targetGroups: string[];
  jobFields: string[];
  studentCount: number | null;
  goalCount: number | null;
  goalMultiplier: number | null;
  cumulativeStudentCount: number | null;
  currentRecruitCount: number;
  todayRecruitIncrease: number;
  googleDriveLink: string;
  feeMode: BusinessCourseFeeMode;
  baseFee: number | null;
  discountRate: number | null;
  finalFee: number | null;
  homepagePublic: BusinessCoursePublicStatus;
  registrationStartDate: string;
  registrationEndDate: string;
  preregistrationEnabled: boolean;
  preregistrationStartDate: string;
  preregistrationEndDate: string;
  totalStartDate: string;
  totalEndDate: string;
  totalPeriodFlexible: boolean;
  registrationLink: string;
  preregistrationLink: string;
  managerIds: string[];
  partnerCompanies: string[];
  mentorNames: string[];
  instructorNames: string[];
  stages?: {
    interview: boolean;
    levelTest: boolean;
  } | null;
  createdAt: string;
  updatedAt: string;
  recruitmentUpdatedAt?: string | null;
  recruitmentUpdatedBy?: string | null;
  recruitmentHistory: CourseRecruitmentHistoryEntry[];
  targetGroup?: string;
  period?: string;
  status?: string;
};

type BusinessCardRow = {
  id: string;
  name: string;
  overview: string;
  ministries: string[];
  agencies: string[];
  targetGroups: string[];
  startDate: string | null;
  endDate: string | null;
  budget: number | null;
  managerIds: string[];
  teamLabel: string;
  managerLabel: string;
  courses: BusinessCardCourse[];
  memos: BusinessMemoRecord[];
  createdAt: string | null;
};

type BusinessMemoPopoverPosition = {
  left: number;
  top: number;
  maxHeight: number;
};

type BusinessMenuPosition = BusinessMemoPopoverPosition;

type BusinessCourseDraft = {
  name: string;
  targetGroups: string[];
  jobFields: string[];
  studentCount: string;
  goalCount: string;
  goalMultiplier: string;
  cumulativeStudentCount: string;
  googleDriveLink: string;
  feeMode: BusinessCourseFeeMode;
  baseFee: string;
  discountRate: string;
  finalFee: string;
  homepagePublic: BusinessCoursePublicStatus;
  registrationStartDate: string;
  registrationEndDate: string;
  preregistrationEnabled: boolean;
  preregistrationStartDate: string;
  preregistrationEndDate: string;
  totalStartDate: string;
  totalEndDate: string;
  totalPeriodFlexible: boolean;
  registrationLink: string;
  preregistrationLink: string;
  managerIds: string[];
  partnerCompanies: string[];
  mentorNames: string[];
  instructorNames: string[];
  stages: {
    interview: boolean;
    levelTest: boolean;
  };
};

type PendingBusinessOptionDelete = {
  type: 'ministry' | 'agency';
  label: string;
};

type PendingCourseDelete = {
  businessId: string;
  courseId: string;
  label: string;
};

type CourseMemoEntry = {
  id: string;
  date: string;
  author: string;
  memo: string;
  isMine: boolean;
};

type CourseMemoEditTarget = {
  courseId: string;
  memoId: string;
} | null;

type CourseRecruitmentHistoryEntry = {
  id: string;
  courseId: string;
  serviceDate: string;
  updatedAt: string;
  author: string;
  addCount: number;
  resultingCount: number;
};

type CourseRecruitmentDraft = {
  serviceDate: string;
  addCount: string;
};

type CourseStudentRow = {
  id: string;
  memberId: string | null;
  name: string;
  phone: string;
  email: string;
  signupStatus: '가입 완료' | '미가입';
};

type CourseFaqCategoryRecord = {
  id: string;
  brand: string;
  name: string;
  type: string;
  sort_order: number | null;
  faq_id: string | null;
  created_at?: string | null;
  updated_at?: string | null;
  author_name?: string | null;
  author_team?: string | null;
};

type CourseFaqItemRecord = {
  id: string;
  order: number;
  question: string;
  answer: string;
  category_id: string;
  is_hidden: boolean;
  updated_at?: string;
  author_name?: string;
  author_team?: string;
};

type CourseFaqDialogState =
  | { mode: 'add' }
  | { mode: 'edit'; itemId: string }
  | { mode: 'duplicate'; itemId: string }
  | null;

type CourseBannerRow = {
  id: string;
  title: string | null;
  type: string;
  image_url: string | null;
  mobile_image_url: string | null;
  display_start_at: string | null;
  display_end_at: string | null;
  is_hidden: boolean;
  is_always_visible: boolean;
  author_name: string | null;
  author_team: string | null;
  updated_at: string | null;
  linked_program_id: string | null;
  brand: string;
};

type CourseBannerContentDraft = {
  topText: string;
  topTextColor: string;
  topTextAlign: 'left' | 'center' | 'right';
  titleText: string;
  titleTextColor: string;
  titleTextAlign: 'left' | 'center' | 'right';
  bottomText: string;
  bottomTextColor: string;
  bottomTextAlign: 'left' | 'center' | 'right';
  buttonEnabled: boolean;
  buttonText: string;
  buttonBgColor: string;
  buttonTextColor: string;
  bgColor: string;
};

type CourseBannerRegisterDraft = {
  title: string;
  type: string;
  isHidden: boolean;
  isAlwaysVisible: boolean;
  displayStartDate: string;
  displayStartTime: string;
  displayEndDate: string;
  displayEndTime: string;
  pcEnabled: boolean;
  moEnabled: boolean;
  link: string;
  pcImage: string;
  moImage: string;
  imageOnly: boolean;
  pcContent: CourseBannerContentDraft;
  moContent: CourseBannerContentDraft;
  activeContentTab: 'pc' | 'mo';
};

type CourseBasicDraft = {
  name: string;
  targetGroups: string[];
  jobFields: string[];
  studentCount: string;
  goalCount: string;
  cumulativeStudentCount: string;
  managerIds: string[];
  googleDriveLink: string;
  homepagePublic: BusinessCoursePublicStatus;
  feeMode: BusinessCourseFeeMode;
  baseFee: string;
  discountRate: string;
  finalFee: string;
  registrationStartDate: string;
  registrationEndDate: string;
  registrationLink: string;
  preregistrationEnabled: boolean;
  preregistrationStartDate: string;
  preregistrationEndDate: string;
  preregistrationLink: string;
  totalPeriodFlexible: boolean;
  totalStartDate: string;
  totalEndDate: string;
  detailLink: string;
  slug: string;
  thumbnail: string;
  partnerCompanies: string[];
  mentorNames: string[];
  instructorNames: string[];
};

type CoursePageDraft = {
  detailLink: string;
  slug: string;
  thumbnail: string;
};

const BUSINESS_TARGET_OPTIONS: BusinessTarget[] = ['청소년', '청년(구직자)', '재직자', '소상공인', '기타'];
const COURSE_JOB_FIELD_OPTIONS = ['기획', '마케팅', '디자인', '개발', '데이터', 'AI', '운영', '행정', '브랜딩', '교육', '영업', '창업'];
const BUSINESS_COURSE_STORAGE_KEY = 'crm-business-courses-v1';
const MEMO_POPOVER_EDGE_PADDING = 16;
const MEMO_POPOVER_GAP = 8;
const MEMO_POPOVER_WIDTH = 280;
const MEMO_POPOVER_HEIGHT = 260;
const FILTER_MENU_EDGE_PADDING = 16;
const FILTER_MENU_GAP = 6;
const FILTER_MENU_WIDTH = 280;
const DATE_PICKER_EDGE_PADDING = 16;
const DATE_PICKER_GAP = 6;
const DATE_PICKER_WIDTH = 288;

function getWorkspaceBrand(workspace: BusinessManagementPageProps['workspace']) {
  return workspace === '인사' ? 'INSIDEOUT' : 'SNIPERFACTORY';
}

function getWorkspaceBrandLabel(workspace: BusinessManagementPageProps['workspace']) {
  return workspace === '인사' ? '인사이드아웃' : '스나이퍼팩토리';
}

function formatCourseDurationSummary(startDate: string, endDate: string) {
  const start = parseDateValue(startDate);
  const end = parseDateValue(endDate);
  if (!start || !end) return '';
  if (start.getTime() > end.getTime()) return '';

  const totalDays = Math.max(1, Math.floor((end.getTime() - start.getTime()) / 86_400_000) + 1);
  const months = Math.floor(totalDays / 30);
  const weeks = Math.floor((totalDays % 30) / 7);
  const days = totalDays % 7;
  const parts = [months ? `${months}개월` : '', weeks ? `${weeks}주` : '', days ? `${days}일` : ''].filter(Boolean);

  return `총 ${totalDays}일(${parts.length ? parts.join(' ') : '0일'})`;
}

function buildBusinessFaqItems(business: BusinessCardRow) {
  return [
    {
      q: '사업 개요는 어디에서 확인하나요?',
      a: `${business.name}의 핵심 개요와 기간은 상단 사업 정보에서 바로 확인할 수 있습니다.`,
    },
    {
      q: '등록된 교육과정은 어떻게 관리하나요?',
      a: '교육과정 탭에서 과정 선택 후 더보기 메뉴로 수정 또는 삭제가 가능합니다.',
    },
    {
      q: '교육과정 등록은 어디에서 하나요?',
      a: '우측 상단의 교육과정 등록 버튼을 눌러 현재 사업에 새 과정을 추가할 수 있습니다.',
    },
  ];
}

function parseRecruitmentHistory(value: unknown): CourseRecruitmentHistoryEntry[] {
  if (!Array.isArray(value)) return [];

  return value
    .map((item) => {
      if (!item || typeof item !== 'object') return null;

      const record = item as Record<string, unknown>;
      const serviceDate = typeof record.serviceDate === 'string' ? record.serviceDate : typeof record.date === 'string' ? record.date : '';
      const updatedAt = typeof record.updatedAt === 'string' ? record.updatedAt : typeof record.updated_at === 'string' ? record.updated_at : '';
      const author = typeof record.author === 'string' ? record.author : typeof record.updatedBy === 'string' ? record.updatedBy : '운영자';
      const addCount = parseIntegerOrNull(record.addCount ?? record.add_count) ?? 0;
      const resultingCount = parseIntegerOrNull(record.resultingCount ?? record.resulting_count) ?? 0;

      return {
        id: typeof record.id === 'string' && record.id.trim() ? record.id : `course-recruitment-${Date.now()}`,
        courseId: typeof record.courseId === 'string' ? record.courseId : '',
        serviceDate,
        updatedAt,
        author,
        addCount,
        resultingCount,
      } satisfies CourseRecruitmentHistoryEntry;
    })
    .filter((item): item is CourseRecruitmentHistoryEntry => Boolean(item))
    .sort((left, right) => {
      const leftTime = new Date(left.updatedAt).getTime();
      const rightTime = new Date(right.updatedAt).getTime();
      return rightTime - leftTime;
    });
}

function getCourseRecruitmentStats(course: Pick<BusinessCardCourse, 'currentRecruitCount' | 'goalCount' | 'registrationEndDate'>) {
  const currentRecruitCount = Math.max(0, Number(course.currentRecruitCount ?? 0));
  const goalCount = Math.max(0, Number(course.goalCount ?? 0));
  const recruitRate = goalCount > 0 ? Math.min(100, (currentRecruitCount / goalCount) * 100) : 0;

  const endDate = parseDateValue(course.registrationEndDate);
  const today = new Date();
  const todayDate = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  const remainingDays = endDate
    ? Math.ceil((new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate()).getTime() - todayDate.getTime()) / 86_400_000)
    : null;
  const deadlineLabel = endDate ? (remainingDays === null ? '' : remainingDays > 0 ? `D-${remainingDays}` : remainingDays === 0 ? 'D-DAY' : `D+${Math.abs(remainingDays)}`) : '미정';

  return {
    currentRecruitCount,
    goalCount,
    recruitRate,
    remainingDays,
    deadlineLabel,
  };
}

function getCourseDdayLabel(endDate: string | null | undefined) {
  const parsedEndDate = parseDateValue(endDate ?? '');
  if (!parsedEndDate) return '';

  const today = new Date();
  const todayDate = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  const normalizedEndDate = new Date(parsedEndDate.getFullYear(), parsedEndDate.getMonth(), parsedEndDate.getDate());
  const remainingDays = Math.ceil((normalizedEndDate.getTime() - todayDate.getTime()) / 86_400_000);

  if (remainingDays > 0) return `D-${remainingDays}`;
  if (remainingDays === 0) return 'D-DAY';
  return `D+${Math.abs(remainingDays)}`;
}

function getCourseStatusDdayBadge(course: Pick<BusinessCardCourse, 'registrationEndDate' | 'totalEndDate' | 'registrationStartDate' | 'totalStartDate' | 'totalPeriodFlexible'>) {
  const statusLabel = getCourseRecruitmentStatusLabel(course);
  if (statusLabel === '모집중') {
    return getCourseDdayLabel(course.registrationEndDate);
  }
  if (statusLabel === '교육진행중') {
    return getCourseDdayLabel(course.totalEndDate);
  }
  return '';
}

function getCourseRecruitmentStatusLabel(course: Pick<BusinessCardCourse, 'registrationStartDate' | 'registrationEndDate' | 'totalStartDate' | 'totalEndDate' | 'totalPeriodFlexible'>) {
  if (course.totalPeriodFlexible) {
    return '모집중';
  }

  const today = new Date();
  const todayDate = new Date(today.getFullYear(), today.getMonth(), today.getDate());
  const registrationStart = parseDateValue(course.registrationStartDate);
  const registrationEnd = parseDateValue(course.registrationEndDate);
  const totalStart = parseDateValue(course.totalStartDate);
  const totalEnd = parseDateValue(course.totalEndDate);

  if (totalEnd && todayDate.getTime() > totalEnd.getTime()) return '교육 종료';
  if (totalStart && totalEnd && todayDate.getTime() >= totalStart.getTime() && todayDate.getTime() <= totalEnd.getTime()) return '교육진행중';
  if (registrationEnd && todayDate.getTime() > registrationEnd.getTime()) return '모집 종료';
  if (registrationStart && registrationEnd && todayDate.getTime() >= registrationStart.getTime() && todayDate.getTime() <= registrationEnd.getTime()) return '모집중';
  if (registrationStart && todayDate.getTime() < registrationStart.getTime()) return '모집 예정';
  return '모집 예정';
}

const DEFAULT_COURSE_STAGES = {
  interview: false,
  levelTest: false,
};

function normalizeCourseStages(value: unknown) {
  if (!value || typeof value !== 'object') {
    return { ...DEFAULT_COURSE_STAGES };
  }

  const record = value as Record<string, unknown>;
  return {
    interview: Boolean(record.interview),
    levelTest: Boolean(record.levelTest),
  };
}

function normalizeFormalApplicantStage(value: string | null | undefined): CourseFormalStageValue {
  const normalized = String(value ?? '').trim();
  if (!normalized || normalized.includes('대기') || normalized.includes('서류심사')) return '대기';
  if (normalized.includes('면접')) return '면접';
  if (normalized.includes('레벨')) return '레벨테스트';
  if (normalized.includes('최종')) return '최종합격';
  if (normalized.includes('불합격')) return '불합격';
  if (normalized.includes('중도')) return '중도 포기';
  if (normalized.includes('보류')) return '보류';
  return '대기';
}

function getFormalApplicantStageLabel(stage: CourseFormalStageValue) {
  switch (stage) {
    case '대기':
      return '대기(서류심사)';
    case '레벨테스트':
      return '레벨테스트';
    case '중도 포기':
      return '중도 포기';
    default:
      return stage;
  }
}

function normalizeExcelHeaderKey(value: string) {
  return value.trim().toLowerCase().replace(/[\s\-_()/]/g, '');
}

function createUniqueExcelHeaders(rawHeaders: unknown[]) {
  const seen = new Map<string, number>();

  return rawHeaders.map((header, index) => {
    const normalized = String(header ?? '').trim();
    const baseLabel = normalized || `컬럼 ${index + 1}`;
    const currentCount = seen.get(baseLabel) ?? 0;
    seen.set(baseLabel, currentCount + 1);
    return currentCount === 0 ? baseLabel : `${baseLabel} (${currentCount + 1})`;
  });
}

function detectExcelHeader(headers: string[], candidates: string[]) {
  return headers.find((header) => {
    const normalizedHeader = normalizeExcelHeaderKey(header);
    return candidates.some((candidate) => normalizedHeader.includes(normalizeExcelHeaderKey(candidate)));
  });
}

function createDefaultExcelColumnMap(headers: string[]): ExcelColumnMapping {
  return {
    name: detectExcelHeader(headers, ['이름', '성명', 'name']) ?? headers[0] ?? '',
    phone: detectExcelHeader(headers, ['전화번호', '휴대폰', '연락처', 'phone', 'mobile']) ?? headers[1] ?? headers[0] ?? '',
    email: detectExcelHeader(headers, ['이메일', 'email', 'mail']) ?? '__none__',
  };
}

function parseExcelSheet(workbookSheet: XLSX.WorkSheet): ParsedExcelSheet {
  const rawRows = XLSX.utils.sheet_to_json<unknown[]>(workbookSheet, { header: 1, defval: '' });
  if (!rawRows.length) {
    throw new Error('엑셀에 업로드할 데이터가 없습니다.');
  }

  const headers = createUniqueExcelHeaders(rawRows[0] ?? []);
  const rows = rawRows
    .slice(1)
    .map((rowValues, rowIndex) => {
      const values = headers.reduce<Record<string, string>>((acc, header, columnIndex) => {
        acc[header] = String(rowValues?.[columnIndex] ?? '').trim();
        return acc;
      }, {});

      const hasAnyValue = Object.values(values).some((value) => value.trim());
      return hasAnyValue ? values : null;
    })
    .filter((row): row is Record<string, string> => Boolean(row));

  if (!rows.length) {
    throw new Error('엑셀에 업로드할 데이터가 없습니다.');
  }

  return { headers, rows };
}

function parseExcelSheetWithHeaderRow(workbookSheet: XLSX.WorkSheet): ParsedExcelSheet {
  const rawRows = XLSX.utils.sheet_to_json<unknown[]>(workbookSheet, { header: 1, defval: '' });
  if (!rawRows.length) {
    throw new Error('엑셀에 업로드할 데이터가 없습니다.');
  }

  const headerRow = rawRows[0] ?? [];
  const headers = createUniqueExcelHeaders(headerRow);
  if (!headers.some((header) => header.trim())) {
    throw new Error('엑셀 1행에서 컬럼명을 인식하지 못했습니다.');
  }

  const rows = rawRows
    .slice(1)
    .map((rowValues, rowIndex) => {
      const values = headers.reduce<Record<string, string>>((acc, header, columnIndex) => {
        acc[header] = String(rowValues?.[columnIndex] ?? '').trim();
        return acc;
      }, {});

      const hasAnyValue = Object.values(values).some((value) => value.trim());
      return hasAnyValue ? values : null;
    })
    .filter((row): row is Record<string, string> => Boolean(row));

  if (!rows.length) {
    throw new Error('엑셀에 업로드할 데이터가 없습니다.');
  }

  return { headers, rows };
}

function resolveExcelCellValue(row: Record<string, string>, headerName: string) {
  const normalizedHeader = headerName.trim();
  if (!normalizedHeader) return '';
  return String(row[normalizedHeader] ?? '').trim();
}

function buildExcelFormDataItems(row: Record<string, string>, mapped: ExcelColumnMapping) {
  const mappedHeaders = new Set([mapped.name, mapped.phone, mapped.email].filter((value) => value && value !== '__none__'));

  return Object.entries(row)
    .filter(([header, answer]) => !mappedHeaders.has(header) && String(answer ?? '').trim())
    .map(([header, answer], index) => ({
      answer: String(answer ?? '').trim(),
      question: header,
      answerKey: `excel_${index + 1}_${normalizeExcelHeaderKey(header)}`,
    }));
}

function isExcelUploadDuplicateReason(reason: string) {
  return reason !== '' && reason !== '필수값 누락';
}

function mapProgramRecordToCourse(record: ProgramRecord, businessName: string): BusinessCardCourse | null {
  const title = String(record.title ?? '').trim();
  if (!title) return null;

  const targetGroups = normalizeStringArray(record.target);
  const jobFields = String(record.job ?? '')
    .split(',')
    .map((value) => value.trim())
    .filter(Boolean);
  const studentCount = record.trainee_count ?? null;
  const goalCount = record.trainee_target ?? null;
  const goalMultiplier = studentCount && goalCount ? Number((goalCount / studentCount).toFixed(1)) : null;
  const cumulativeStudentCount = record.cumulative_students ? parseIntegerOrNull(record.cumulative_students) : null;
  const recruitmentHistory = parseRecruitmentHistory(record.recruitment_history);
  const stages = normalizeCourseStages(record.stages);
  const currentRecruitCount = recruitmentHistory[0]?.resultingCount ?? record.current_recruit_count ?? studentCount ?? 0;
  const todayRecruitIncrease = recruitmentHistory[0]?.addCount ?? 0;

  return {
    id: record.id,
    businessId: record.business_id ?? '',
    businessName,
    name: title,
    slug: record.slug ?? createProgramSlug(title),
    detailLink: record.detail_link ?? '',
    thumbnail: record.thumbnail ?? '',
    targetGroups,
    jobFields,
    studentCount,
    goalCount,
    goalMultiplier,
    cumulativeStudentCount,
    currentRecruitCount,
    todayRecruitIncrease,
    googleDriveLink: record.drive_link ?? '',
    feeMode: record.price !== null && record.price !== 0 ? 'paid' : 'free',
    baseFee: record.original_price ?? null,
    discountRate: record.discount_rate ?? null,
    finalFee: record.price ?? null,
    homepagePublic: record.is_hidden ? 'private' : 'public',
    registrationStartDate: normalizeProgramDate(record.recruit_start_date),
    registrationEndDate: normalizeProgramDate(record.recruit_end_date),
    preregistrationEnabled: Boolean(record.pre_recruit_start_date || record.pre_recruit_end_date || record.pre_apply_link),
    preregistrationStartDate: normalizeProgramDate(record.pre_recruit_start_date),
    preregistrationEndDate: normalizeProgramDate(record.pre_recruit_end_date),
    totalStartDate: normalizeProgramDate(record.start_date),
    totalEndDate: normalizeProgramDate(record.end_date),
    totalPeriodFlexible: !record.start_date || !record.end_date,
    registrationLink: record.apply_link ?? '',
    preregistrationLink: record.pre_apply_link ?? '',
    managerIds: normalizeStringArray(record.manager_ids),
    partnerCompanies: normalizeStringArray(record.company_ids),
    mentorNames: [],
    instructorNames: [],
    stages,
    createdAt: record.created_at ?? new Date().toISOString(),
    updatedAt: record.updated_at ?? new Date().toISOString(),
    recruitmentUpdatedAt: record.updated_at ?? new Date().toISOString(),
    recruitmentUpdatedBy: '운영자',
    recruitmentHistory,
    targetGroup: targetGroups[0] ?? '',
    period: !record.start_date || !record.end_date ? '미정/상시' : formatCoursePeriod(normalizeProgramDate(record.start_date), normalizeProgramDate(record.end_date)),
    status: getCourseStatusLabel(normalizeProgramDate(record.recruit_start_date), normalizeProgramDate(record.recruit_end_date)),
  };
}

function normalizeProgramDate(value: string | null) {
  if (!value) return '';
  const parsed = new Date(value);
  if (Number.isNaN(parsed.getTime())) {
    return value.slice(0, 10);
  }

  const year = parsed.getFullYear();
  const month = String(parsed.getMonth() + 1).padStart(2, '0');
  const day = String(parsed.getDate()).padStart(2, '0');
  const hours = String(parsed.getHours()).padStart(2, '0');
  const minutes = String(parsed.getMinutes()).padStart(2, '0');

  if (hours === '00' && minutes === '00') {
    return `${year}-${month}-${day}`;
  }

  return `${year}-${month}-${day}T${hours}:${minutes}`;
}

function groupProgramRecordsByBusinessId(records: ProgramRecord[], businessNameById: Map<string, string>) {
  return records.reduce<Record<string, BusinessCardCourse[]>>((accumulator, record) => {
    if (!record.business_id) return accumulator;
    const course = mapProgramRecordToCourse(record, businessNameById.get(record.business_id) ?? '');
    if (!course) return accumulator;

    accumulator[record.business_id] = [...(accumulator[record.business_id] ?? []), course];
    return accumulator;
  }, {});
}

const defaultFilters: BusinessFilters = {
  query: '',
  team: [],
  ministry: [],
  agency: [],
  target: [],
};

const emptyDraft: BusinessDraft = {
  name: '',
  overview: '',
  targetGroups: [],
  ministries: [],
  agencies: [],
  startDate: '',
  endDate: '',
  budget: '',
  teams: [],
};

const emptyCourseDraft: BusinessCourseDraft = {
  name: '',
  targetGroups: [],
  jobFields: [],
  studentCount: '',
  goalCount: '',
  goalMultiplier: '',
  cumulativeStudentCount: '',
  googleDriveLink: '',
  feeMode: 'free',
  baseFee: '',
  discountRate: '',
  finalFee: '',
  homepagePublic: 'private',
  registrationStartDate: '',
  registrationEndDate: '',
  preregistrationEnabled: false,
  preregistrationStartDate: '',
  preregistrationEndDate: '',
  totalStartDate: '',
  totalEndDate: '',
  totalPeriodFlexible: false,
  registrationLink: '',
  preregistrationLink: '',
  managerIds: [],
  partnerCompanies: [],
  mentorNames: [],
  instructorNames: [],
  stages: { ...DEFAULT_COURSE_STAGES },
};

const emptyCourseRecruitmentDraft: CourseRecruitmentDraft = {
  serviceDate: '',
  addCount: '1',
};

const emptyCourseBasicDraft: CourseBasicDraft = {
  name: '',
  targetGroups: [],
  jobFields: [],
  studentCount: '',
  goalCount: '',
  cumulativeStudentCount: '',
  managerIds: [],
  googleDriveLink: '',
  homepagePublic: 'private',
  feeMode: 'free',
  baseFee: '',
  discountRate: '',
  finalFee: '',
  registrationStartDate: '',
  registrationEndDate: '',
  registrationLink: '',
  preregistrationEnabled: false,
  preregistrationStartDate: '',
  preregistrationEndDate: '',
  preregistrationLink: '',
  totalPeriodFlexible: false,
  totalStartDate: '',
  totalEndDate: '',
  detailLink: '',
  slug: '',
  thumbnail: '',
  partnerCompanies: [],
  mentorNames: [],
  instructorNames: [],
};

const emptyCoursePageDraft: CoursePageDraft = {
  detailLink: '',
  slug: '',
  thumbnail: '',
};

const COURSE_BANNER_TYPE_LABELS: Record<string, string> = {
  main_inline: '메인페이지 중간 배너',
  band_top: '상단 띠배너',
  hrd: '중소기업 인재키움 상단 배너',
  main_top: '메인페이지 상단 배너',
  main_bottom: '메인페이지 하단 배너',
  login: '로그인 화면 홍보 배너',
};

const COURSE_BANNER_TYPE_OPTIONS = Object.entries(COURSE_BANNER_TYPE_LABELS).map(([value, label]) => ({ value, label }));

const createDefaultCourseBannerContentDraft = (): CourseBannerContentDraft => ({
  topText: '',
  topTextColor: '#ffffff',
  topTextAlign: 'left',
  titleText: '',
  titleTextColor: '#111827',
  titleTextAlign: 'left',
  bottomText: '',
  bottomTextColor: '#ffffff',
  bottomTextAlign: 'left',
  buttonEnabled: false,
  buttonText: '',
  buttonBgColor: '#ffffff',
  buttonTextColor: '#2563eb',
  bgColor: '#ffffff',
});

const createDefaultCourseBannerRegisterDraft = (): CourseBannerRegisterDraft => ({
  title: '',
  type: 'main_top',
  isHidden: false,
  isAlwaysVisible: false,
  displayStartDate: '',
  displayStartTime: '00:00',
  displayEndDate: '',
  displayEndTime: '23:59',
  pcEnabled: true,
  moEnabled: true,
  link: '',
  pcImage: '',
  moImage: '',
  imageOnly: false,
  pcContent: createDefaultCourseBannerContentDraft(),
  moContent: createDefaultCourseBannerContentDraft(),
  activeContentTab: 'pc',
});

export function BusinessManagementPage({
  companyOptions,
  instructorOptions,
  mentorOptions,
  workspace,
  currentUser,
  onOpenMemberDetailTab,
  onOpenCourseDetailTab,
  onOpenBusinessManagementTab,
  initialCourseDetailTarget = null,
}: BusinessManagementPageProps) {
  const currentYear = new Date().getFullYear();
  const isMaster = currentUser?.role === 'MASTER';
  const currentBrandValue = getWorkspaceBrand(workspace);
  const currentBrandLabel = getWorkspaceBrandLabel(workspace);
  const isInsideOutBrand = currentBrandValue === 'INSIDEOUT';
  const memoHideTimerRef = useRef<number | null>(null);
  const menuWrapRefs = useRef<Record<string, HTMLDivElement | null>>({});
  const memoActionRefs = useRef<Record<string, HTMLDivElement | null>>({});
  const courseMenuWrapRefs = useRef<Record<string, HTMLDivElement | null>>({});
  const previousCourseDetailIdRef = useRef<string | null>(null);

  const [selectedYear, setSelectedYear] = useState(currentYear);
  const [businessPageViewMode, setBusinessPageViewMode] = useState<'business' | 'course'>('business');
  const [filters, setFilters] = useState<BusinessFilters>(defaultFilters);
  const [businesses, setBusinesses] = useState<BusinessRecord[]>([]);
  const [businessOptions, setBusinessOptions] = useState<BusinessOptionRecord[]>([]);
  const [managerRecords, setManagerRecords] = useState<BusinessManagerRecord[]>([]);
  const [coursesByBusinessId, setCoursesByBusinessId] = useState<Record<string, BusinessCardCourse[]>>(() => loadStoredCourses());
  const [courseBanners, setCourseBanners] = useState<CourseBannerRow[]>([]);
  const [selectedBusinessId, setSelectedBusinessId] = useState<string | null>(null);
  const [isLoading, setIsLoading] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [loadWarning, setLoadWarning] = useState<string | null>(null);
  const [isDialogOpen, setIsDialogOpen] = useState(false);
  const [dialogMode, setDialogMode] = useState<'create' | 'edit'>('create');
  const [editingBusinessId, setEditingBusinessId] = useState<string | null>(null);
  const [draft, setDraft] = useState<BusinessDraft>(emptyDraft);
  const [draftErrors, setDraftErrors] = useState<Partial<Record<BusinessDraftErrorKey, string>>>({});
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [isOptionEditorOpen, setIsOptionEditorOpen] = useState(false);
  const [isOptionEditorSubmitting, setIsOptionEditorSubmitting] = useState(false);
  const [optionEditorError, setOptionEditorError] = useState<string | null>(null);
  const [pendingOptionDelete, setPendingOptionDelete] = useState<PendingBusinessOptionDelete | null>(null);
  const [isCourseDialogOpen, setIsCourseDialogOpen] = useState(false);
  const [courseDialogBusinessId, setCourseDialogBusinessId] = useState<string | null>(null);
  const [courseDialogMode, setCourseDialogMode] = useState<'create' | 'edit'>('create');
  const [courseDialogEditingCourseId, setCourseDialogEditingCourseId] = useState<string | null>(null);
  const [courseDraft, setCourseDraft] = useState<BusinessCourseDraft>(emptyCourseDraft);
  const [courseDraftErrors, setCourseDraftErrors] = useState<Partial<Record<BusinessCourseDraftErrorKey, string>>>({});
  const [isCourseSubmitting, setIsCourseSubmitting] = useState(false);
  const [openCourseMenuKey, setOpenCourseMenuKey] = useState<string | null>(null);
  const [courseDetailTarget, setCourseDetailTarget] = useState<{ businessId: string; courseId: string } | null>(null);
  const [courseDetailTab, setCourseDetailTab] = useState<BusinessCourseDetailTab>('basic');
  const [courseMemosByCourseId, setCourseMemosByCourseId] = useState<Record<string, CourseMemoEntry[]>>({});
  const [courseMemoDraftByCourseId, setCourseMemoDraftByCourseId] = useState<Record<string, string>>({});
  const [activeCourseMemoEditTarget, setActiveCourseMemoEditTarget] = useState<CourseMemoEditTarget>(null);
  const [isCourseMemoPanelCollapsed, setIsCourseMemoPanelCollapsed] = useState(false);
  const [isCourseRecruitmentHistoryVisible, setIsCourseRecruitmentHistoryVisible] = useState(false);
  const [isCourseRecruitmentDialogOpen, setIsCourseRecruitmentDialogOpen] = useState(false);
  const [courseRecruitmentError, setCourseRecruitmentError] = useState<string | null>(null);
  const [courseRecruitmentHistoryByCourseId, setCourseRecruitmentHistoryByCourseId] = useState<Record<string, CourseRecruitmentHistoryEntry[]>>({});
  const [courseRecruitmentAddDraft, setCourseRecruitmentAddDraft] = useState<CourseRecruitmentDraft>(emptyCourseRecruitmentDraft);
  const [courseRecruitmentAddError, setCourseRecruitmentAddError] = useState<string | null>(null);
  const [isCourseBasicEditing, setIsCourseBasicEditing] = useState(false);
  const [courseBasicDraft, setCourseBasicDraft] = useState<CourseBasicDraft>(emptyCourseBasicDraft);
  const [courseBasicError, setCourseBasicError] = useState<string | null>(null);
  const [isCoursePageEditing, setIsCoursePageEditing] = useState(false);
  const [coursePageDraft, setCoursePageDraft] = useState<CoursePageDraft>(emptyCoursePageDraft);
  const [coursePageError, setCoursePageError] = useState<string | null>(null);
  const [isCourseBannerDialogOpen, setIsCourseBannerDialogOpen] = useState(false);
  const [courseBannerDraft, setCourseBannerDraft] = useState<CourseBannerRegisterDraft>(createDefaultCourseBannerRegisterDraft());
  const [courseBannerError, setCourseBannerError] = useState<string | null>(null);
  const [isSavingCourseBanner, setIsSavingCourseBanner] = useState(false);
  const [courseFaqId, setCourseFaqId] = useState<string | null>(null);
  const [courseFaqRows, setCourseFaqRows] = useState<CourseFaqItemRecord[]>([]);
  const [courseFaqCategories, setCourseFaqCategories] = useState<CourseFaqCategoryRecord[]>([]);
  const [courseFaqDialogState, setCourseFaqDialogState] = useState<CourseFaqDialogState>(null);
  const [courseFaqCategoryDialogOpen, setCourseFaqCategoryDialogOpen] = useState(false);
  const [courseFaqQuestionDraft, setCourseFaqQuestionDraft] = useState('');
  const [courseFaqAnswerDraft, setCourseFaqAnswerDraft] = useState('');
  const [courseFaqCategoryDraftId, setCourseFaqCategoryDraftId] = useState('');
  const [courseFaqIsHiddenDraft, setCourseFaqIsHiddenDraft] = useState(false);
  const [courseFaqCategoryNameDraft, setCourseFaqCategoryNameDraft] = useState('');
  const [courseFaqError, setCourseFaqError] = useState<string | null>(null);
  const [courseFaqCategoryError, setCourseFaqCategoryError] = useState<string | null>(null);
  const [courseFaqMoreMenuId, setCourseFaqMoreMenuId] = useState<string | null>(null);
  const [pendingCourseFaqCategoryDelete, setPendingCourseFaqCategoryDelete] = useState<CourseFaqCategoryRecord | null>(null);
  const [courseFaqCategoryDraggingId, setCourseFaqCategoryDraggingId] = useState<string | null>(null);
  const [businessFaqId, setBusinessFaqId] = useState<string | null>(null);
  const [businessFaqRows, setBusinessFaqRows] = useState<CourseFaqItemRecord[]>([]);
  const [businessFaqCategories, setBusinessFaqCategories] = useState<CourseFaqCategoryRecord[]>([]);
  const [businessFaqDialogState, setBusinessFaqDialogState] = useState<CourseFaqDialogState>(null);
  const [businessFaqCategoryDialogOpen, setBusinessFaqCategoryDialogOpen] = useState(false);
  const [businessFaqQuestionDraft, setBusinessFaqQuestionDraft] = useState('');
  const [businessFaqAnswerDraft, setBusinessFaqAnswerDraft] = useState('');
  const [businessFaqCategoryDraftId, setBusinessFaqCategoryDraftId] = useState('');
  const [businessFaqIsHiddenDraft, setBusinessFaqIsHiddenDraft] = useState(false);
  const [businessFaqCategoryNameDraft, setBusinessFaqCategoryNameDraft] = useState('');
  const [businessFaqError, setBusinessFaqError] = useState<string | null>(null);
  const [businessFaqCategoryError, setBusinessFaqCategoryError] = useState<string | null>(null);
  const [businessFaqMoreMenuId, setBusinessFaqMoreMenuId] = useState<string | null>(null);
  const [businessFaqMoreMenuPosition, setBusinessFaqMoreMenuPosition] = useState<{ left: number; top: number; maxHeight: number } | null>(null);
  const [pendingBusinessFaqCategoryDelete, setPendingBusinessFaqCategoryDelete] = useState<CourseFaqCategoryRecord | null>(null);
  const [businessFaqCategoryDraggingId, setBusinessFaqCategoryDraggingId] = useState<string | null>(null);
  const [businessFaqCategoryFilterId, setBusinessFaqCategoryFilterId] = useState<string>('전체');
  const [businessFaqExpandedId, setBusinessFaqExpandedId] = useState<string | null>(null);
  const [courseApplicantChip, setCourseApplicantChip] = useState<'pre' | 'formal'>('pre');
  const [courseFormalApplicantStageChip, setCourseFormalApplicantStageChip] = useState<CourseFormalStageValue>('대기');
  const [courseApplicantRows, setCourseApplicantRows] = useState<CourseApplicantRow[]>([]);
  const [courseApplicantLinkedMembers, setCourseApplicantLinkedMembers] = useState<MemberViewRow[]>([]);
  const [selectedCourseMemberId, setSelectedCourseMemberId] = useState<string | null>(null);
  const [courseApplicantLoadWarning, setCourseApplicantLoadWarning] = useState<string | null>(null);
  const [courseApplicantLoading, setCourseApplicantLoading] = useState(false);
  const [courseApplicantSelectedIds, setCourseApplicantSelectedIds] = useState<string[]>([]);
  const [courseStudentSelectedIds, setCourseStudentSelectedIds] = useState<string[]>([]);
  const [courseStagesDialogOpen, setCourseStagesDialogOpen] = useState(false);
  const [courseStagesDraft, setCourseStagesDraft] = useState<{ interview: boolean; levelTest: boolean }>({ ...DEFAULT_COURSE_STAGES });
  const [courseApplicantTagDialogMemberId, setCourseApplicantTagDialogMemberId] = useState<string | null>(null);
  const [courseApplicantTagDialogMode, setCourseApplicantTagDialogMode] = useState<'add' | 'remove' | null>(null);
  const [courseApplicantTagMemoDraft, setCourseApplicantTagMemoDraft] = useState('');
  const [courseApplicantActiveMemoMemberId, setCourseApplicantActiveMemoMemberId] = useState<string | null>(null);
  const [courseApplicantMemoDialogMemberId, setCourseApplicantMemoDialogMemberId] = useState<string | null>(null);
  const [courseApplicantMemoDraft, setCourseApplicantMemoDraft] = useState('');
  const [courseApplicantMemoEditTargetId, setCourseApplicantMemoEditTargetId] = useState<string | null>(null);
  const [courseApplicantMemoPopoverPosition, setCourseApplicantMemoPopoverPosition] = useState<BusinessMemoPopoverPosition | null>(null);
  const courseApplicantMemoActionRefs = useRef<Record<string, HTMLDivElement | null>>({});
  const courseApplicantMemoHideTimerRef = useRef<number | null>(null);
  const [formalApplicantUploadDialogOpen, setFormalApplicantUploadDialogOpen] = useState(false);
  const [formalApplicantExcelFileName, setFormalApplicantExcelFileName] = useState('');
  const [formalApplicantExcelSheet, setFormalApplicantExcelSheet] = useState<ParsedExcelSheet | null>(null);
  const [formalApplicantExcelColumnMap, setFormalApplicantExcelColumnMap] = useState<ExcelColumnMapping>({ name: '', phone: '', email: '__none__' });
  const [formalApplicantExcelError, setFormalApplicantExcelError] = useState<string | null>(null);
  const [formalApplicantExcelSubmitting, setFormalApplicantExcelSubmitting] = useState(false);
  const formalApplicantExcelInputRef = useRef<HTMLInputElement | null>(null);
  const [studentUploadDialogOpen, setStudentUploadDialogOpen] = useState(false);
  const [studentExcelFileName, setStudentExcelFileName] = useState('');
  const [studentExcelSheet, setStudentExcelSheet] = useState<ParsedExcelSheet | null>(null);
  const [studentExcelColumnMap, setStudentExcelColumnMap] = useState<ExcelColumnMapping>({ name: '', phone: '', email: '__none__' });
  const [studentExcelError, setStudentExcelError] = useState<string | null>(null);
  const [studentExcelSubmitting, setStudentExcelSubmitting] = useState(false);
  const studentExcelInputRef = useRef<HTMLInputElement | null>(null);
  const [pendingExcelUploadConfirmation, setPendingExcelUploadConfirmation] = useState<PendingExcelUploadConfirmation | null>(null);
  const applicantUserLookupCacheRef = useRef<
    Partial<Record<string, { byContact: Map<string, string>; byEmail: Map<string, string> }>>
  >({});
  const [businessDetailTab, setBusinessDetailTab] = useState<BusinessDetailPanelTab>('courses');
  const [pendingCourseDelete, setPendingCourseDelete] = useState<PendingCourseDelete | null>(null);
  const [openMenuBusinessId, setOpenMenuBusinessId] = useState<string | null>(null);
  const [menuPosition, setMenuPosition] = useState<BusinessMenuPosition | null>(null);
  const [deletingBusinessId, setDeletingBusinessId] = useState<string | null>(null);
  const [activeMemoBusinessId, setActiveMemoBusinessId] = useState<string | null>(null);
  const [memoPopoverPosition, setMemoPopoverPosition] = useState<BusinessMemoPopoverPosition | null>(null);
  const [memoDialogBusinessId, setMemoDialogBusinessId] = useState<string | null>(null);
  const [memoDraft, setMemoDraft] = useState('');
  const [memoEditTargetId, setMemoEditTargetId] = useState<string | null>(null);
  const [saveModalMessage, setSaveModalMessage] = useState('');
  const [saveModalMounted, setSaveModalMounted] = useState(false);
  const [saveModalVisible, setSaveModalVisible] = useState(false);
  const saveModalFrameRef = useRef<number | null>(null);
  const saveModalTimeoutRef = useRef<number | null>(null);
  const menuPortalRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (isSupabaseConfigured) return;
    window.sessionStorage.setItem(BUSINESS_COURSE_STORAGE_KEY, JSON.stringify(coursesByBusinessId));
  }, [coursesByBusinessId]);
  useEffect(() => {
    let cancelled = false;

    async function load() {
      setIsLoading(true);
      setLoadError(null);
      setLoadWarning(null);

      try {
        const result = await loadBusinessManagementData();
        if (cancelled) return;

        setBusinesses(result.businesses);
        setBusinessOptions(result.options);
        setManagerRecords(result.managers);
        setLoadWarning(result.warning ?? null);
      } catch {
        if (cancelled) return;
        setBusinesses([]);
        setBusinessOptions([]);
        setManagerRecords([]);
        setLoadError('사업 데이터를 불러오지 못했습니다.');
      } finally {
        if (!cancelled) {
          setIsLoading(false);
        }
      }
    }

    void load();

    return () => {
      cancelled = true;
    };
  }, []);

  useEffect(() => {
    return () => {
      if (saveModalFrameRef.current !== null) {
        window.cancelAnimationFrame(saveModalFrameRef.current);
      }
      if (saveModalTimeoutRef.current !== null) {
        window.clearTimeout(saveModalTimeoutRef.current);
      }
    };
  }, []);

  useEffect(() => {
    if (!openMenuBusinessId) return;

    const handlePointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      const activeRoot = menuWrapRefs.current[openMenuBusinessId];
      if (activeRoot?.contains(target)) return;
      if (menuPortalRef.current?.contains(target)) return;
      setOpenMenuBusinessId(null);
    };

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        setOpenMenuBusinessId(null);
      }
    };

    document.addEventListener('pointerdown', handlePointerDown);
    window.addEventListener('keydown', handleKeyDown);

    return () => {
      document.removeEventListener('pointerdown', handlePointerDown);
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [openMenuBusinessId]);

  useLayoutEffect(() => {
    if (!openMenuBusinessId) {
      setMenuPosition(null);
      return;
    }

    const updatePosition = () => {
      const anchor = menuWrapRefs.current[openMenuBusinessId];
      if (!anchor) {
        setMenuPosition(null);
        return;
      }

      const anchorRect = anchor.getBoundingClientRect();
      const width = Math.min(192, window.innerWidth - FILTER_MENU_EDGE_PADDING * 2);
      const height = 120;

      let left = anchorRect.right - width;
      left = Math.min(left, window.innerWidth - width - FILTER_MENU_EDGE_PADDING);
      left = Math.max(left, FILTER_MENU_EDGE_PADDING);

      let top = anchorRect.bottom + FILTER_MENU_GAP;
      const preferredBottom = top + height;
      if (preferredBottom > window.innerHeight - FILTER_MENU_EDGE_PADDING) {
        const aboveTop = anchorRect.top - FILTER_MENU_GAP - height;
        top = aboveTop >= FILTER_MENU_EDGE_PADDING ? aboveTop : Math.max(FILTER_MENU_EDGE_PADDING, window.innerHeight - height - FILTER_MENU_EDGE_PADDING);
      }

      const maxHeight = Math.max(120, window.innerHeight - top - FILTER_MENU_EDGE_PADDING);
      setMenuPosition({ left, top, maxHeight });
    };

    updatePosition();
    window.addEventListener('resize', updatePosition);
    window.addEventListener('scroll', updatePosition, true);

    return () => {
      window.removeEventListener('resize', updatePosition);
      window.removeEventListener('scroll', updatePosition, true);
    };
  }, [openMenuBusinessId]);

  useEffect(() => {
    if (!openCourseMenuKey) return;

    const handlePointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      const activeRoot = courseMenuWrapRefs.current[openCourseMenuKey];
      if (activeRoot?.contains(target)) return;
      setOpenCourseMenuKey(null);
    };

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        setOpenCourseMenuKey(null);
      }
    };

    document.addEventListener('pointerdown', handlePointerDown);
    window.addEventListener('keydown', handleKeyDown);

    return () => {
      document.removeEventListener('pointerdown', handlePointerDown);
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [openCourseMenuKey]);

  const ministryOptions = useMemo(() => ['전체', ...collectUniqueOptions(businessOptions, 'ministry')], [businessOptions]);
  const agencyOptions = useMemo(() => ['전체', ...collectUniqueOptions(businessOptions, 'agency')], [businessOptions]);

  const managerLookup = useMemo(() => new Map(managerRecords.map((manager) => [manager.id, manager])), [managerRecords]);
  const organizationOptions = useMemo(
    () => loadStoredOrganizationOptions(currentBrandValue, managerRecords),
    [currentBrandValue, managerRecords],
  );
  const teamOptions = useMemo(
    () => ['전체', ...collectUnique(organizationOptions)],
    [organizationOptions],
  );
  const teamSelectOptions = useMemo(
    () =>
      collectUnique(organizationOptions).map((organization) => ({
        label: organization,
        value: organization,
      })),
    [organizationOptions],
  );

  const businessRows = useMemo<BusinessCardRow[]>(
    () =>
      businesses
        .filter((business) => String(business.brand ?? '').toUpperCase() === currentBrandValue)
        .map((business) => {
        const managerLabels = (business.manager_ids ?? [])
          .map((managerId) => managerLookup.get(managerId))
          .filter(Boolean) as BusinessManagerRecord[];
        const teamLabel = collectUnique(managerLabels.map((manager) => manager.organization ?? '')).join(', ') || '미지정';
        const managerLabel =
          managerLabels.map((manager) => manager.name).filter(Boolean).join(', ') || '미지정';

          return {
            id: business.id,
            name: business.name,
            overview: business.overview ?? '',
            ministries: normalizeStringArray(business.ministries),
            agencies: normalizeStringArray(business.agencies),
            targetGroups: normalizeStringArray(business.target_groups),
            startDate: business.start_date,
            endDate: business.end_date,
            budget: normalizeBudget(business.budget),
            managerIds: normalizeStringArray(business.manager_ids),
            teamLabel,
            managerLabel,
            courses:
              coursesByBusinessId[business.id] ?? (!isSupabaseConfigured ? getMockBusinessCourses(business.id) : []),
            memos: parseBusinessMemos(business.memos, currentUser?.brand ?? null),
            createdAt: business.created_at,
          };
        }),
    [businesses, coursesByBusinessId, currentBrandValue, currentUser?.brand, managerLookup],
  );

  const businessNameById = useMemo(
    () =>
      new Map(
        businesses
          .filter((business) => String(business.brand ?? '').toUpperCase() === currentBrandValue)
          .map((business) => [business.id, business.name]),
      ),
    [businesses, currentBrandValue],
  );

  const visibleBusinesses = useMemo(() => {
    const normalizedQuery = filters.query.trim().toLowerCase();

    return [...businessRows]
      .filter((business) => matchesBusinessYear(business, selectedYear))
      .filter((business) => {
        const searchableText = buildBusinessSearchText(business);
        const matchesQuery =
          !normalizedQuery ||
          searchableText.includes(normalizedQuery);

        const matchesTeam = !filters.team.length || filters.team.some((team) => business.teamLabel.split(', ').includes(team));
        const matchesMinistry = !filters.ministry.length || filters.ministry.some((ministry) => business.ministries.includes(ministry));
        const matchesAgency = !filters.agency.length || filters.agency.some((agency) => business.agencies.includes(agency));
        const matchesTarget = !filters.target.length || filters.target.some((target) => business.targetGroups.includes(target));

        return matchesQuery && matchesTeam && matchesMinistry && matchesAgency && matchesTarget;
      })
      .sort((left, right) => {
        const leftTime = left.createdAt ? new Date(left.createdAt).getTime() : 0;
        const rightTime = right.createdAt ? new Date(right.createdAt).getTime() : 0;
        return rightTime - leftTime;
      });
  }, [businessRows, filters, selectedYear]);

  const visibleBusinessCourses = useMemo(
    () =>
      visibleBusinesses.flatMap((business) =>
        business.courses.map((course) => ({
          ...course,
          businessId: course.businessId || business.id,
          businessName: course.businessName || business.name,
        })),
      ),
    [visibleBusinesses],
  );
  const {
    visibleItems: visibleBusinessCards,
    pageSize: businessCardPageSize,
    setPageSize: setBusinessCardPageSize,
    currentPage: businessCardCurrentPage,
    pageCount: businessCardPageCount,
    startIndex: businessCardStartIndex,
    endIndex: businessCardEndIndex,
    hasPreviousPage: hasPreviousBusinessCardPage,
    hasNextPage: hasNextBusinessCardPage,
    goToPreviousPage: goToPreviousBusinessCardPage,
    goToNextPage: goToNextBusinessCardPage,
  } = useInfiniteScroll(visibleBusinesses, {
    initialCount: 12,
    step: 12,
    resetKey: `${selectedYear}|${filters.query}|${filters.team.join(',')}|${filters.ministry.join(',')}|${filters.agency.join(',')}|${filters.target.join(',')}|${visibleBusinesses
      .map((business) => business.id)
      .join(',')}`,
  });
  const {
    visibleItems: visibleBusinessCourseCards,
    pageSize: businessCoursePageSize,
    setPageSize: setBusinessCoursePageSize,
    currentPage: businessCourseCurrentPage,
    pageCount: businessCoursePageCount,
    startIndex: businessCourseStartIndex,
    endIndex: businessCourseEndIndex,
    hasPreviousPage: hasPreviousBusinessCoursePage,
    hasNextPage: hasNextBusinessCoursePage,
    goToPreviousPage: goToPreviousBusinessCoursePage,
    goToNextPage: goToNextBusinessCoursePage,
  } = useInfiniteScroll(visibleBusinessCourses, {
    initialCount: 12,
    step: 12,
    resetKey: `${selectedYear}|${filters.query}|${filters.team.join(',')}|${filters.ministry.join(',')}|${filters.agency.join(',')}|${filters.target.join(',')}|${visibleBusinessCourses
      .map((course) => course.id)
      .join(',')}`,
  });

  useEffect(() => {
    if (!visibleBusinesses.length) {
      setSelectedBusinessId(null);
      return;
    }

    setSelectedBusinessId((current) => (current && visibleBusinesses.some((business) => business.id === current) ? current : visibleBusinesses[0].id));
  }, [visibleBusinesses]);

  useEffect(() => {
    if (!isSupabaseConfigured) {
      setCoursesByBusinessId(loadStoredCourses());
      setCourseBanners(MOCK_COURSE_BANNERS.filter((banner) => banner.brand === currentBrandValue));
      return;
    }

    if (!businesses.length) return;

    let cancelled = false;

    async function loadPrograms() {
      try {
        const programs = await loadProgramsByBrand(currentBrandValue);
        if (cancelled) return;
        setCoursesByBusinessId(groupProgramRecordsByBusinessId(programs, businessNameById));
      } catch {
        if (cancelled) return;
        setLoadWarning('교육과정을 불러오지 못했습니다.');
      }
    }

    void loadPrograms();

    return () => {
      cancelled = true;
    };
  }, [businessNameById, businesses.length, currentBrandValue]);

  useEffect(() => {
    if (!isSupabaseConfigured) return;

    let cancelled = false;

    async function loadBanners() {
      try {
        const client = getSupabaseClient();
        const { data, error } = await client
          .from('banners')
          .select(
            'id,title,type,image_url,mobile_image_url,display_start_at,display_end_at,is_hidden,is_always_visible,author_name,author_team,updated_at,linked_program_id,brand,is_archived',
          )
          .eq('brand', currentBrandValue)
          .eq('is_archived', false)
          .order('created_at', { ascending: false });

        if (cancelled) return;
        if (error) throw error;

        setCourseBanners((data ?? []) as CourseBannerRow[]);
      } catch {
        if (!cancelled) setCourseBanners([]);
      }
    }

    void loadBanners();

    return () => {
      cancelled = true;
    };
  }, [currentBrandValue]);

  const selectedBusiness = useMemo(
    () => visibleBusinesses.find((business) => business.id === selectedBusinessId) ?? visibleBusinesses[0] ?? null,
    [selectedBusinessId, visibleBusinesses],
  );

  useEffect(() => {
    let cancelled = false;

    async function loadBusinessFaq() {
      if (!selectedBusiness) {
        setBusinessFaqId(null);
        setBusinessFaqRows([]);
        setBusinessFaqCategories([]);
        return;
      }

      setBusinessFaqError(null);
      setBusinessFaqCategoryError(null);

      if (!isSupabaseConfigured) {
        const mockFaqId = `mock-business-faq-${selectedBusiness.id}`;
        const mockCategories: CourseFaqCategoryRecord[] = [
          {
            id: `${mockFaqId}-cat-1`,
            brand: currentBrandValue,
            name: '기본 안내',
            type: 'bussinesses',
            sort_order: 1,
            faq_id: mockFaqId,
            created_at: new Date().toISOString(),
            updated_at: new Date().toISOString(),
            author_name: currentUser?.name ?? '',
            author_team: currentUser?.organization ?? '',
          },
        ];
        const mockRows: CourseFaqItemRecord[] = [
          {
            id: `${mockFaqId}-item-1`,
            order: 1,
            question: `${selectedBusiness.name}은 어떤 사업인가요?`,
            answer: `<p>${selectedBusiness.name}에 대한 기본 안내 예시입니다.</p>`,
            category_id: mockCategories[0].id,
            is_hidden: false,
            updated_at: new Date().toISOString(),
            author_name: currentUser?.name ?? '',
            author_team: currentUser?.organization ?? '',
          },
        ];

        if (!cancelled) {
          setBusinessFaqId(mockFaqId);
          setBusinessFaqCategories(mockCategories);
          setBusinessFaqRows(mockRows);
          setBusinessFaqCategoryDraftId(mockCategories[0]?.id ?? '');
          setBusinessFaqCategoryFilterId('전체');
          setBusinessFaqExpandedId(null);
        }
        return;
      }

      try {
        const client = getSupabaseClient();
        const { data: faqData, error: faqError } = await client
          .from('faqs')
          .select('id,brand,type,name,items,updated_at,is_hidden,is_archived,author_name,author_team')
          .eq('brand', currentBrandValue)
          .eq('type', 'bussinesses')
          .eq('name', selectedBusiness.name)
          .eq('is_archived', false)
          .limit(1)
          .maybeSingle();

        if (cancelled) return;
        if (faqError) throw faqError;

        let faqRow = faqData ?? null;
        if (!faqRow) {
          const { data: createdFaq, error: createError } = await client
            .from('faqs')
            .insert({
              brand: currentBrandValue,
              type: 'bussinesses',
              name: selectedBusiness.name,
              items: [],
              is_hidden: false,
              is_archived: false,
            })
            .select('id,brand,type,name,items,updated_at,is_hidden,is_archived,author_name,author_team')
            .single();
          if (createError) throw createError;
          faqRow = createdFaq ?? null;
        }

        if (!faqRow?.id) throw new Error('사업 FAQ를 찾을 수 없습니다.');

        const { data: categoryData, error: categoryError } = await client
          .from('faq_categories')
          .select('id,brand,name,type,sort_order,faq_id,created_at,updated_at,author_name,author_team')
          .eq('brand', currentBrandValue)
          .eq('type', 'bussinesses')
          .eq('faq_id', faqRow.id)
          .order('sort_order', { ascending: true });

        if (cancelled) return;
        if (categoryError) throw categoryError;

        const nextCategories = (categoryData as CourseFaqCategoryRecord[] | null) ?? [];
        setBusinessFaqId(faqRow.id);
        setBusinessFaqCategories(nextCategories);
        setBusinessFaqRows(normalizeFaqItemsByCategory(normalizeCourseFaqItems(faqRow.items, faqRow.author_name, faqRow.author_team), nextCategories));
        setBusinessFaqCategoryDraftId(nextCategories[0]?.id ?? '');
        setBusinessFaqCategoryFilterId('전체');
        setBusinessFaqExpandedId(null);
      } catch {
        if (cancelled) return;
        setBusinessFaqId(null);
        setBusinessFaqRows([]);
        setBusinessFaqCategories([]);
        setBusinessFaqCategoryDraftId('');
        setBusinessFaqCategoryFilterId('전체');
        setBusinessFaqExpandedId(null);
      }
    }

    void loadBusinessFaq();
    return () => {
      cancelled = true;
    };
  }, [currentBrandValue, currentUser?.name, currentUser?.organization, selectedBusiness]);

  const selectedBusinessFaqItems = useMemo(
    () =>
      normalizeFaqItemsByCategory(businessFaqRows, businessFaqCategories)
        .map((item) => {
          const category = businessFaqCategories.find((entry) => entry.id === item.category_id);
          return {
            ...item,
            categoryName: category?.name ?? '미분류',
            categoryOrder: category?.sort_order ?? item.order,
          };
        })
        .filter((row) => row.question.trim())
        .sort((left, right) => left.categoryOrder - right.categoryOrder || left.order - right.order || left.question.localeCompare(right.question, 'ko-KR')),
    [businessFaqCategories, businessFaqRows],
  );
  const visibleBusinessFaqItems = useMemo(
    () =>
      businessFaqCategoryFilterId === '전체'
        ? selectedBusinessFaqItems
        : selectedBusinessFaqItems.filter((item) => item.category_id === businessFaqCategoryFilterId),
    [businessFaqCategoryFilterId, selectedBusinessFaqItems],
  );
  const {
    visibleItems: visibleBusinessDetailCourses,
    pageSize: businessDetailCoursePageSize,
    setPageSize: setBusinessDetailCoursePageSize,
    currentPage: businessDetailCourseCurrentPage,
    pageCount: businessDetailCoursePageCount,
    startIndex: businessDetailCourseStartIndex,
    endIndex: businessDetailCourseEndIndex,
    hasPreviousPage: hasPreviousBusinessDetailCoursePage,
    hasNextPage: hasNextBusinessDetailCoursePage,
    goToPreviousPage: goToPreviousBusinessDetailCoursePage,
    goToNextPage: goToNextBusinessDetailCoursePage,
  } = useInfiniteScroll(selectedBusiness?.courses ?? [], {
    initialCount: 8,
    step: 8,
    resetKey: `${selectedBusiness?.id ?? 'none'}|${(selectedBusiness?.courses ?? []).map((course) => course.id).join(',')}`,
  });

  const courseDialogBusiness = useMemo(
    () => visibleBusinesses.find((business) => business.id === courseDialogBusinessId) ?? null,
    [courseDialogBusinessId, visibleBusinesses],
  );

  const selectedCourseDetail = useMemo(() => {
    if (!courseDetailTarget) return null;
    const business = businessRows.find((item) => item.id === courseDetailTarget.businessId);
    if (!business) return null;
    const course = business.courses.find((item) => item.id === courseDetailTarget.courseId);
    return course ? { business, course } : null;
  }, [businessRows, courseDetailTarget]);
  const activeCourseBannerContent =
    courseBannerDraft.activeContentTab === 'pc' ? courseBannerDraft.pcContent : courseBannerDraft.moContent;
  const activeCourseBannerButtonEnabled = activeCourseBannerContent.buttonEnabled;

  useEffect(() => {
    if (!initialCourseDetailTarget) return;
    setOpenCourseMenuKey(null);
    setCourseDetailTarget(initialCourseDetailTarget);
    setCourseDetailTab('basic');
  }, [initialCourseDetailTarget]);

  useEffect(() => {
    if (courseDetailTarget && !selectedCourseDetail) {
      closeCourseDetail();
    }
  }, [courseDetailTarget, selectedCourseDetail]);

  useEffect(() => {
    setBusinessDetailTab('courses');
  }, [selectedBusinessId]);

  const courseDetailBusiness = selectedCourseDetail?.business ?? null;
  const courseDetailCourse = selectedCourseDetail?.course ?? null;
  const isCourseDetailView = Boolean(courseDetailBusiness && courseDetailCourse);
  const activeCourseMemoEntries = courseDetailCourse ? courseMemosByCourseId[courseDetailCourse.id] ?? [] : [];
  const orderedCourseMemoEntries = useMemo(() => [...activeCourseMemoEntries], [activeCourseMemoEntries]);
  const activeCourseMemoDraft = courseDetailCourse ? courseMemoDraftByCourseId[courseDetailCourse.id] ?? '' : '';
  const activeCourseMemoEditEntry =
    courseDetailCourse && activeCourseMemoEditTarget?.courseId === courseDetailCourse.id
      ? activeCourseMemoEntries.find((memo) => memo.id === activeCourseMemoEditTarget.memoId) ?? null
      : null;
  const activeCourseRecruitmentHistory = courseDetailCourse ? courseDetailCourse.recruitmentHistory ?? [] : [];
  const courseRecruitmentCurrentCount = activeCourseRecruitmentHistory.length ? activeCourseRecruitmentHistory[0].resultingCount : courseDetailCourse?.currentRecruitCount ?? 0;
  const courseRecruitmentGoalCount = courseDetailCourse?.goalCount ?? 0;
  const courseDetailSummaryText = courseDetailCourse
    ? `${courseDetailCourse.targetGroups.join(', ') || '교육 대상 미지정'} 대상으로 ${courseDetailCourse.jobFields.join(', ') || '직무 분야 미지정'} 중심의 교육을 운영하는 과정입니다.`
    : '';
  useEffect(() => {
    if (!courseDetailCourse) {
      setCourseApplicantRows([]);
      setCourseApplicantLinkedMembers([]);
      setCourseApplicantLoadWarning(null);
      setCourseApplicantSelectedIds([]);
      setCourseApplicantChip('pre');
      return;
    }

    let cancelled = false;
    setCourseApplicantChip('pre');
    const nextCourseId = courseDetailCourse.id;

    async function loadCourseApplicants() {
      setCourseApplicantLoading(true);
      setCourseApplicantLoadWarning(null);

      try {
        const result = await loadCourseApplicantManagementRows(workspace, nextCourseId);
        if (cancelled) return;

        setCourseApplicantRows(result.rows);
        setCourseApplicantLinkedMembers(result.linkedMembers);
        setCourseApplicantLoadWarning(result.warning ?? null);
      } catch {
        if (cancelled) return;
        setCourseApplicantRows([]);
        setCourseApplicantLinkedMembers([]);
        setCourseApplicantLoadWarning('교육과정 지원자 데이터를 불러오지 못했습니다.');
      } finally {
        if (!cancelled) {
          setCourseApplicantLoading(false);
        }
      }
    }

    void loadCourseApplicants();

    return () => {
      cancelled = true;
    };
  }, [courseDetailCourse, workspace]);

  useEffect(() => {
    setCourseApplicantSelectedIds([]);
    setCourseStudentSelectedIds([]);
    setCourseFormalApplicantStageChip('대기');
  }, [courseDetailCourse?.id, courseDetailTab, courseApplicantChip]);

  const courseApplicantLinkedMemberById = useMemo(
    () => new Map(courseApplicantLinkedMembers.map((member) => [member.id, member])),
    [courseApplicantLinkedMembers],
  );
  const courseApplicantLinkedMemberByContact = useMemo(
    () =>
      new Map(
        courseApplicantLinkedMembers.map((member) => [
          `${member.name.trim()}|${member.phone.replace(/[^\d]/g, '')}`,
          member,
        ]),
      ),
    [courseApplicantLinkedMembers],
  );
  const selectedCourseMember = useMemo(
    () => (selectedCourseMemberId ? courseApplicantLinkedMembers.find((member) => member.id === selectedCourseMemberId) ?? null : null),
    [courseApplicantLinkedMembers, selectedCourseMemberId],
  );
  const courseApplicantRowsByChip = useMemo(
    () => ({
      pre: courseApplicantRows.filter((row) => row.applicationType === 'pre'),
      formal: courseApplicantRows.filter((row) => row.applicationType === 'formal'),
    }),
    [courseApplicantRows],
  );
  const currentCourseFormalApplicantRows = useMemo(
    () =>
      courseApplicantRows.filter(
        (row) => row.programId === courseDetailCourse?.id && row.applicationType === 'formal',
      ),
    [courseApplicantRows, courseDetailCourse?.id],
  );
  const formalApplicantStageOptions = useMemo<CourseFormalStageOption[]>(() => {
    const options: CourseFormalStageOption[] = [{ value: '대기', label: getFormalApplicantStageLabel('대기') }];
    if (courseDetailCourse?.stages?.interview) {
      options.push({ value: '면접', label: getFormalApplicantStageLabel('면접') });
    }
    if (courseDetailCourse?.stages?.levelTest) {
      options.push({ value: '레벨테스트', label: getFormalApplicantStageLabel('레벨테스트') });
    }
    options.push(
      { value: '최종합격', label: getFormalApplicantStageLabel('최종합격') },
      { value: '불합격', label: getFormalApplicantStageLabel('불합격') },
      { value: '중도 포기', label: getFormalApplicantStageLabel('중도 포기') },
      { value: '보류', label: getFormalApplicantStageLabel('보류') },
    );
    return options;
  }, [courseDetailCourse?.stages?.interview, courseDetailCourse?.stages?.levelTest]);
  const formalApplicantStageOptionValues = useMemo(() => new Set(formalApplicantStageOptions.map((option) => option.value)), [formalApplicantStageOptions]);
  const formalApplicantRows = useMemo(
    () => courseApplicantRowsByChip.formal.map((row) => ({ ...row, normalizedStage: normalizeFormalApplicantStage(row.stage) })),
    [courseApplicantRowsByChip.formal],
  );
  const coursePreApplicantCount = courseApplicantRowsByChip.pre.length;
  const courseFormalApplicantCount = courseApplicantRowsByChip.formal.length;
  const selectedFormalApplicantRows = useMemo(
    () => formalApplicantRows.filter((row) => row.normalizedStage === courseFormalApplicantStageChip),
    [courseFormalApplicantStageChip, formalApplicantRows],
  );
  const courseStudentRows = useMemo<CourseStudentRow[]>(
    () =>
      formalApplicantRows
        .filter((row) => row.normalizedStage === '최종합격')
        .map((row) => ({
          id: row.id,
          memberId: row.linkedMemberId ?? row.userId ?? null,
          name: row.name,
          phone: row.phone,
          email: row.email,
          signupStatus: row.signupStatus,
        })),
    [formalApplicantRows],
  );
  const selectedCourseApplicantRows = useMemo(
    () => (courseApplicantChip === 'formal' ? selectedFormalApplicantRows : courseApplicantRowsByChip.pre),
    [courseApplicantChip, courseApplicantRowsByChip.pre, selectedFormalApplicantRows],
  );
  const selectedCourseApplicantDownloadRows = useMemo(
    () => selectedCourseApplicantRows.filter((row) => courseApplicantSelectedIds.includes(row.id)),
    [courseApplicantSelectedIds, selectedCourseApplicantRows],
  );
  const selectedCourseStudentDownloadRows = useMemo(
    () => courseStudentRows.filter((row) => courseStudentSelectedIds.includes(row.id)),
    [courseStudentRows, courseStudentSelectedIds],
  );

  useEffect(() => {
    setSelectedCourseMemberId(null);
  }, [courseDetailTarget?.courseId]);
  useEffect(() => {
    if (!formalApplicantStageOptionValues.has(courseFormalApplicantStageChip)) {
      setCourseFormalApplicantStageChip(formalApplicantStageOptions[0]?.value ?? '대기');
    }
  }, [courseFormalApplicantStageChip, formalApplicantStageOptionValues, formalApplicantStageOptions]);
  const {
    visibleItems: visibleCourseApplicantRows,
    pageSize: courseApplicantPageSize,
    setPageSize: setCourseApplicantPageSize,
    currentPage: courseApplicantCurrentPage,
    pageCount: courseApplicantPageCount,
    startIndex: courseApplicantStartIndex,
    endIndex: courseApplicantEndIndex,
    hasPreviousPage: hasPreviousCourseApplicantPage,
    hasNextPage: hasNextCourseApplicantPage,
    goToPreviousPage: goToPreviousCourseApplicantPage,
    goToNextPage: goToNextCourseApplicantPage,
  } = useInfiniteScroll(selectedCourseApplicantRows, {
    initialCount: 20,
    step: 20,
    resetKey: `${courseDetailCourse?.id ?? 'none'}|${courseApplicantChip}|${selectedCourseApplicantRows.map((row) => row.id).join(',')}`,
  });
  const {
    visibleItems: visibleCourseStudentRows,
    pageSize: courseStudentPageSize,
    setPageSize: setCourseStudentPageSize,
    currentPage: courseStudentCurrentPage,
    pageCount: courseStudentPageCount,
    startIndex: courseStudentStartIndex,
    endIndex: courseStudentEndIndex,
    hasPreviousPage: hasPreviousCourseStudentPage,
    hasNextPage: hasNextCourseStudentPage,
    goToPreviousPage: goToPreviousCourseStudentPage,
    goToNextPage: goToNextCourseStudentPage,
  } = useInfiniteScroll(courseStudentRows, {
    initialCount: 20,
    step: 20,
    resetKey: `${courseDetailCourse?.id ?? 'none'}|student|${courseStudentRows.map((row) => row.id).join(',')}`,
  });

  const selectedBusinessTargetOptions = useMemo(
    () => (selectedBusiness ? selectedBusiness.targetGroups.map((target) => ({ label: target, value: target })) : []),
    [selectedBusiness],
  );

  useEffect(() => {
    if (!courseDetailCourse) return;

    const isNewCourseDetail = previousCourseDetailIdRef.current !== courseDetailCourse.id;
    previousCourseDetailIdRef.current = courseDetailCourse.id;
    if (isNewCourseDetail) {
      setIsCourseRecruitmentHistoryVisible(false);
      setIsCourseRecruitmentDialogOpen(false);
      setIsCourseBasicEditing(false);
      setIsCoursePageEditing(false);
    }

    setCourseRecruitmentError(null);
    setIsCourseMemoPanelCollapsed(false);
    setCourseRecruitmentAddDraft({
      serviceDate: formatDateValue(new Date()),
      addCount: '1',
    });
    setCourseRecruitmentAddError(null);
    setCourseStagesDraft(courseDetailCourse.stages ?? { ...DEFAULT_COURSE_STAGES });
    setCourseBasicError(null);
    setCourseBasicDraft({
      name: courseDetailCourse.name,
      targetGroups: [...courseDetailCourse.targetGroups],
      jobFields: [...courseDetailCourse.jobFields],
      studentCount: courseDetailCourse.studentCount !== null ? formatCurrency(String(courseDetailCourse.studentCount)) : '',
      goalCount: courseDetailCourse.goalCount !== null ? formatCurrency(String(courseDetailCourse.goalCount)) : '',
      cumulativeStudentCount: courseDetailCourse.cumulativeStudentCount !== null ? formatCurrency(String(courseDetailCourse.cumulativeStudentCount)) : '',
      managerIds: [...courseDetailCourse.managerIds],
      googleDriveLink: courseDetailCourse.googleDriveLink,
      homepagePublic: courseDetailCourse.homepagePublic,
      feeMode: courseDetailCourse.feeMode,
      baseFee: courseDetailCourse.baseFee !== null ? formatCurrency(String(courseDetailCourse.baseFee)) : '',
      discountRate: courseDetailCourse.discountRate !== null ? String(courseDetailCourse.discountRate) : '',
      finalFee: courseDetailCourse.finalFee !== null ? formatCurrency(String(courseDetailCourse.finalFee)) : '',
      registrationStartDate: courseDetailCourse.registrationStartDate,
      registrationEndDate: courseDetailCourse.registrationEndDate,
      registrationLink: courseDetailCourse.registrationLink,
      preregistrationEnabled: courseDetailCourse.preregistrationEnabled,
      preregistrationStartDate: courseDetailCourse.preregistrationStartDate,
      preregistrationEndDate: courseDetailCourse.preregistrationEndDate,
      preregistrationLink: courseDetailCourse.preregistrationLink,
      totalPeriodFlexible: courseDetailCourse.totalPeriodFlexible,
      totalStartDate: courseDetailCourse.totalStartDate,
      totalEndDate: courseDetailCourse.totalEndDate,
      detailLink: courseDetailCourse.detailLink,
      slug: courseDetailCourse.slug,
      thumbnail: courseDetailCourse.thumbnail,
      partnerCompanies: [...courseDetailCourse.partnerCompanies],
      mentorNames: [...courseDetailCourse.mentorNames],
      instructorNames: [...courseDetailCourse.instructorNames],
    });
    setCoursePageError(null);
    setCoursePageDraft({
      detailLink: courseDetailCourse.detailLink,
      slug: courseDetailCourse.slug,
      thumbnail: courseDetailCourse.thumbnail,
    });
  }, [
    courseDetailCourse?.currentRecruitCount,
    courseDetailCourse?.goalCount,
    courseDetailCourse?.id,
    courseDetailCourse?.registrationEndDate,
    courseDetailCourse?.detailLink,
    courseDetailCourse?.slug,
    courseDetailCourse?.thumbnail,
    courseDetailCourse?.name,
    courseDetailCourse?.stages?.interview,
    courseDetailCourse?.stages?.levelTest,
  ]);

  useEffect(() => {
    let cancelled = false;

    async function loadCourseFaq() {
      if (!courseDetailCourse || !courseDetailBusiness) {
        setCourseFaqId(null);
        setCourseFaqRows([]);
        setCourseFaqCategories([]);
        return;
      }

      setCourseFaqError(null);
      setCourseFaqCategoryError(null);

      if (!isSupabaseConfigured) {
        const mockFaqId = `mock-course-faq-${courseDetailCourse.id}`;
        const mockCategories: CourseFaqCategoryRecord[] = [
          {
            id: `${mockFaqId}-cat-1`,
            brand: currentBrandValue,
            name: '기본 안내',
            type: 'detail',
            sort_order: 1,
            faq_id: mockFaqId,
            created_at: new Date().toISOString(),
            updated_at: new Date().toISOString(),
            author_name: currentUser?.name ?? '',
            author_team: currentUser?.organization ?? '',
          },
        ];
        const mockRows: CourseFaqItemRecord[] = [
          {
            id: `${mockFaqId}-item-1`,
            order: 1,
            question: `${courseDetailCourse.name}은 어떤 과정인가요?`,
            answer: `<p>${courseDetailCourse.name}에 대한 기본 안내 예시입니다.</p>`,
            category_id: mockCategories[0].id,
            is_hidden: false,
            updated_at: new Date().toISOString(),
            author_name: currentUser?.name ?? '',
            author_team: currentUser?.organization ?? '',
          },
        ];

        if (!cancelled) {
          setCourseFaqId(mockFaqId);
          setCourseFaqCategories(mockCategories);
          setCourseFaqRows(mockRows);
          setCourseFaqCategoryDraftId(mockCategories[0]?.id ?? '');
        }
        return;
      }

      try {
        const client = getSupabaseClient();
        const { data: faqData, error: faqError } = await client
          .from('faqs')
          .select('id,brand,type,name,items,updated_at,is_hidden,is_archived,author_name,author_team')
          .eq('brand', currentBrandValue)
          .eq('type', 'detail')
          .eq('name', courseDetailCourse.name)
          .eq('is_archived', false)
          .limit(1)
          .maybeSingle();

        if (cancelled) return;
        if (faqError) throw faqError;

        let faqRow = faqData ?? null;
        if (!faqRow) {
          const { data: createdFaq, error: createError } = await client
            .from('faqs')
            .insert({
              brand: currentBrandValue,
              type: 'detail',
              name: courseDetailCourse.name,
              items: [],
              is_hidden: false,
              is_archived: false,
            })
            .select('id,brand,type,name,items,updated_at,is_hidden,is_archived,author_name,author_team')
            .single();
          if (createError) throw createError;
          faqRow = createdFaq ?? null;
        }

        if (!faqRow?.id) throw new Error('교육과정 FAQ를 찾을 수 없습니다.');

        const { data: categoryData, error: categoryError } = await client
          .from('faq_categories')
          .select('id,brand,name,type,sort_order,faq_id,created_at,updated_at,author_name,author_team')
          .eq('brand', currentBrandValue)
          .eq('type', 'detail')
          .eq('faq_id', faqRow.id)
          .order('sort_order', { ascending: true });

        if (cancelled) return;
        if (categoryError) throw categoryError;

        const nextCategories = (categoryData as CourseFaqCategoryRecord[] | null) ?? [];
        setCourseFaqId(faqRow.id);
        setCourseFaqCategories(nextCategories);
        setCourseFaqRows(normalizeCourseFaqItems(faqRow.items, faqRow.author_name, faqRow.author_team));
        setCourseFaqCategoryDraftId(nextCategories[0]?.id ?? '');
      } catch {
        if (cancelled) return;
        setCourseFaqId(null);
        setCourseFaqRows([]);
        setCourseFaqCategories([]);
        setCourseFaqCategoryDraftId('');
      }
    }

    void loadCourseFaq();
    return () => {
      cancelled = true;
    };
  }, [courseDetailBusiness, courseDetailCourse, currentBrandValue, currentUser?.name, currentUser?.organization]);

  const courseFaqRowsWithCategory = useMemo(
    () =>
      courseFaqRows
        .map((item) => {
          const category = courseFaqCategories.find((entry) => entry.id === item.category_id);
          return {
            ...item,
            categoryName: category?.name ?? '미분류',
            categoryOrder: category?.sort_order ?? item.order,
          };
        })
        .filter((row) => row.question.trim())
        .sort((left, right) => left.categoryOrder - right.categoryOrder || left.order - right.order || left.question.localeCompare(right.question, 'ko-KR')),
    [courseFaqCategories, courseFaqRows],
  );

  const selectedBusinessManagerOptions = useMemo(
    () =>
      selectedBusiness
        ? selectedBusiness.managerIds
            .map((managerId) => managerLookup.get(managerId))
            .filter((manager): manager is BusinessManagerRecord => Boolean(manager))
            .map((manager) => ({
              label: manager.name ?? '운영자',
              value: manager.id,
            }))
        : [],
    [managerLookup, selectedBusiness],
  );

  const companyCourseOptions = useMemo(
    () => companyOptions.map((company) => ({ label: company, value: company })),
    [companyOptions],
  );
  const mentorCourseOptions = useMemo(
    () => mentorOptions.map((mentor) => ({ label: mentor, value: mentor })),
    [mentorOptions],
  );
  const instructorCourseOptions = useMemo(
    () => instructorOptions.map((instructor) => ({ label: instructor, value: instructor })),
    [instructorOptions],
  );

  const courseFeePreview = useMemo(() => {
    if (courseDraft.feeMode === 'free') {
      return '0';
    }

    const baseFee = parseIntegerOrNull(courseDraft.baseFee);
    const discountRate = parseDecimalOrNull(courseDraft.discountRate);
    if (baseFee === null || discountRate === null) return '';

    const safeDiscount = Math.min(Math.max(discountRate, 0), 100);
    const finalFee = Math.max(0, Math.round(baseFee * (1 - safeDiscount / 100)));
    return formatCurrency(String(finalFee));
  }, [courseDraft.baseFee, courseDraft.discountRate, courseDraft.feeMode]);
  const courseFeePreviewUnitLabel = useMemo(() => formatBudgetUnitLabel(courseFeePreview), [courseFeePreview]);

  const courseNameDuplicateError = useMemo(() => {
    const normalizedName = courseDraft.name.trim().toLowerCase();
    if (!normalizedName || !courseDialogBusiness) return '';

    return courseDialogBusiness.courses.some(
      (course) => course.id !== courseDialogEditingCourseId && course.name.trim().toLowerCase() === normalizedName,
    )
      ? '이미 같은 교육과정 명이 등록되어 있습니다.'
      : '';
  }, [courseDialogBusiness, courseDialogEditingCourseId, courseDraft.name]);

  const registrationPeriodSummary = useMemo(
    () => formatCourseDurationSummary(courseDraft.registrationStartDate, courseDraft.registrationEndDate),
    [courseDraft.registrationEndDate, courseDraft.registrationStartDate],
  );
  const budgetUnitLabel = useMemo(() => formatBudgetUnitLabel(draft.budget), [draft.budget]);
  const preregistrationPeriodSummary = useMemo(
    () => formatCourseDurationSummary(courseDraft.preregistrationStartDate, courseDraft.preregistrationEndDate),
    [courseDraft.preregistrationEndDate, courseDraft.preregistrationStartDate],
  );
  const totalPeriodSummary = useMemo(
    () => formatCourseDurationSummary(courseDraft.totalStartDate, courseDraft.totalEndDate),
    [courseDraft.totalEndDate, courseDraft.totalStartDate],
  );

  useEffect(() => {
    setCourseDraftErrors((current) => {
      const nextErrors = { ...current };

      const registrationError = getCourseDateRangeError(
        '정식 모집 기간',
        courseDraft.registrationStartDate,
        courseDraft.registrationEndDate,
      );
      const preregistrationError = courseDraft.preregistrationEnabled
        ? getCourseDateRangeError(
            '사전 모집 기간',
            courseDraft.preregistrationStartDate,
            courseDraft.preregistrationEndDate,
          )
        : '';
      if (registrationError) {
        nextErrors.registrationPeriod = registrationError;
      } else if (courseDraft.registrationStartDate && courseDraft.registrationEndDate) {
        delete nextErrors.registrationPeriod;
      }

      if (courseDraft.preregistrationEnabled) {
        if (preregistrationError) {
          nextErrors.preregistrationPeriod = preregistrationError;
        } else if (courseDraft.preregistrationStartDate && courseDraft.preregistrationEndDate) {
          delete nextErrors.preregistrationPeriod;
        }
      } else {
        delete nextErrors.preregistrationPeriod;
      }

      const registrationOverlapError = courseDraft.preregistrationEnabled
        ? getCourseDateRangeOverlapError(
            '정식 모집 기간',
            courseDraft.registrationStartDate,
            courseDraft.registrationEndDate,
            '사전 모집 기간',
            courseDraft.preregistrationStartDate,
            courseDraft.preregistrationEndDate,
          )
        : '';
      if (registrationOverlapError) {
        nextErrors.registrationPeriod = registrationOverlapError;
        nextErrors.preregistrationPeriod = registrationOverlapError;
      } else if (!registrationError && !preregistrationError) {
        if (courseDraft.registrationStartDate && courseDraft.registrationEndDate) {
          delete nextErrors.registrationPeriod;
        }
        if (courseDraft.preregistrationEnabled && courseDraft.preregistrationStartDate && courseDraft.preregistrationEndDate) {
          delete nextErrors.preregistrationPeriod;
        }
      }

      const totalPeriodError = courseDraft.totalPeriodFlexible ? '' : getCourseDateRangeError('총 교육기간', courseDraft.totalStartDate, courseDraft.totalEndDate);
      if (totalPeriodError) {
        nextErrors.totalPeriod = totalPeriodError;
      } else if (courseDraft.totalPeriodFlexible || (courseDraft.totalStartDate && courseDraft.totalEndDate)) {
        delete nextErrors.totalPeriod;
      }

      if (!courseDraft.name.trim()) {
        delete nextErrors.name;
      } else if (courseNameDuplicateError) {
        nextErrors.name = courseNameDuplicateError;
      } else {
        delete nextErrors.name;
      }

      return nextErrors;
    });
  }, [
    courseNameDuplicateError,
    courseDraft.preregistrationEnabled,
    courseDraft.preregistrationEndDate,
    courseDraft.preregistrationStartDate,
    courseDraft.registrationEndDate,
    courseDraft.registrationStartDate,
    courseDraft.totalPeriodFlexible,
    courseDraft.totalEndDate,
    courseDraft.totalStartDate,
  ]);

  const openMenuBusiness = openMenuBusinessId ? visibleBusinesses.find((business) => business.id === openMenuBusinessId) ?? null : null;

  const clearMemoHideTimer = () => {
    if (memoHideTimerRef.current !== null) {
      window.clearTimeout(memoHideTimerRef.current);
      memoHideTimerRef.current = null;
    }
  };

  const updateMemoPopoverPosition = (businessId: string) => {
    const anchor = memoActionRefs.current[businessId];
    if (!anchor) {
      setMemoPopoverPosition(null);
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
    setMemoPopoverPosition({ left, top, maxHeight });
  };

  useLayoutEffect(() => {
    if (!activeMemoBusinessId) {
      setMemoPopoverPosition(null);
      return;
    }

    const refresh = () => updateMemoPopoverPosition(activeMemoBusinessId);
    refresh();
    window.addEventListener('resize', refresh);
    window.addEventListener('scroll', refresh, true);

    return () => {
      window.removeEventListener('resize', refresh);
      window.removeEventListener('scroll', refresh, true);
    };
  }, [activeMemoBusinessId]);

  const updateFilter = <K extends keyof BusinessFilters>(key: K, value: BusinessFilters[K]) => {
    setFilters((current) => ({ ...current, [key]: value }));
  };

  const showSaveModal = (message = '저장되었습니다.') => {
    const visibleDuration = 2200;

    setSaveModalMessage(message);
    setSaveModalMounted(true);
    setSaveModalVisible(false);

    if (saveModalFrameRef.current !== null) {
      window.cancelAnimationFrame(saveModalFrameRef.current);
    }

    if (saveModalTimeoutRef.current !== null) {
      window.clearTimeout(saveModalTimeoutRef.current);
    }

    saveModalFrameRef.current = window.requestAnimationFrame(() => {
      setSaveModalVisible(true);
      saveModalFrameRef.current = null;
    });

    saveModalTimeoutRef.current = window.setTimeout(() => {
      setSaveModalVisible(false);
      saveModalTimeoutRef.current = window.setTimeout(() => {
        setSaveModalMounted(false);
        saveModalTimeoutRef.current = null;
      }, 180);
    }, visibleDuration);
  };

  const createCourseApplicantMemoRecord = (memoText: string): MemberMemoRecord => ({
    id: crypto.randomUUID(),
    brand: currentBrandValue,
    content: memoText,
    authorId: currentUser?.id ?? '',
    authorOrg: currentUser?.organization ?? '',
    createdAt: new Date().toISOString(),
    authorName: currentUser?.name ?? '운영자',
  });

  const updateCourseApplicantLinkedMember = useCallback((memberId: string, updater: (member: MemberViewRow) => MemberViewRow) => {
    setCourseApplicantLinkedMembers((current) => current.map((member) => (member.id === memberId ? updater(member) : member)));
  }, []);

  const clearCourseApplicantMemoHideTimer = () => {
    if (courseApplicantMemoHideTimerRef.current !== null) {
      window.clearTimeout(courseApplicantMemoHideTimerRef.current);
      courseApplicantMemoHideTimerRef.current = null;
    }
  };

  const updateCourseApplicantMemoPopoverPosition = (memberId: string) => {
    const anchor = courseApplicantMemoActionRefs.current[memberId];
    if (!anchor) {
      setCourseApplicantMemoPopoverPosition(null);
      return;
    }

    const anchorRect = anchor.getBoundingClientRect();
    const width = Math.min(280, window.innerWidth - 32);
    let left = anchorRect.right - width;
    left = Math.min(left, window.innerWidth - width - 16);
    left = Math.max(left, 16);

    let top = anchorRect.bottom + 8;
    const preferredBottom = top + 260;
    if (preferredBottom > window.innerHeight - 16) {
      const aboveTop = anchorRect.top - 8 - 260;
      top = aboveTop >= 16 ? aboveTop : Math.max(16, window.innerHeight - 260 - 16);
    }

    const maxHeight = Math.max(120, window.innerHeight - top - 16);
    setCourseApplicantMemoPopoverPosition({ left, top, maxHeight });
  };

  useLayoutEffect(() => {
    if (!courseApplicantActiveMemoMemberId) {
      setCourseApplicantMemoPopoverPosition(null);
      return;
    }

    const refreshPosition = () => updateCourseApplicantMemoPopoverPosition(courseApplicantActiveMemoMemberId);
    refreshPosition();

    window.addEventListener('resize', refreshPosition);
    window.addEventListener('scroll', refreshPosition, true);

    return () => {
      window.removeEventListener('resize', refreshPosition);
      window.removeEventListener('scroll', refreshPosition, true);
    };
  }, [courseApplicantActiveMemoMemberId]);

  const openCourseApplicantTagDialog = (memberId: string, nextTagged: boolean) => {
    setCourseApplicantTagDialogMemberId(memberId);
    setCourseApplicantTagDialogMode(nextTagged ? 'add' : 'remove');
    setCourseApplicantTagMemoDraft('');
  };

  const closeCourseApplicantTagDialog = () => {
    setCourseApplicantTagDialogMemberId(null);
    setCourseApplicantTagDialogMode(null);
    setCourseApplicantTagMemoDraft('');
  };

  const confirmCourseApplicantTagDialog = async () => {
    if (!courseApplicantTagDialogMemberId || !courseApplicantTagDialogMode) return;

    const nextTagged = courseApplicantTagDialogMode === 'add';
    const nextMemo = courseApplicantTagMemoDraft.trim();
    const previousRows = courseApplicantLinkedMembers;
    const nextMemoRecord =
      nextTagged && nextMemo
        ? createCourseApplicantMemoRecord(nextMemo)
        : null;

    const nextTaggedRows = previousRows.map((row) =>
      row.id === courseApplicantTagDialogMemberId
        ? {
            ...row,
            tagValue: nextTagged ? 'marked' : null,
          }
        : row,
    );
    const nextRows = nextMemoRecord
      ? nextTaggedRows.map((row) =>
          row.id === courseApplicantTagDialogMemberId
            ? {
                ...row,
                memos: [nextMemoRecord, ...(row.memos ?? [])],
              }
            : row,
        )
      : nextTaggedRows;

    setCourseApplicantLinkedMembers(nextRows);

    try {
      await persistMemberTagState(courseApplicantTagDialogMemberId, nextTagged);
      if (nextMemoRecord) {
        const currentRow = previousRows.find((row) => row.id === courseApplicantTagDialogMemberId);
        const nextMemos = [nextMemoRecord, ...(currentRow?.memos ?? [])];
        await persistMemberMemos(courseApplicantTagDialogMemberId, nextMemos);
      }
      closeCourseApplicantTagDialog();
      showSaveModal(nextTagged ? '태그가 추가되었습니다.' : '태그가 해제되었습니다.');
    } catch {
      setCourseApplicantLinkedMembers(previousRows);
      setCourseApplicantLoadWarning('지원자 태그를 저장하지 못했습니다.');
    }
  };

  const openCourseApplicantMemoPopover = (memberId: string) => {
    clearCourseApplicantMemoHideTimer();
    setCourseApplicantActiveMemoMemberId((current) => (current === memberId ? null : memberId));
    setCourseApplicantMemoDraft('');
    setCourseApplicantMemoEditTargetId(null);
    setCourseApplicantMemoDialogMemberId(null);
    if (courseApplicantActiveMemoMemberId !== memberId) {
      window.requestAnimationFrame(() => updateCourseApplicantMemoPopoverPosition(memberId));
    }
  };

  const closeCourseApplicantMemoPopover = () => {
    clearCourseApplicantMemoHideTimer();
    setCourseApplicantActiveMemoMemberId(null);
    setCourseApplicantMemoDraft('');
    setCourseApplicantMemoEditTargetId(null);
    setCourseApplicantMemoDialogMemberId(null);
  };

  const openCourseApplicantMemoDialog = (memberId: string, memo?: MemberMemoRecord | { id: string; content: string }) => {
    setCourseApplicantActiveMemoMemberId(null);
    setCourseApplicantMemoDialogMemberId(memberId);
    setCourseApplicantMemoEditTargetId(memo ? ('id' in memo ? memo.id : null) : null);
    setCourseApplicantMemoDraft(memo ? ('content' in memo ? memo.content : '') : '');
  };

  const closeCourseApplicantMemoDialog = () => {
    setCourseApplicantMemoDialogMemberId(null);
    setCourseApplicantMemoDraft('');
    setCourseApplicantMemoEditTargetId(null);
  };

  const scheduleCourseApplicantMemoPopoverClose = () => {
    clearCourseApplicantMemoHideTimer();
    courseApplicantMemoHideTimerRef.current = window.setTimeout(() => {
      setCourseApplicantActiveMemoMemberId((current) => (current ? null : current));
    }, 140);
  };

  const saveCourseApplicantMemo = async (memberId: string) => {
    const nextMemo = courseApplicantMemoDraft.trim();
    if (!nextMemo) return;

    const currentRow = courseApplicantLinkedMembers.find((row) => row.id === memberId);
    if (!currentRow) return;

    const nextMemos = courseApplicantMemoEditTargetId
      ? currentRow.memos.map((memo) =>
          memo.id === courseApplicantMemoEditTargetId
            ? {
                ...memo,
                content: nextMemo,
              }
            : memo,
        )
      : [createCourseApplicantMemoRecord(nextMemo), ...currentRow.memos];

    updateCourseApplicantLinkedMember(memberId, (member: MemberViewRow) => ({ ...member, memos: nextMemos }));

    try {
      await persistMemberMemos(memberId, nextMemos);
      closeCourseApplicantMemoDialog();
      showSaveModal(courseApplicantMemoEditTargetId ? '메모가 수정되었습니다.' : '메모가 추가되었습니다.');
    } catch {
      setCourseApplicantLoadWarning('지원자 메모를 저장하지 못했습니다.');
    }
  };

  const deleteCourseApplicantMemo = async (memberId: string, memoId: string) => {
    const currentRow = courseApplicantLinkedMembers.find((row) => row.id === memberId);
    if (!currentRow) return;

    const nextMemos = currentRow.memos.filter((memo) => memo.id !== memoId);
    updateCourseApplicantLinkedMember(memberId, (member: MemberViewRow) => ({ ...member, memos: nextMemos }));

    try {
      await persistMemberMemos(memberId, nextMemos);
      if (courseApplicantMemoEditTargetId === memoId) {
        setCourseApplicantMemoEditTargetId(null);
        setCourseApplicantMemoDraft('');
      }
      showSaveModal('메모가 삭제되었습니다.');
    } catch {
      setCourseApplicantLoadWarning('지원자 메모를 삭제하지 못했습니다.');
    }
  };

  const openCourseMemberDetailInTopTab = (memberId: string | null, memberName: string) => {
    if (!memberId) {
      showSaveModal('연결된 가입 회원이 없습니다.');
      return;
    }
    if (onOpenMemberDetailTab) {
      onOpenMemberDetailTab(memberId, memberName);
      return;
    }
  };

  const toggleCourseMemberTag = async (memberId: string) => {
    const currentMember = courseApplicantLinkedMembers.find((member) => member.id === memberId);
    if (!currentMember) return;

    const nextTagged = currentMember.tagValue !== 'marked';
    updateCourseApplicantLinkedMember(memberId, (member) => ({ ...member, tagValue: nextTagged ? 'marked' : null }));

    try {
      await persistMemberTagState(memberId, nextTagged);
      showSaveModal(nextTagged ? '태그가 추가되었습니다.' : '태그가 해제되었습니다.');
    } catch {
      updateCourseApplicantLinkedMember(memberId, (member) => ({ ...member, tagValue: currentMember.tagValue }));
      setCourseApplicantLoadWarning('태그를 저장하지 못했습니다.');
    }
  };

  const addCourseMemberMemo = async (memberId: string, memo: string) => {
    const currentMember = courseApplicantLinkedMembers.find((member) => member.id === memberId);
    if (!currentMember) return;

    const nextMemo = memo.trim();
    if (!nextMemo) return;

    const nextMemos = [createCourseApplicantMemoRecord(nextMemo), ...(currentMember.memos ?? [])];
    updateCourseApplicantLinkedMember(memberId, (member) => ({ ...member, memos: nextMemos }));

    try {
      await persistMemberMemos(memberId, nextMemos);
      showSaveModal('메모가 추가되었습니다.');
    } catch {
      updateCourseApplicantLinkedMember(memberId, (member) => ({ ...member, memos: currentMember.memos }));
      setCourseApplicantLoadWarning('메모를 저장하지 못했습니다.');
    }
  };

  const editCourseMemberMemo = async (memberId: string, memoId: string, nextMemoText: string) => {
    const currentMember = courseApplicantLinkedMembers.find((member) => member.id === memberId);
    if (!currentMember) return;

    const nextMemo = nextMemoText.trim();
    if (!nextMemo) return;

    const nextMemos = currentMember.memos.map((memo) => (memo.id === memoId ? { ...memo, content: nextMemo } : memo));
    updateCourseApplicantLinkedMember(memberId, (member) => ({ ...member, memos: nextMemos }));

    try {
      await persistMemberMemos(memberId, nextMemos);
      showSaveModal('메모가 수정되었습니다.');
    } catch {
      updateCourseApplicantLinkedMember(memberId, (member) => ({ ...member, memos: currentMember.memos }));
      setCourseApplicantLoadWarning('메모를 저장하지 못했습니다.');
    }
  };

  const deleteCourseMemberMemo = async (memberId: string, memoId: string) => {
    const currentMember = courseApplicantLinkedMembers.find((member) => member.id === memberId);
    if (!currentMember) return;

    const nextMemos = currentMember.memos.filter((memo) => memo.id !== memoId);
    updateCourseApplicantLinkedMember(memberId, (member) => ({ ...member, memos: nextMemos }));

    try {
      await persistMemberMemos(memberId, nextMemos);
      showSaveModal('메모가 삭제되었습니다.');
    } catch {
      updateCourseApplicantLinkedMember(memberId, (member) => ({ ...member, memos: currentMember.memos }));
      setCourseApplicantLoadWarning('메모를 삭제하지 못했습니다.');
    }
  };

  const revokeCourseMemberMarketingConsent = async (memberId: string) => {
    const currentMember = courseApplicantLinkedMembers.find((member) => member.id === memberId);
    if (!currentMember) return;

    updateCourseApplicantLinkedMember(memberId, (member) => ({
      ...member,
      smsConsent: false,
      rawMetadata: { ...member.rawMetadata, sms_consent: false },
    }));

    try {
      await persistMemberMarketingConsent(memberId, false);
      showSaveModal('마케팅 수신 동의가 해제되었습니다.');
    } catch {
      updateCourseApplicantLinkedMember(memberId, (member) => currentMember);
      setCourseApplicantLoadWarning('마케팅 수신 동의를 변경하지 못했습니다.');
    }
  };

  const openCourseStagesDialog = () => {
    if (!courseDetailCourse) return;
    setCourseStagesDraft(courseDetailCourse.stages ?? { ...DEFAULT_COURSE_STAGES });
    setCourseStagesDialogOpen(true);
  };

  const closeCourseStagesDialog = () => {
    setCourseStagesDialogOpen(false);
  };

  const saveCourseStagesDialog = async () => {
    if (!courseDetailBusiness || !courseDetailCourse) return;

    const timestamp = new Date().toISOString();
    const nextCourse: BusinessCardCourse = {
      ...courseDetailCourse,
      stages: { ...courseStagesDraft },
      updatedAt: timestamp,
      recruitmentUpdatedAt: timestamp,
      recruitmentUpdatedBy: currentUser?.name ?? '운영자',
    };

    try {
      if (isSupabaseConfigured) {
        await updateProgramRecord(courseDetailCourse.id, buildProgramInputFromCourse(courseDetailBusiness, nextCourse));
      }
      setCoursesByBusinessId((current) => ({
        ...current,
        [courseDetailBusiness.id]: (current[courseDetailBusiness.id] ?? []).map((course) => (course.id === nextCourse.id ? nextCourse : course)),
      }));
      setCourseStagesDialogOpen(false);
      showSaveModal('저장되었습니다.');
    } catch {
      setCourseRecruitmentError('모집 전형 설정을 저장하지 못했습니다.');
    }
  };

  const updateFormalApplicantStage = async (rowId: string, nextStage: CourseFormalStageValue) => {
    if (!courseDetailCourse) return;
    const target = courseApplicantRowsByChip.formal.find((row) => row.id === rowId);
    if (!target) return;

    const nextRows = courseApplicantRows.map((row) => (row.id === rowId ? { ...row, stage: nextStage } : row));

    try {
      if (isSupabaseConfigured) {
        const client = getSupabaseClient();
        const { error } = await client.from('applications').update({ stage: nextStage }).eq('id', rowId);
        if (error) throw error;
      }
      setCourseApplicantRows(nextRows);
      showSaveModal('저장되었습니다.');
    } catch {
      setCourseApplicantLoadWarning('모집전형 상태를 변경하지 못했습니다.');
    }
  };

  const openStudentUploadDialog = () => {
    setStudentExcelFileName('');
    setStudentExcelSheet(null);
    setStudentExcelColumnMap({ name: '', phone: '', email: '__none__' });
    setStudentExcelError(null);
    setStudentExcelSubmitting(false);
    setPendingExcelUploadConfirmation(null);
    setStudentUploadDialogOpen(true);
  };

  const closeStudentUploadDialog = () => {
    setStudentUploadDialogOpen(false);
    setStudentExcelFileName('');
    setStudentExcelSheet(null);
    setStudentExcelColumnMap({ name: '', phone: '', email: '__none__' });
    setStudentExcelError(null);
    setStudentExcelSubmitting(false);
    setPendingExcelUploadConfirmation(null);
  };

  const downloadStudentExcelTemplate = () => {
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([
      ['이름', '전화번호', '이메일'],
      ['홍길동', '010-1234-5678', 'hong@example.com'],
    ]);
    sheet['!cols'] = [{ wch: 18 }, { wch: 18 }, { wch: 28 }];
    XLSX.utils.book_append_sheet(workbook, sheet, '수강생');
    XLSX.writeFile(workbook, 'students_template.xlsx');
    showSaveModal('엑셀 템플릿이 다운로드되었습니다.');
  };

  const downloadCourseApplicantExcel = (rows: CourseApplicantRow[]) => {
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([
      ['이름', '생년월일 및 나이', '전화번호', '이메일', '지원경로', '지원일', '태그', '메모 수', '문자 전송 이력'],
      ...rows.map((row) => {
        const linkedMember =
          (row.linkedMemberId ? courseApplicantLinkedMemberById.get(row.linkedMemberId) ?? null : null) ??
          courseApplicantLinkedMemberByContact.get(`${row.name.trim()}|${row.phone.replace(/[^\d]/g, '')}`) ??
          null;

        return [
          row.name,
          row.age === null ? '-' : `${row.ageLabel} / ${linkedMember?.birthDateLabel || '-'}`,
          row.phone,
          row.email || '-',
          row.referralSource,
          row.appliedAtLabel,
          linkedMember?.tagValue === 'marked' ? 'marked' : '-',
          String(linkedMember?.memos?.length ?? 0),
          row.smsHistoryLabel,
        ];
      }),
    ]);
    sheet['!cols'] = [{ wch: 18 }, { wch: 22 }, { wch: 18 }, { wch: 28 }, { wch: 18 }, { wch: 18 }, { wch: 12 }, { wch: 12 }, { wch: 14 }];
    XLSX.utils.book_append_sheet(workbook, sheet, '지원자');
    XLSX.writeFile(workbook, `${courseDetailCourse?.name ?? 'course'}_applicants.xlsx`);
    showSaveModal('엑셀 파일이 다운로드되었습니다.');
  };

  const downloadCourseStudentExcel = (rows: CourseStudentRow[]) => {
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([
      ['이름', '전화번호', '이메일', '가입여부'],
      ...rows.map((row) => [row.name, row.phone, row.email || '-', row.signupStatus]),
    ]);
    sheet['!cols'] = [{ wch: 18 }, { wch: 18 }, { wch: 28 }, { wch: 12 }];
    XLSX.utils.book_append_sheet(workbook, sheet, '수강생');
    XLSX.writeFile(workbook, `${courseDetailCourse?.name ?? 'course'}_students.xlsx`);
    showSaveModal('엑셀 파일이 다운로드되었습니다.');
  };

  const loadApplicantUserLookup = useCallback(async () => {
    const cached = applicantUserLookupCacheRef.current[currentBrandValue];
    if (cached) return cached;

    const client = getSupabaseClient();
    const { data, error } = await client
      .from('users')
      .select('id,name,email,phone,brand')
      .eq('brand', currentBrandValue);
    if (error) throw error;

    const lookup = {
      byContact: new Map<string, string>(),
      byEmail: new Map<string, string>(),
    };

    (data ?? []).forEach((user) => {
      if (isLockedUserRoleId(String(user.id ?? ''))) return;
      const userBrand = String(user.brand ?? '').toUpperCase();
      if (userBrand !== currentBrandValue) return;

      const name = String(user.name ?? '').trim().toLowerCase();
      const phone = String(user.phone ?? '').replace(/[^\d]/g, '');
      const email = String(user.email ?? '').trim().toLowerCase();
      if (name && phone) {
        lookup.byContact.set(`${currentBrandValue}|${name}|${phone}`, String(user.id));
      }
      if (email) {
        lookup.byEmail.set(`${currentBrandValue}|${email}`, String(user.id));
      }
    });

    applicantUserLookupCacheRef.current[currentBrandValue] = lookup;
    return lookup;
  }, [currentBrandValue]);

  const findExistingApplicantUserId = useCallback(
    async (row: { name: string; phone: string; email: string }): Promise<string | null> => {
      const normalizedName = row.name.trim().toLowerCase();
      const normalizedPhone = row.phone.replace(/[^\d]/g, '');
      const normalizedEmail = row.email.trim().toLowerCase();
      if (!normalizedName || !normalizedPhone) return null;

      const client = getSupabaseClient();
      const { data, error } = await client
        .from('users')
        .select('id,name,email,phone,brand')
        .eq('brand', currentBrandValue);
      if (error) throw error;

      const matchedUser = (data ?? []).find((user) => {
        const userBrand = String(user.brand ?? '').toUpperCase();
        if (userBrand !== currentBrandValue) return false;

        const userName = String(user.name ?? '').trim().toLowerCase();
        const userPhone = String(user.phone ?? '').replace(/[^\d]/g, '');
        const userEmail = String(user.email ?? '').trim().toLowerCase();

        const sameNamePhone = userName === normalizedName && userPhone === normalizedPhone;
        const sameEmail = normalizedEmail ? userEmail === normalizedEmail : false;
        return sameNamePhone || sameEmail;
      });

      return matchedUser ? String(matchedUser.id) : null;
    },
    [currentBrandValue],
  );

  const reloadApplicantUserLookup = useCallback(() => {
    delete applicantUserLookupCacheRef.current[currentBrandValue];
  }, [currentBrandValue]);

  const ensureApplicantUserId = useCallback(
    async (row: { name: string; phone: string; email: string }): Promise<string | null> => {
      const normalizedName = row.name.trim();
      const normalizedPhone = row.phone.trim();
      const normalizedEmail = row.email.trim().toLowerCase();
      if (!normalizedName || !normalizedPhone) return null;

      const lookup = await loadApplicantUserLookup();
      const contactKey = `${currentBrandValue}|${normalizedName.toLowerCase()}|${normalizedPhone.replace(/[^\d]/g, '')}`;
      const emailKey = normalizedEmail ? `${currentBrandValue}|${normalizedEmail}` : '';

      const matchedUserId = (await findExistingApplicantUserId(row)) ?? lookup.byContact.get(contactKey) ?? (emailKey ? lookup.byEmail.get(emailKey) ?? null : null);
      if (matchedUserId) {
        return matchedUserId;
      }

      const client = getSupabaseClient();
      const nextUserId =
        typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
          ? crypto.randomUUID()
          : `applicant-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
      const { error } = await client.from('users').insert(
        {
          id: nextUserId,
          name: normalizedName,
          phone: normalizedPhone,
          email: row.email.trim() || null,
          role: 'USER',
          brand: currentBrandValue,
          organization: null,
          metadata: { sms_consent: false },
          tag: null,
          memos: [],
          company_id: null,
          status: '미가입',
          created_at: new Date().toISOString(),
          updated_at: new Date().toISOString(),
        },
      );
      if (error) {
        const verifiedUserId = await findExistingApplicantUserId(row);
        if (verifiedUserId) {
          reloadApplicantUserLookup();
          return verifiedUserId;
        }
        throw error;
      }

      lookup.byContact.set(contactKey, nextUserId);
      if (emailKey) {
        lookup.byEmail.set(emailKey, nextUserId);
      }
      reloadApplicantUserLookup();

      return nextUserId;
    },
    [currentBrandValue, findExistingApplicantUserId, loadApplicantUserLookup, reloadApplicantUserLookup],
  );

  const findExistingCourseApplication = useCallback(
    (row: { name: string; phone: string; email: string }, targetProgramId: string, targetApplicationType: 'pre' | 'formal') => {
      const normalizedName = row.name.trim().toLowerCase();
      const normalizedPhone = row.phone.replace(/[^\d]/g, '');

      return (
        courseApplicantRows.find((item) => {
          if (item.programId !== targetProgramId) return false;
          if (item.applicationType !== targetApplicationType) return false;
          const sameNamePhone = item.name.trim().toLowerCase() === normalizedName && item.phone.replace(/[^\d]/g, '') === normalizedPhone;
          return sameNamePhone;
        }) ?? null
      );
    },
    [courseApplicantRows],
  );

  const formalApplicantExcelPreview = useMemo<ExcelPreviewRow[]>(() => {
    if (!formalApplicantExcelSheet) return [];

    const contactKeys = new Set<string>();

    return formalApplicantExcelSheet.rows.map((row, index) => {
      const mapped = {
        name: resolveExcelCellValue(row, formalApplicantExcelColumnMap.name),
        phone: resolveExcelCellValue(row, formalApplicantExcelColumnMap.phone),
        email:
          formalApplicantExcelColumnMap.email === '__none__'
            ? ''
            : resolveExcelCellValue(row, formalApplicantExcelColumnMap.email),
      };

      const normalizedName = mapped.name.trim().toLowerCase();
      const normalizedPhone = mapped.phone.replace(/[^\d]/g, '');
      const contactKey = `${currentBrandValue}|${normalizedName}|${normalizedPhone}`;

      let duplicate = '';
      if (!mapped.name || !mapped.phone) {
        duplicate = '필수값 누락';
      } else if (contactKeys.has(contactKey)) {
        duplicate = '업로드 파일 내 중복';
      } else if (
        currentCourseFormalApplicantRows.some((item) => {
          const sameNamePhone = item.name.trim().toLowerCase() === normalizedName && item.phone.replace(/[^\d]/g, '') === normalizedPhone;
          return sameNamePhone;
        })
      ) {
        duplicate = '기존 정식 지원자 중복';
      }

      contactKeys.add(contactKey);

      return {
        rowNumber: index + 2,
        values: row,
        mapped,
        duplicate,
      };
    });
  }, [currentCourseFormalApplicantRows, currentBrandValue, formalApplicantExcelColumnMap, formalApplicantExcelSheet, courseDetailCourse?.id]);

  const studentExcelPreview = useMemo<ExcelPreviewRow[]>(() => {
    if (!studentExcelSheet) return [];

    const contactKeys = new Set<string>();

    return studentExcelSheet.rows.map((row, index) => {
      const mapped = {
        name: resolveExcelCellValue(row, studentExcelColumnMap.name),
        phone: resolveExcelCellValue(row, studentExcelColumnMap.phone),
        email: studentExcelColumnMap.email === '__none__' ? '' : resolveExcelCellValue(row, studentExcelColumnMap.email),
      };

      const normalizedName = mapped.name.trim().toLowerCase();
      const normalizedPhone = mapped.phone.replace(/[^\d]/g, '');
      const contactKey = `${currentBrandValue}|${normalizedName}|${normalizedPhone}`;

      let duplicate = '';
      if (!mapped.name || !mapped.phone) {
        duplicate = '필수값 누락';
      } else if (contactKeys.has(contactKey)) {
        duplicate = '업로드 파일 내 중복';
      }

      contactKeys.add(contactKey);

      return {
        rowNumber: index + 2,
        values: row,
        mapped,
        duplicate,
      };
    });
  }, [currentBrandValue, studentExcelColumnMap, studentExcelSheet]);

  const getApplicantExcelButtonLabel = (selectedCount: number, baseLabel = '엑셀로 전체 다운로드') =>
    selectedCount > 0 ? `선택 엑셀로 다운로드(${selectedCount})` : baseLabel;

  const parseStudentExcel = (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setStudentExcelFileName(file.name);
    setStudentExcelError(null);
    setStudentExcelSheet(null);

    const reader = new FileReader();
    reader.onload = () => {
      try {
        const buffer = reader.result;
        if (!(buffer instanceof ArrayBuffer)) {
          throw new Error('엑셀 파일을 읽지 못했습니다.');
        }

        const workbook = XLSX.read(buffer, { type: 'array' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        if (!sheet) {
          throw new Error('엑셀 시트를 읽을 수 없습니다.');
        }

        const parsedSheet = parseExcelSheet(sheet);
        setStudentExcelSheet(parsedSheet);
        setStudentExcelColumnMap(createDefaultExcelColumnMap(parsedSheet.headers));
      } catch (error) {
        setStudentExcelError(error instanceof Error ? error.message : '엑셀 파일을 읽지 못했습니다.');
      }
    };
    reader.onerror = () => {
      setStudentExcelError('엑셀 파일을 읽지 못했습니다.');
    };
    reader.readAsArrayBuffer(file);
  };

  const submitStudentExcel = async () => {
    if (!courseDetailCourse) return;
    if (!studentExcelPreview.length) {
      setStudentExcelError('업로드할 데이터가 없습니다.');
      return;
    }

    const invalidRow = studentExcelPreview.find((row) => row.duplicate === '필수값 누락');
    if (invalidRow) {
      setStudentExcelError(`"${invalidRow.mapped.name || `행 ${invalidRow.rowNumber}`}" 행을 확인해 주세요. ${invalidRow.duplicate}`);
      return;
    }

    const duplicateRows = studentExcelPreview.filter((row) => isExcelUploadDuplicateReason(row.duplicate));
    const validRows = studentExcelPreview.filter((row) => !isExcelUploadDuplicateReason(row.duplicate));
    if (duplicateRows.length) {
      setPendingExcelUploadConfirmation({
        kind: 'student',
        title: '수강생 업로드',
        duplicates: duplicateRows,
        validRows,
      });
      return;
    }

    await submitStudentExcelRows(validRows);
  };

  const submitStudentExcelRows = async (rowsToUpload: ExcelPreviewRow[]) => {
    if (!courseDetailCourse) return;
    if (!rowsToUpload.length) {
      setStudentExcelError('업로드할 신규 데이터가 없습니다.');
      return;
    }

    const client = getSupabaseClient();
    setStudentExcelSubmitting(true);
    try {
      const payload = await Promise.all(
        rowsToUpload.map(async (row) => {
          const mappedRow = {
            name: row.mapped.name.trim(),
            phone: row.mapped.phone.trim(),
            email: row.mapped.email.trim(),
          };
          const userId = await ensureApplicantUserId(mappedRow);
          const existingApplication = findExistingCourseApplication(mappedRow, courseDetailCourse.id, 'formal');
          const formData = buildExcelFormDataItems(row.values, row.mapped);
          return {
            existingApplicationId: existingApplication?.id ?? null,
            payload: {
              brand: currentBrandValue,
              program_id: courseDetailCourse.id,
              application_type: 'formal',
              name: mappedRow.name,
              phone: mappedRow.phone,
              email: mappedRow.email || null,
              user_id: userId,
              stage: '최종합격',
              form_data: formData,
            },
          };
        }),
      );

      for (const item of payload) {
        if (item.existingApplicationId) {
          const { error } = await client
            .from('applications')
            .update({
              ...item.payload,
              updated_at: new Date().toISOString(),
            })
            .eq('id', item.existingApplicationId);
          if (error) throw error;
          continue;
        }

        const { error } = await client.from('applications').insert(item.payload);
        if (error) throw error;
      }

      closeStudentUploadDialog();
      showSaveModal('수강생 업로드가 완료되었습니다.');
      const result = await loadCourseApplicantManagementRows(workspace, courseDetailCourse.id);
      setCourseApplicantRows(result.rows);
      setCourseApplicantLinkedMembers(result.linkedMembers);
    } catch (error) {
      setStudentExcelError(error instanceof Error ? error.message : '수강생 업로드에 실패했습니다.');
    } finally {
      setStudentExcelSubmitting(false);
    }
  };

  const openFormalApplicantUploadDialog = () => {
    setFormalApplicantExcelFileName('');
    setFormalApplicantExcelSheet(null);
    setFormalApplicantExcelColumnMap({ name: '', phone: '', email: '__none__' });
    setFormalApplicantExcelError(null);
    setFormalApplicantExcelSubmitting(false);
    setPendingExcelUploadConfirmation(null);
    setFormalApplicantUploadDialogOpen(true);
  };

  const closeFormalApplicantUploadDialog = () => {
    setFormalApplicantUploadDialogOpen(false);
    setFormalApplicantExcelFileName('');
    setFormalApplicantExcelSheet(null);
    setFormalApplicantExcelColumnMap({ name: '', phone: '', email: '__none__' });
    setFormalApplicantExcelError(null);
    setFormalApplicantExcelSubmitting(false);
    setPendingExcelUploadConfirmation(null);
  };

  const downloadFormalApplicantExcelTemplate = () => {
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([
      ['이름', '전화번호', '이메일'],
      ['홍길동', '010-1234-5678', 'hong@example.com'],
    ]);
    sheet['!cols'] = [{ wch: 18 }, { wch: 18 }, { wch: 28 }];
    XLSX.utils.book_append_sheet(workbook, sheet, '정식지원자');
    XLSX.writeFile(workbook, 'formal_applicants_template.xlsx');
    showSaveModal('엑셀 템플릿이 다운로드되었습니다.');
  };

  const parseFormalApplicantExcel = (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setFormalApplicantExcelFileName(file.name);
    setFormalApplicantExcelError(null);
    setFormalApplicantExcelSheet(null);

    const reader = new FileReader();
    reader.onload = () => {
      try {
        const buffer = reader.result;
        if (!(buffer instanceof ArrayBuffer)) {
          throw new Error('엑셀 파일을 읽지 못했습니다.');
        }

        const workbook = XLSX.read(buffer, { type: 'array' });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        if (!sheet) {
          throw new Error('엑셀 시트를 읽을 수 없습니다.');
        }

        const parsedSheet = parseExcelSheetWithHeaderRow(sheet);
        setFormalApplicantExcelSheet(parsedSheet);
        setFormalApplicantExcelColumnMap(createDefaultExcelColumnMap(parsedSheet.headers));
      } catch (error) {
        setFormalApplicantExcelError(error instanceof Error ? error.message : '엑셀 파일을 읽지 못했습니다.');
      }
    };
    reader.onerror = () => {
      setFormalApplicantExcelError('엑셀 파일을 읽지 못했습니다.');
    };
    reader.readAsArrayBuffer(file);
  };

  const submitFormalApplicantExcel = async () => {
    if (!courseDetailCourse) return;
    if (!formalApplicantExcelPreview.length) {
      setFormalApplicantExcelError('업로드할 데이터가 없습니다.');
      return;
    }

    const invalidRow = formalApplicantExcelPreview.find((row) => row.duplicate === '필수값 누락');
    if (invalidRow) {
      setFormalApplicantExcelError(`"${invalidRow.mapped.name || `행 ${invalidRow.rowNumber}`}" 행을 확인해 주세요. ${invalidRow.duplicate}`);
      return;
    }

    const duplicateRows = formalApplicantExcelPreview.filter((row) => isExcelUploadDuplicateReason(row.duplicate));
    const validRows = formalApplicantExcelPreview.filter((row) => !isExcelUploadDuplicateReason(row.duplicate));
    if (duplicateRows.length) {
      setPendingExcelUploadConfirmation({
        kind: 'formal',
        title: '정식 지원자 업로드',
        duplicates: duplicateRows,
        validRows,
      });
      return;
    }

    await submitFormalApplicantExcelRows(validRows);
  };

  const submitFormalApplicantExcelRows = async (rowsToUpload: ExcelPreviewRow[]) => {
    if (!courseDetailCourse) return;
    if (!rowsToUpload.length) {
      setFormalApplicantExcelError('업로드할 신규 데이터가 없습니다.');
      return;
    }

    const client = getSupabaseClient();
    setFormalApplicantExcelSubmitting(true);
    try {
      const payload = await Promise.all(
        rowsToUpload.map(async (row) => {
          const mappedRow = {
            name: row.mapped.name.trim(),
            phone: row.mapped.phone.trim(),
            email: row.mapped.email.trim(),
          };

          return {
            brand: currentBrandValue,
            program_id: courseDetailCourse.id,
            application_type: 'formal',
            name: mappedRow.name,
            phone: mappedRow.phone,
            email: mappedRow.email || null,
            user_id: await ensureApplicantUserId(mappedRow),
            stage: '대기',
            form_data: buildExcelFormDataItems(row.values, row.mapped),
          };
        }),
      );

      const { error } = await client.from('applications').insert(payload);
      if (error) throw error;

      closeFormalApplicantUploadDialog();
      showSaveModal('정식 지원자 업로드가 완료되었습니다.');
      setCourseApplicantChip('formal');
      const result = await loadCourseApplicantManagementRows(workspace, courseDetailCourse.id);
      setCourseApplicantRows(result.rows);
      setCourseApplicantLinkedMembers(result.linkedMembers);
    } catch (error) {
      setFormalApplicantExcelError(error instanceof Error ? error.message : '정식 지원자 업로드에 실패했습니다.');
    } finally {
      setFormalApplicantExcelSubmitting(false);
    }
  };

  const confirmDuplicateExcelUpload = async () => {
    if (!pendingExcelUploadConfirmation) return;

    const { kind, validRows } = pendingExcelUploadConfirmation;
    setPendingExcelUploadConfirmation(null);

    if (!validRows.length) {
      if (kind === 'student') {
        setStudentExcelError('중복된 사람을 제외하면 업로드할 신규 데이터가 없습니다.');
      } else {
        setFormalApplicantExcelError('중복된 사람을 제외하면 업로드할 신규 데이터가 없습니다.');
      }
      return;
    }

    if (kind === 'student') {
      await submitStudentExcelRows(validRows);
      return;
    }

    await submitFormalApplicantExcelRows(validRows);
  };

  const confirmBusinessOptionDelete = async () => {
    if (!pendingOptionDelete) return;

    setIsOptionEditorSubmitting(true);

    try {
      await deleteBusinessOption(pendingOptionDelete.type, pendingOptionDelete.label);
      setBusinessOptions((current) =>
        current.filter((option) => !(option.type === pendingOptionDelete.type && option.label === pendingOptionDelete.label)),
      );
      showSaveModal('삭제되었습니다.');
      setPendingOptionDelete(null);
      setOptionEditorError(null);
    } catch (error) {
      setOptionEditorError(error instanceof Error ? error.message : '항목을 삭제하지 못했습니다.');
      setPendingOptionDelete(null);
    } finally {
      setIsOptionEditorSubmitting(false);
    }
  };

  const openCreateDialog = () => {
    if (!isMaster) return;
    setDialogMode('create');
    setEditingBusinessId(null);
    setDraft(emptyDraft);
    setDraftErrors({});
    setIsDialogOpen(true);
  };

  const openEditDialog = (business: BusinessCardRow) => {
    if (!isMaster) return;
    setDialogMode('edit');
    setEditingBusinessId(business.id);
    setDraft({
      name: business.name,
      overview: business.overview,
      targetGroups: business.targetGroups.filter((item): item is BusinessTarget => BUSINESS_TARGET_OPTIONS.includes(item as BusinessTarget)),
      ministries: business.ministries,
      agencies: business.agencies,
      startDate: business.startDate ?? '',
      endDate: business.endDate ?? '',
      budget: business.budget ? formatCurrency(String(business.budget)) : '',
      teams: business.teamLabel === '미지정' ? [] : business.teamLabel.split(', ').filter(Boolean),
    });
    setDraftErrors({});
    setOpenMenuBusinessId(null);
    setIsDialogOpen(true);
  };

  const closeDialog = () => {
    setIsDialogOpen(false);
    setEditingBusinessId(null);
    setDraft(emptyDraft);
    setDraftErrors({});
    setIsSubmitting(false);
  };

  const updateDraftDates = (field: 'startDate' | 'endDate', nextValue: string) => {
    setDraft((current) => {
      const nextDraft = { ...current, [field]: nextValue };
      const parsedStartDate = nextDraft.startDate ? parseDateValue(nextDraft.startDate) : null;
      const parsedEndDate = nextDraft.endDate ? parseDateValue(nextDraft.endDate) : null;

      setDraftErrors((currentErrors) => {
        const nextErrors = { ...currentErrors };

        if (nextDraft.startDate && !parsedStartDate) {
          nextErrors.startDate = '올바른 시작일을 선택해 주세요.';
        } else if (nextErrors.startDate === '올바른 시작일을 선택해 주세요.' || nextErrors.startDate === '시작일이 종료일보다 늦을 수 없습니다.') {
          delete nextErrors.startDate;
        }

        if (nextDraft.endDate && !parsedEndDate) {
          nextErrors.endDate = '올바른 종료일을 선택해 주세요.';
        } else if (nextErrors.endDate === '올바른 종료일을 선택해 주세요.' || nextErrors.endDate === '종료일은 시작일보다 빠를 수 없습니다.') {
          delete nextErrors.endDate;
        }

        if (parsedStartDate && parsedEndDate && parsedStartDate.getTime() > parsedEndDate.getTime()) {
          nextErrors.startDate = '시작일이 종료일보다 늦을 수 없습니다.';
          nextErrors.endDate = '종료일은 시작일보다 빠를 수 없습니다.';
        } else {
          if (nextErrors.startDate === '시작일이 종료일보다 늦을 수 없습니다.') {
            delete nextErrors.startDate;
          }
          if (nextErrors.endDate === '종료일은 시작일보다 빠를 수 없습니다.') {
            delete nextErrors.endDate;
          }
        }

        return nextErrors;
      });

      return nextDraft;
    });
  };

  const validateDraft = () => {
    const nextErrors: Partial<Record<BusinessDraftErrorKey, string>> = {};
    const parsedStartDate = draft.startDate ? parseDateValue(draft.startDate) : null;
    const parsedEndDate = draft.endDate ? parseDateValue(draft.endDate) : null;
    const normalizedDraftName = normalizeBusinessName(draft.name);
    const hasDuplicateBusinessName = businesses.some((business) => {
      if (dialogMode === 'edit' && business.id === editingBusinessId) return false;
      return normalizeBusinessName(business.name) === normalizedDraftName;
    });

    if (!draft.name.trim()) nextErrors.name = '사업명을 입력해 주세요.';
    else if (hasDuplicateBusinessName) nextErrors.name = '같은 사업명이 이미 등록되어 있습니다.';
    if (!draft.targetGroups.length) nextErrors.targetGroups = '교육 대상을 1개 이상 선택해 주세요.';
    if (!draft.ministries.length) nextErrors.ministry = '주무부처를 1개 이상 선택해 주세요.';
    if (!draft.agencies.length) nextErrors.agency = '전담기관을 1개 이상 선택해 주세요.';
    if (!draft.startDate) nextErrors.startDate = '시작일을 선택해 주세요.';
    if (!draft.endDate) nextErrors.endDate = '종료일을 선택해 주세요.';
    if (!draft.teams.length) nextErrors.team = '담당팀을 1개 이상 선택해 주세요.';

    if (draft.startDate && !parsedStartDate) {
      nextErrors.startDate = '올바른 시작일을 선택해 주세요.';
    }

    if (draft.endDate && !parsedEndDate) {
      nextErrors.endDate = '올바른 종료일을 선택해 주세요.';
    }

    const budgetDigits = draft.budget.replace(/[^\d]/g, '');
    if (!budgetDigits) {
      nextErrors.budget = '사업비를 입력해 주세요.';
    }

    if (
      parsedStartDate &&
      parsedEndDate &&
      parsedStartDate.getTime() > parsedEndDate.getTime()
    ) {
      nextErrors.startDate = '시작일이 종료일보다 늦을 수 없습니다.';
      nextErrors.endDate = '종료일은 시작일보다 빠를 수 없습니다.';
    }

    setDraftErrors(nextErrors);
    return Object.keys(nextErrors).length === 0;
  };

  const submitDialog = async () => {
    if (!isMaster) return;
    if (!validateDraft()) return;

    setIsSubmitting(true);

    const managerIds = collectUnique(
      managerRecords
        .filter((manager) => draft.teams.includes(manager.organization ?? ''))
        .map((manager) => manager.id),
    );

    if (!managerIds.length) {
      setDraftErrors((current) => ({ ...current, team: '선택한 담당팀에 연결된 운영 계정을 찾지 못했습니다.' }));
      setIsSubmitting(false);
      return;
    }

    const payload = {
      brand: currentBrandValue,
      name: draft.name.trim(),
      overview: draft.overview.trim(),
      ministries: draft.ministries,
      agencies: draft.agencies,
      startDate: draft.startDate || null,
      endDate: draft.endDate || null,
      budget: Number(draft.budget.replace(/[^\d]/g, '')) || null,
      managerIds,
      targetGroups: draft.targetGroups,
      authorId: currentUser?.id ?? null,
    };

    try {
      if (dialogMode === 'edit' && editingBusinessId) {
        const updated = await updateBusinessRecord(editingBusinessId, payload);
        setBusinesses((current) => current.map((business) => (business.id === editingBusinessId ? updated : business)));
        showSaveModal('저장되었습니다.');
      } else {
        const created = await createBusinessRecord(payload);
        setBusinesses((current) => [created, ...current]);
        showSaveModal('등록되었습니다.');
      }

      if (draft.startDate) {
        setSelectedYear(new Date(draft.startDate).getFullYear());
      }
      closeDialog();
    } catch (error) {
      setLoadWarning(
        error instanceof Error
          ? error.message
          : dialogMode === 'edit'
            ? '사업 정보를 수정하지 못했습니다.'
            : '사업을 등록하지 못했습니다.',
      );
      setIsSubmitting(false);
    }
  };

  const durationLabel = formatDurationSummary(draft.startDate, draft.endDate);

  const confirmDeleteBusiness = async () => {
    if (!deletingBusinessId) return;

    const previousBusinesses = businesses;
    setBusinesses((current) => current.filter((business) => business.id !== deletingBusinessId));

    try {
      await deleteBusinessRecord(deletingBusinessId);
      showSaveModal('삭제되었습니다.');
      setDeletingBusinessId(null);
      setOpenMenuBusinessId(null);
    } catch {
      setBusinesses(previousBusinesses);
      setLoadWarning('사업을 삭제하지 못했습니다.');
      setDeletingBusinessId(null);
    }
  };

  const openMemoPopover = (businessId: string) => {
    clearMemoHideTimer();
    setActiveMemoBusinessId((current) => (current === businessId ? null : businessId));
    setMemoDialogBusinessId(null);
    setMemoEditTargetId(null);
    setMemoDraft('');
    if (activeMemoBusinessId !== businessId) {
      window.requestAnimationFrame(() => updateMemoPopoverPosition(businessId));
    }
  };

  const closeMemoPopover = () => {
    clearMemoHideTimer();
    setActiveMemoBusinessId(null);
    setMemoEditTargetId(null);
    setMemoDraft('');
  };

  const scheduleMemoPopoverClose = () => {
    clearMemoHideTimer();
    memoHideTimerRef.current = window.setTimeout(() => {
      setActiveMemoBusinessId((current) => (current ? null : current));
    }, 140);
  };

  const openMemoDialog = (businessId: string, memo?: BusinessMemoRecord) => {
    setActiveMemoBusinessId(null);
    setMemoDialogBusinessId(businessId);
    setMemoEditTargetId(memo?.id ?? null);
    setMemoDraft(memo?.content ?? '');
  };

  const closeMemoDialog = () => {
    setMemoDialogBusinessId(null);
    setMemoEditTargetId(null);
    setMemoDraft('');
  };

  const buildCourseDraftFromCourse = (business: BusinessCardRow, course?: BusinessCardCourse | null): BusinessCourseDraft => {
    if (!course) {
      return {
        ...emptyCourseDraft,
        targetGroups: business.targetGroups,
        managerIds: business.managerIds,
      };
    }

    return updateCourseFeePreview({
      name: course.name,
      targetGroups: [...course.targetGroups],
      jobFields: [...course.jobFields],
      studentCount: course.studentCount !== null ? formatCurrency(String(course.studentCount)) : '',
      goalCount: course.goalCount !== null ? formatCurrency(String(course.goalCount)) : '',
      goalMultiplier: course.goalMultiplier !== null ? String(course.goalMultiplier) : '',
      cumulativeStudentCount: course.cumulativeStudentCount !== null ? formatCurrency(String(course.cumulativeStudentCount)) : '',
      googleDriveLink: course.googleDriveLink,
      feeMode: course.feeMode,
      baseFee: course.baseFee !== null ? formatCurrency(String(course.baseFee)) : '',
      discountRate: course.discountRate !== null ? String(course.discountRate) : '',
      finalFee: course.finalFee !== null ? formatCurrency(String(course.finalFee)) : '',
      homepagePublic: course.homepagePublic,
      registrationStartDate: ensureDateTimeValue(course.registrationStartDate, '00:00'),
      registrationEndDate: ensureDateTimeValue(course.registrationEndDate, '23:59'),
      preregistrationEnabled: course.preregistrationEnabled,
      preregistrationStartDate: ensureDateTimeValue(course.preregistrationStartDate, '00:00'),
      preregistrationEndDate: ensureDateTimeValue(course.preregistrationEndDate, '23:59'),
      totalStartDate: course.totalStartDate,
      totalEndDate: course.totalEndDate,
      totalPeriodFlexible: course.totalPeriodFlexible,
      registrationLink: course.registrationLink,
      preregistrationLink: course.preregistrationLink,
      managerIds: [...course.managerIds],
      partnerCompanies: [...course.partnerCompanies],
      mentorNames: [...course.mentorNames],
      instructorNames: [...course.instructorNames],
      stages: course.stages ?? { ...DEFAULT_COURSE_STAGES },
      // 상세 화면에서 편집할 수 있도록 현재 값들을 그대로 채운다.
    });
  };

  const openCourseDialog = (businessId: string, course?: BusinessCardCourse | null) => {
    const business = visibleBusinesses.find((row) => row.id === businessId);
    if (!business) return;

    setCourseDialogBusinessId(businessId);
    setCourseDialogMode(course ? 'edit' : 'create');
    setCourseDialogEditingCourseId(course?.id ?? null);
    setCourseDraft(buildCourseDraftFromCourse(business, course));
    setCourseDraftErrors({});
    setIsCourseDialogOpen(true);
  };

  const closeCourseDialog = () => {
    setIsCourseDialogOpen(false);
    setCourseDialogBusinessId(null);
    setCourseDialogMode('create');
    setCourseDialogEditingCourseId(null);
    setCourseDraft(emptyCourseDraft);
    setCourseDraftErrors({});
    setIsCourseSubmitting(false);
  };

  const updateCourseFeePreview = (nextDraft: BusinessCourseDraft) => {
    if (nextDraft.feeMode === 'free') {
      return { ...nextDraft, finalFee: '0' };
    }

    const baseFeeDigits = nextDraft.baseFee.replace(/[^\d]/g, '');
    const discountRateValue = Number(nextDraft.discountRate.replace(/[^\d.]/g, ''));
    if (!baseFeeDigits || !Number.isFinite(discountRateValue)) {
      return { ...nextDraft, finalFee: '' };
    }

    const baseFee = Number(baseFeeDigits);
    const safeDiscount = Math.min(Math.max(discountRateValue, 0), 100);
    const finalFee = Math.max(0, Math.round(baseFee * (1 - safeDiscount / 100)));
    return { ...nextDraft, finalFee: formatCurrency(String(finalFee)) };
  };

  const buildCoursePayload = (business: BusinessCardRow, draftValue: BusinessCourseDraft): BusinessCardCourse => {
    const studentCount = parseIntegerOrNull(draftValue.studentCount);
    const goalCount = parseIntegerOrNull(draftValue.goalCount);
    const baseFee = parseIntegerOrNull(draftValue.baseFee);
    const discountRate = parseDecimalOrNull(draftValue.discountRate);
    const finalFee = draftValue.feeMode === 'free' ? 0 : parseIntegerOrNull(draftValue.finalFee);

    return {
      id:
        typeof crypto !== 'undefined' && 'randomUUID' in crypto
          ? crypto.randomUUID()
          : `business-course-${Date.now()}`,
      businessId: business.id,
      businessName: business.name,
      name: draftValue.name.trim(),
      slug: createProgramSlug(draftValue.name.trim()),
      detailLink: '',
      thumbnail: '',
      targetGroups: [...draftValue.targetGroups],
      jobFields: [...draftValue.jobFields],
      studentCount,
      goalCount,
      goalMultiplier: parseDecimalOrNull(draftValue.goalMultiplier),
      cumulativeStudentCount: isInsideOutBrand ? parseIntegerOrNull(draftValue.cumulativeStudentCount) : null,
      googleDriveLink: draftValue.googleDriveLink.trim(),
      feeMode: draftValue.feeMode,
      baseFee,
      discountRate,
      finalFee,
      homepagePublic: draftValue.homepagePublic,
      registrationStartDate: draftValue.registrationStartDate,
      registrationEndDate: draftValue.registrationEndDate,
      preregistrationEnabled: draftValue.preregistrationEnabled,
      preregistrationStartDate: draftValue.preregistrationEnabled ? draftValue.preregistrationStartDate : '',
      preregistrationEndDate: draftValue.preregistrationEnabled ? draftValue.preregistrationEndDate : '',
      totalStartDate: draftValue.totalPeriodFlexible ? '' : draftValue.totalStartDate,
      totalEndDate: draftValue.totalPeriodFlexible ? '' : draftValue.totalEndDate,
      totalPeriodFlexible: draftValue.totalPeriodFlexible,
      registrationLink: draftValue.registrationLink.trim(),
      preregistrationLink: draftValue.preregistrationEnabled ? draftValue.preregistrationLink.trim() : '',
      managerIds: [...draftValue.managerIds],
      partnerCompanies: [...draftValue.partnerCompanies],
      mentorNames: [...draftValue.mentorNames],
      instructorNames: [...draftValue.instructorNames],
      stages: { ...draftValue.stages },
      currentRecruitCount: 0,
      todayRecruitIncrease: 0,
      recruitmentHistory: [],
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString(),
      recruitmentUpdatedAt: new Date().toISOString(),
      recruitmentUpdatedBy: currentUser?.name ?? '운영자',
      targetGroup: draftValue.targetGroups[0] ?? '',
      period: draftValue.totalPeriodFlexible ? '미정/상시' : formatCoursePeriod(draftValue.totalStartDate, draftValue.totalEndDate),
      status: getCourseStatusLabel(draftValue.registrationStartDate, draftValue.registrationEndDate),
    };
  };

  const buildProgramInput = (business: BusinessCardRow, draftValue: BusinessCourseDraft, nextCourse: BusinessCardCourse) => ({
    brand: currentBrandValue,
    businessId: business.id,
    title: nextCourse.name,
    slug: nextCourse.slug || createProgramSlug(nextCourse.name),
    detailLink: nextCourse.detailLink.trim() || null,
    recruitStartDate: toTimestampString(draftValue.registrationStartDate),
    recruitEndDate: toTimestampString(draftValue.registrationEndDate),
    startDate: draftValue.totalPeriodFlexible ? null : toTimestampString(draftValue.totalStartDate),
    endDate: draftValue.totalPeriodFlexible ? null : toTimestampString(draftValue.totalEndDate),
    cumulativeStudents: isInsideOutBrand && draftValue.cumulativeStudentCount.trim() ? draftValue.cumulativeStudentCount.replace(/[^\d]/g, '') : null,
    applyLink: draftValue.registrationLink.trim() || null,
    isHidden: draftValue.homepagePublic === 'private',
    managerIds: [...draftValue.managerIds],
    createdBy: currentUser?.id ?? null,
    target: [...draftValue.targetGroups],
    preRecruitStartDate: draftValue.preregistrationEnabled ? toDateString(draftValue.preregistrationStartDate) : null,
    preRecruitEndDate: draftValue.preregistrationEnabled ? toDateString(draftValue.preregistrationEndDate) : null,
    preApplyLink: draftValue.preregistrationEnabled ? draftValue.preregistrationLink.trim() || null : null,
    discountRate: draftValue.feeMode === 'paid' ? parseDecimalOrNull(draftValue.discountRate) ?? 0 : 100,
    originalPrice: draftValue.feeMode === 'paid' ? parseIntegerOrNull(draftValue.baseFee) : null,
    price: draftValue.feeMode === 'paid' ? parseIntegerOrNull(draftValue.finalFee) : 0,
    job: draftValue.jobFields.join(', '),
    traineeCount: parseIntegerOrNull(draftValue.studentCount),
    traineeTarget: parseIntegerOrNull(draftValue.goalCount),
    driveLink: draftValue.googleDriveLink.trim() || null,
    thumbnail: nextCourse.thumbnail.trim() || null,
    companyIds: [],
    isDraft: false,
    isArchived: false,
    stages: nextCourse.stages ?? { ...DEFAULT_COURSE_STAGES },
  });

  const buildProgramInputFromCourse = (business: BusinessCardRow, course: BusinessCardCourse) => ({
    brand: currentBrandValue,
    businessId: business.id,
    title: course.name,
    slug: course.slug || createProgramSlug(course.name),
    detailLink: course.detailLink.trim() || null,
    recruitStartDate: toTimestampString(course.registrationStartDate),
    recruitEndDate: toTimestampString(course.registrationEndDate),
    startDate: course.totalPeriodFlexible ? null : toTimestampString(course.totalStartDate),
    endDate: course.totalPeriodFlexible ? null : toTimestampString(course.totalEndDate),
    cumulativeStudents: isInsideOutBrand && course.cumulativeStudentCount !== null ? String(course.cumulativeStudentCount) : null,
    applyLink: course.registrationLink.trim() || null,
    isHidden: course.homepagePublic === 'private',
    managerIds: [...course.managerIds],
    createdBy: currentUser?.id ?? null,
    target: [...course.targetGroups],
    preRecruitStartDate: course.preregistrationEnabled ? toDateString(course.preregistrationStartDate) : null,
    preRecruitEndDate: course.preregistrationEnabled ? toDateString(course.preregistrationEndDate) : null,
    preApplyLink: course.preregistrationEnabled ? course.preregistrationLink.trim() || null : null,
    discountRate: course.feeMode === 'paid' ? course.discountRate ?? 0 : 100,
    originalPrice: course.feeMode === 'paid' ? course.baseFee : null,
    price: course.feeMode === 'paid' ? course.finalFee : 0,
    job: course.jobFields.join(', '),
    traineeCount: course.studentCount,
    traineeTarget: course.goalCount,
    driveLink: course.googleDriveLink.trim() || null,
    thumbnail: course.thumbnail.trim() || null,
    companyIds: [],
    isDraft: false,
    isArchived: false,
    stages: course.stages ?? { ...DEFAULT_COURSE_STAGES },
  });

  const validateCourseDraft = () => {
    if (!courseDialogBusinessId) return false;

    const nextErrors: Partial<Record<BusinessCourseDraftErrorKey, string>> = {};
    const business = visibleBusinesses.find((row) => row.id === courseDialogBusinessId);
    if (!business) return false;
    const registrationPeriodError = getCourseDateRangeError('정식 모집 기간', courseDraft.registrationStartDate, courseDraft.registrationEndDate);
    const preregistrationPeriodError = courseDraft.preregistrationEnabled
      ? getCourseDateRangeError('사전 모집 기간', courseDraft.preregistrationStartDate, courseDraft.preregistrationEndDate)
      : '';
    const registrationOverlapError = courseDraft.preregistrationEnabled
      ? getCourseDateRangeOverlapError(
          '정식 모집 기간',
          courseDraft.registrationStartDate,
          courseDraft.registrationEndDate,
          '사전 모집 기간',
          courseDraft.preregistrationStartDate,
          courseDraft.preregistrationEndDate,
        )
      : '';
    const totalPeriodError = courseDraft.totalPeriodFlexible ? '' : getCourseDateRangeError('총 교육기간', courseDraft.totalStartDate, courseDraft.totalEndDate);

    if (!courseDraft.name.trim()) nextErrors.name = '과정명을 입력해 주세요.';
    else if (courseNameDuplicateError) nextErrors.name = courseNameDuplicateError;
    if (!courseDraft.targetGroups.length) nextErrors.targetGroups = '교육 대상을 1개 이상 선택해 주세요.';
    if (!courseDraft.jobFields.length) nextErrors.jobFields = '직무 분야를 1개 이상 선택해 주세요.';
    if (!courseDraft.studentCount.trim() || !parseIntegerOrNull(courseDraft.studentCount)) nextErrors.studentCount = '교육 인원을 입력해 주세요.';
    if (!courseDraft.goalCount.trim() || !parseIntegerOrNull(courseDraft.goalCount)) nextErrors.goalCount = '모집 목표 인원을 입력해 주세요.';
    if (!courseDraft.managerIds.length) nextErrors.managerIds = '운영 담당자를 1명 이상 선택해 주세요.';
    if (!courseDraft.registrationStartDate || !courseDraft.registrationEndDate) {
      nextErrors.registrationPeriod = '정식 모집 기간을 입력해 주세요.';
    } else if (registrationPeriodError) {
      nextErrors.registrationPeriod = registrationPeriodError;
    }

    if (courseDraft.preregistrationEnabled) {
      if (!courseDraft.preregistrationStartDate || !courseDraft.preregistrationEndDate) {
        nextErrors.preregistrationPeriod = '사전 모집 기간을 입력해 주세요.';
      } else if (preregistrationPeriodError) {
        nextErrors.preregistrationPeriod = preregistrationPeriodError;
      }
    }

    if (registrationOverlapError) {
      nextErrors.registrationPeriod = registrationOverlapError;
      if (courseDraft.preregistrationEnabled) {
        nextErrors.preregistrationPeriod = registrationOverlapError;
      }
    }

    if (!courseDraft.totalPeriodFlexible && courseDraft.totalStartDate && courseDraft.totalEndDate && totalPeriodError) {
      nextErrors.totalPeriod = totalPeriodError;
    }

    if (courseDraft.feeMode === 'paid') {
      if (!courseDraft.baseFee.trim() || !parseIntegerOrNull(courseDraft.baseFee)) {
        nextErrors.fee = '교육비를 입력해 주세요.';
      } else if (courseDraft.discountRate.trim() && parseDecimalOrNull(courseDraft.discountRate) === null) {
        nextErrors.fee = '할인율을 확인해 주세요.';
      }
    }

    if (!courseDraft.homepagePublic) {
      nextErrors.publicStatus = '공개 여부를 선택해 주세요.';
    }

    setCourseDraftErrors(nextErrors);
    return Object.keys(nextErrors).length === 0;
  };

  const submitCourseDialog = async () => {
    if (!courseDialogBusinessId) return;
    if (!validateCourseDraft()) return;

    const business = visibleBusinesses.find((row) => row.id === courseDialogBusinessId);
    if (!business) return;

    setIsCourseSubmitting(true);

    const nextCourse = buildCoursePayload(business, updateCourseFeePreview(courseDraft));
    try {
      if (isSupabaseConfigured) {
        const savedProgram =
          courseDialogMode === 'edit' && courseDialogEditingCourseId
            ? await updateProgramRecord(courseDialogEditingCourseId, buildProgramInput(business, courseDraft, nextCourse))
            : await createProgramRecord(buildProgramInput(business, courseDraft, nextCourse));
        const savedCourse = mapProgramRecordToCourse(savedProgram, business.name);
        if (!savedCourse) {
          throw new Error('저장된 교육과정을 읽을 수 없습니다.');
        }

        setCoursesByBusinessId((current) => {
          const previousCourses = current[courseDialogBusinessId] ?? [];
          const nextCourses =
            courseDialogMode === 'edit' && courseDialogEditingCourseId
              ? previousCourses.map((course) => (course.id === savedCourse.id ? { ...course, ...savedCourse } : course))
              : [savedCourse, ...previousCourses];
          return {
            ...current,
            [courseDialogBusinessId]: nextCourses,
          };
        });
      } else {
        const previousCourses = coursesByBusinessId[courseDialogBusinessId] ?? getMockBusinessCourses(courseDialogBusinessId);
        const nextCourses =
          courseDialogMode === 'edit' && courseDialogEditingCourseId
            ? previousCourses.map((course) => (course.id === courseDialogEditingCourseId ? { ...course, ...nextCourse, id: course.id, createdAt: course.createdAt } : course))
            : [nextCourse, ...previousCourses];

        setCoursesByBusinessId((current) => ({
          ...current,
          [courseDialogBusinessId]: nextCourses,
        }));
      }

      showSaveModal(courseDialogMode === 'edit' ? '수정되었습니다.' : '등록되었습니다.');
      closeCourseDialog();
    } catch {
      setLoadWarning('교육과정을 등록하지 못했습니다.');
    } finally {
      setIsCourseSubmitting(false);
    }
  };

  const openCourseDetail = (businessId: string, courseId: string) => {
    const business = visibleBusinesses.find((row) => row.id === businessId);
    const course = business?.courses.find((item) => item.id === courseId);
    if (!business || !course) return;
    setOpenCourseMenuKey(null);
    if (onOpenCourseDetailTab) {
      onOpenCourseDetailTab(businessId, courseId, course.name);
      return;
    }
    setCourseDetailTarget({ businessId, courseId });
    setCourseDetailTab('basic');
  };

  const closeCourseDetail = () => {
    setCourseDetailTarget(null);
    setCourseDetailTab('basic');
  };

  const openCourseEdit = (businessId: string, courseId: string) => {
    const business = visibleBusinesses.find((row) => row.id === businessId);
    const course = business?.courses.find((item) => item.id === courseId);
    if (!business || !course) return;

    setOpenCourseMenuKey(null);
    closeCourseDetail();
    openCourseDialog(businessId, course);
  };

  const requestCourseDelete = (businessId: string, courseId: string) => {
    const business = visibleBusinesses.find((row) => row.id === businessId);
    const course = business?.courses.find((item) => item.id === courseId);
    if (!business || !course) return;

    setOpenCourseMenuKey(null);
    closeCourseDetail();
    setPendingCourseDelete({
      businessId,
      courseId,
      label: course.name,
    });
  };

  const confirmDeleteCourse = async () => {
    if (!pendingCourseDelete) return;

    const { businessId, courseId } = pendingCourseDelete;
    try {
      if (isSupabaseConfigured) {
        await deleteProgramRecord(courseId);
      }
      const previousCourses = coursesByBusinessId[businessId] ?? (!isSupabaseConfigured ? getMockBusinessCourses(businessId) : []);
      const nextCourses = previousCourses.filter((course) => course.id !== courseId);

      setCoursesByBusinessId((current) => ({
        ...current,
        [businessId]: nextCourses,
      }));
      showSaveModal('삭제되었습니다.');
      setPendingCourseDelete(null);
    } catch {
      setLoadWarning('교육과정을 삭제하지 못했습니다.');
      setPendingCourseDelete(null);
    }
  };

  const handleCourseMemoDraftChange = (courseId: string, nextValue: string) => {
    setCourseMemoDraftByCourseId((current) => ({
      ...current,
      [courseId]: nextValue,
    }));
  };

  const handleEditCourseMemo = (courseId: string, memo: CourseMemoEntry) => {
    setCourseMemoDraftByCourseId((current) => ({
      ...current,
      [courseId]: memo.memo,
    }));
    setActiveCourseMemoEditTarget({ courseId, memoId: memo.id });
  };

  const handleDeleteCourseMemo = (courseId: string, memoId: string) => {
    setCourseMemosByCourseId((current) => ({
      ...current,
      [courseId]: (current[courseId] ?? []).filter((memo) => memo.id !== memoId),
    }));
    if (activeCourseMemoEditTarget?.courseId === courseId && activeCourseMemoEditTarget.memoId === memoId) {
      setActiveCourseMemoEditTarget(null);
      setCourseMemoDraftByCourseId((current) => ({
        ...current,
        [courseId]: '',
      }));
    }
  };

  const handleSaveCourseMemo = (courseId: string) => {
    const nextMemoText = (courseMemoDraftByCourseId[courseId] ?? '').trim();
    if (!nextMemoText) return;

    const editTarget = activeCourseMemoEditTarget?.courseId === courseId ? activeCourseMemoEditTarget : null;
    if (editTarget) {
      setCourseMemosByCourseId((current) => ({
        ...current,
        [courseId]: (current[courseId] ?? []).map((memo) => (memo.id === editTarget.memoId ? { ...memo, memo: nextMemoText, date: formatMemoDateLabel(new Date().toISOString()) } : memo)),
      }));
      setActiveCourseMemoEditTarget(null);
    } else {
      const nextMemo: CourseMemoEntry = {
        id:
          typeof crypto !== 'undefined' && 'randomUUID' in crypto
            ? crypto.randomUUID()
            : `course-memo-${Date.now()}`,
        date: formatMemoDateLabel(new Date().toISOString()),
        author: currentUser?.name ?? '운영자',
        memo: nextMemoText,
        isMine: true,
      };
      setCourseMemosByCourseId((current) => ({
        ...current,
        [courseId]: [nextMemo, ...(current[courseId] ?? [])],
      }));
    }

    setCourseMemoDraftByCourseId((current) => ({
      ...current,
      [courseId]: '',
    }));
    showSaveModal(editTarget ? '저장되었습니다.' : '등록되었습니다.');
  };

  const openCourseRecruitmentDialog = () => {
    if (!courseDetailCourse) return;
    setCourseRecruitmentAddDraft({
      serviceDate: formatDateValue(new Date()),
      addCount: '1',
    });
    setCourseRecruitmentAddError(null);
    setIsCourseRecruitmentDialogOpen(true);
  };

  const closeCourseRecruitmentDialog = () => {
    setIsCourseRecruitmentDialogOpen(false);
    setCourseRecruitmentAddError(null);
  };

  const saveCourseRecruitmentEntry = async () => {
    if (!courseDetailBusiness || !courseDetailCourse) return;

    const serviceDate = courseRecruitmentAddDraft.serviceDate;
    const addCount = parseIntegerOrNull(courseRecruitmentAddDraft.addCount);

    if (!serviceDate) {
      setCourseRecruitmentAddError('날짜를 선택해 주세요.');
      return;
    }

    if (addCount === null) {
      setCourseRecruitmentAddError('추가 인원을 입력해 주세요.');
      return;
    }

    const history = courseDetailCourse.recruitmentHistory ?? [];
    const currentRecruitCount = history.length ? history[0].resultingCount : courseDetailCourse.currentRecruitCount;
    const nextRecruitCount = Math.max(0, currentRecruitCount + addCount);
    const timestamp = new Date().toISOString();
    const nextEntry: CourseRecruitmentHistoryEntry = {
      id:
        typeof crypto !== 'undefined' && 'randomUUID' in crypto
          ? crypto.randomUUID()
          : `course-recruitment-${Date.now()}`,
      courseId: courseDetailCourse.id,
      serviceDate,
      updatedAt: timestamp,
      author: currentUser?.name ?? '운영자',
      addCount,
      resultingCount: nextRecruitCount,
    };
    const nextCourse: BusinessCardCourse = {
      ...courseDetailCourse,
      currentRecruitCount: nextRecruitCount,
      todayRecruitIncrease: addCount,
      recruitmentHistory: [nextEntry, ...history],
      updatedAt: timestamp,
      recruitmentUpdatedAt: timestamp,
      recruitmentUpdatedBy: currentUser?.name ?? '운영자',
    };

    try {
      if (isSupabaseConfigured) {
        await updateProgramRecord(courseDetailCourse.id, buildProgramInputFromCourse(courseDetailBusiness, nextCourse));
      }

      setCoursesByBusinessId((current) => ({
        ...current,
        [courseDetailBusiness.id]: (current[courseDetailBusiness.id] ?? []).map((course) => (course.id === nextCourse.id ? nextCourse : course)),
      }));
      setCourseRecruitmentError(null);
      setIsCourseRecruitmentDialogOpen(false);
      showSaveModal('등록되었습니다.');
    } catch {
      setCourseRecruitmentError('모집 현황을 저장하지 못했습니다.');
      setCourseRecruitmentAddError('모집 현황을 저장하지 못했습니다.');
    }
  };

  const saveCourseBasicInfo = async () => {
    if (!courseDetailBusiness || !courseDetailCourse) return;

    if (!courseBasicDraft.name.trim()) {
      setCourseBasicError('과정명을 입력해 주세요.');
      return;
    }
    if (!courseBasicDraft.targetGroups.length) {
      setCourseBasicError('교육 대상을 1개 이상 선택해 주세요.');
      return;
    }
    if (!courseBasicDraft.jobFields.length) {
      setCourseBasicError('직무 분야를 1개 이상 선택해 주세요.');
      return;
    }

    const studentCount = parseIntegerOrNull(courseBasicDraft.studentCount);
    const goalCount = parseIntegerOrNull(courseBasicDraft.goalCount);
    if (studentCount === null) {
      setCourseBasicError('교육 인원을 입력해 주세요.');
      return;
    }
    if (goalCount === null) {
      setCourseBasicError('모집 목표 인원을 입력해 주세요.');
      return;
    }

    const timestamp = new Date().toISOString();
    const nextCourse: BusinessCardCourse = {
      ...courseDetailCourse,
      name: courseBasicDraft.name.trim(),
      slug: courseBasicDraft.slug.trim() || createProgramSlug(courseBasicDraft.name.trim()),
      detailLink: courseBasicDraft.detailLink.trim(),
      thumbnail: courseBasicDraft.thumbnail.trim(),
      targetGroups: [...courseBasicDraft.targetGroups],
      jobFields: [...courseBasicDraft.jobFields],
      studentCount,
      goalCount,
      googleDriveLink: courseBasicDraft.googleDriveLink.trim(),
      homepagePublic: courseBasicDraft.homepagePublic,
      feeMode: courseBasicDraft.feeMode,
      baseFee: courseBasicDraft.feeMode === 'paid' ? parseIntegerOrNull(courseBasicDraft.baseFee) : null,
      discountRate: courseBasicDraft.feeMode === 'paid' ? parseDecimalOrNull(courseBasicDraft.discountRate) : null,
      finalFee: courseBasicDraft.feeMode === 'paid' ? parseIntegerOrNull(courseBasicDraft.finalFee) : 0,
      registrationStartDate: courseBasicDraft.registrationStartDate,
      registrationEndDate: courseBasicDraft.registrationEndDate,
      registrationLink: courseBasicDraft.registrationLink.trim(),
      preregistrationEnabled: courseBasicDraft.preregistrationEnabled,
      preregistrationStartDate: courseBasicDraft.preregistrationEnabled ? courseBasicDraft.preregistrationStartDate : '',
      preregistrationEndDate: courseBasicDraft.preregistrationEnabled ? courseBasicDraft.preregistrationEndDate : '',
      preregistrationLink: courseBasicDraft.preregistrationEnabled ? courseBasicDraft.preregistrationLink.trim() : '',
      totalPeriodFlexible: courseBasicDraft.totalPeriodFlexible,
      totalStartDate: courseBasicDraft.totalPeriodFlexible ? '' : courseBasicDraft.totalStartDate,
      totalEndDate: courseBasicDraft.totalPeriodFlexible ? '' : courseBasicDraft.totalEndDate,
      cumulativeStudentCount: isInsideOutBrand ? parseIntegerOrNull(courseBasicDraft.cumulativeStudentCount) : courseDetailCourse.cumulativeStudentCount,
      managerIds: [...courseBasicDraft.managerIds],
      partnerCompanies: [...courseBasicDraft.partnerCompanies],
      mentorNames: [...courseBasicDraft.mentorNames],
      instructorNames: [...courseBasicDraft.instructorNames],
      stages: courseDetailCourse.stages ?? { ...DEFAULT_COURSE_STAGES },
      updatedAt: timestamp,
      recruitmentUpdatedAt: timestamp,
      recruitmentUpdatedBy: currentUser?.name ?? '운영자',
      targetGroup: courseBasicDraft.targetGroups[0] ?? '',
      period: courseBasicDraft.totalPeriodFlexible ? '미정/상시' : formatCoursePeriod(courseBasicDraft.totalStartDate, courseBasicDraft.totalEndDate),
    };

    try {
      if (isSupabaseConfigured) {
        await updateProgramRecord(courseDetailCourse.id, buildProgramInputFromCourse(courseDetailBusiness, nextCourse));
      }

      setCoursesByBusinessId((current) => ({
        ...current,
        [courseDetailBusiness.id]: (current[courseDetailBusiness.id] ?? []).map((course) => (course.id === nextCourse.id ? nextCourse : course)),
      }));
      setCourseBasicError(null);
      setIsCourseBasicEditing(false);
      showSaveModal('저장되었습니다.');
    } catch {
      setCourseBasicError('기본 정보를 저장하지 못했습니다.');
    }
  };

  const saveCoursePageInfo = async () => {
    if (!courseDetailBusiness || !courseDetailCourse) return;

    if (coursePageDraft.detailLink.trim() && !/^https?:\/\//i.test(coursePageDraft.detailLink.trim())) {
      setCoursePageError('상세페이지 URL은 http(s)로 시작해야 합니다.');
      return;
    }

    const timestamp = new Date().toISOString();
    const nextCourse: BusinessCardCourse = {
      ...courseDetailCourse,
      detailLink: coursePageDraft.detailLink.trim(),
      slug: coursePageDraft.slug.trim() || createProgramSlug(courseDetailCourse.name),
      thumbnail: coursePageDraft.thumbnail.trim(),
      updatedAt: timestamp,
      recruitmentUpdatedAt: timestamp,
      recruitmentUpdatedBy: currentUser?.name ?? '운영자',
    };

    try {
      if (isSupabaseConfigured) {
        await updateProgramRecord(courseDetailCourse.id, buildProgramInputFromCourse(courseDetailBusiness, nextCourse));
      }

      setCoursesByBusinessId((current) => ({
        ...current,
        [courseDetailBusiness.id]: (current[courseDetailBusiness.id] ?? []).map((course) => (course.id === nextCourse.id ? nextCourse : course)),
      }));
      setCoursePageError(null);
      setIsCoursePageEditing(false);
      showSaveModal('저장되었습니다.');
    } catch {
      setCoursePageError('페이지 정보를 저장하지 못했습니다.');
    }
  };

  const openCourseBannerDialog = () => {
    if (!courseDetailBusiness || !courseDetailCourse) return;
    setCourseBannerDraft(createDefaultCourseBannerRegisterDraft());
    setCourseBannerError(null);
    setIsCourseBannerDialogOpen(true);
  };

  const updateCourseBannerDraft = <K extends keyof CourseBannerRegisterDraft>(key: K, value: CourseBannerRegisterDraft[K]) => {
    setCourseBannerDraft((current) => ({ ...current, [key]: value }));
  };

  const updateCourseBannerContentDraft = <K extends keyof CourseBannerContentDraft>(tab: 'pc' | 'mo', key: K, value: CourseBannerContentDraft[K]) => {
    setCourseBannerDraft((current) => ({
      ...current,
      [tab === 'pc' ? 'pcContent' : 'moContent']: {
        ...(tab === 'pc' ? current.pcContent : current.moContent),
        [key]: value,
      },
    }));
  };

  const setCourseBannerImage = async (tab: 'pc' | 'mo', file: File | null) => {
    if (!file) {
      updateCourseBannerDraft(tab === 'pc' ? 'pcImage' : 'moImage', '');
      return;
    }

    const reader = new FileReader();
    reader.onload = () => {
      updateCourseBannerDraft(tab === 'pc' ? 'pcImage' : 'moImage', String(reader.result ?? ''));
    };
    reader.readAsDataURL(file);
  };

  const closeCourseBannerDialog = () => {
    setIsCourseBannerDialogOpen(false);
    setCourseBannerError(null);
  };

  const saveCourseBanner = async () => {
    if (!courseDetailBusiness || !courseDetailCourse) return;

    if (!courseBannerDraft.title.trim()) {
      setCourseBannerError('배너 제목을 입력해 주세요.');
      return;
    }
    if (!courseBannerDraft.type.trim()) {
      setCourseBannerError('배너 위치를 선택해 주세요.');
      return;
    }
    if (!courseBannerDraft.isAlwaysVisible && (!courseBannerDraft.displayStartDate || !courseBannerDraft.displayEndDate)) {
      setCourseBannerError('노출 기간을 모두 선택해 주세요.');
      return;
    }
    if (!courseBannerDraft.pcEnabled && !courseBannerDraft.moEnabled) {
      setCourseBannerError('노출환경을 하나 이상 선택해 주세요.');
      return;
    }

    const timestamp = new Date().toISOString();
    const content = {
      displayTargets: { pc: courseBannerDraft.pcEnabled, mo: courseBannerDraft.moEnabled },
      linkedProgramId: courseDetailCourse.id,
      pc: courseBannerDraft.pcContent,
      mo: courseBannerDraft.moContent,
    };
    const nextBanner: CourseBannerRow = {
      id:
        typeof crypto !== 'undefined' && 'randomUUID' in crypto
          ? crypto.randomUUID()
          : `course-banner-${Date.now()}`,
      title: courseBannerDraft.title.trim(),
      type: courseBannerDraft.type,
      image_url: courseBannerDraft.pcImage || null,
      mobile_image_url: courseBannerDraft.moImage || null,
      display_start_at: courseBannerDraft.isAlwaysVisible ? null : mergeDateAndTime(courseBannerDraft.displayStartDate, courseBannerDraft.displayStartTime),
      display_end_at: courseBannerDraft.isAlwaysVisible ? null : mergeDateAndTime(courseBannerDraft.displayEndDate, courseBannerDraft.displayEndTime),
      is_hidden: courseBannerDraft.isHidden,
      is_always_visible: courseBannerDraft.isAlwaysVisible,
      author_name: currentUser?.name ?? '운영자',
      author_team: currentUser?.organization ?? null,
      updated_at: timestamp,
      linked_program_id: courseDetailCourse.id,
      brand: currentBrandValue,
    };

    try {
      setIsSavingCourseBanner(true);
      if (isSupabaseConfigured) {
        const client = getSupabaseClient();
        const { data, error } = await client
          .from('banners')
          .insert({
            title: nextBanner.title,
            subtitle: courseBannerDraft.pcContent.topText || courseBannerDraft.moContent.topText || null,
            image_url: nextBanner.image_url,
            mobile_image_url: nextBanner.mobile_image_url,
            link: courseBannerDraft.link.trim() || null,
            brand: currentBrandValue,
            title_mobile: courseBannerDraft.moContent.titleText || nextBanner.title,
            is_draft: false,
            is_hidden: nextBanner.is_hidden,
            type: nextBanner.type,
            display_start_at: nextBanner.display_start_at,
            display_end_at: nextBanner.display_end_at,
            updated_at: timestamp,
            author_name: nextBanner.author_name,
            author_team: nextBanner.author_team,
            bottom_text: courseBannerDraft.pcContent.bottomText || null,
            image_only: courseBannerDraft.imageOnly,
            is_always_visible: courseBannerDraft.isAlwaysVisible,
            content,
            is_archived: false,
            linked_program_id: courseDetailCourse.id,
          })
          .select(
            'id,title,type,image_url,mobile_image_url,display_start_at,display_end_at,is_hidden,is_always_visible,author_name,author_team,updated_at,linked_program_id,brand,is_archived',
          )
          .single();

        if (error) throw error;
        if (data) {
          setCourseBanners((current) => [data as CourseBannerRow, ...current.filter((banner) => banner.id !== data.id)]);
        }
      } else {
        setCourseBanners((current) => [nextBanner, ...current]);
      }

      setCourseBannerError(null);
      setIsCourseBannerDialogOpen(false);
      showSaveModal('등록되었습니다.');
    } catch {
      setCourseBannerError('배너를 등록하지 못했습니다.');
    } finally {
      setIsSavingCourseBanner(false);
    }
  };

  const resolveCourseFaqId = async () => {
    if (!courseDetailCourse) return null;
    if (courseFaqId) return courseFaqId;
    if (!isSupabaseConfigured) {
      const mockFaqId = `mock-course-faq-${courseDetailCourse.id}`;
      setCourseFaqId(mockFaqId);
      return mockFaqId;
    }

    const client = getSupabaseClient();
    const { data, error } = await client
      .from('faqs')
      .select('id,brand,type,name,items,updated_at,is_hidden,is_archived,author_name,author_team')
      .eq('brand', currentBrandValue)
      .eq('type', 'detail')
      .eq('name', courseDetailCourse.name)
      .eq('is_archived', false)
      .limit(1)
      .maybeSingle();

    if (error) throw error;
    if (data?.id) {
      setCourseFaqId(data.id);
      return data.id;
    }

    const { data: createdFaq, error: createError } = await client
      .from('faqs')
      .insert({
        brand: currentBrandValue,
        type: 'detail',
        name: courseDetailCourse.name,
        items: [],
        is_hidden: false,
        is_archived: false,
      })
      .select('id')
      .single();

    if (createError) throw createError;
    setCourseFaqId(createdFaq?.id ?? null);
    return createdFaq?.id ?? null;
  };

  const persistCourseFaqItems = async (nextRows: CourseFaqItemRecord[]) => {
    setCourseFaqRows(nextRows);
    if (!courseDetailCourse) return;

    const faqId = await resolveCourseFaqId();
    if (!faqId) return;

    if (!isSupabaseConfigured) return;

    const client = getSupabaseClient();
    const payload = nextRows.map((row) => ({
      id: row.id,
      order: row.order,
      question: row.question,
      answer: row.answer,
      category_id: row.category_id,
      is_hidden: row.is_hidden,
      updated_at: new Date().toISOString(),
      author_name: row.author_name ?? currentUser?.name ?? '',
      author_team: row.author_team ?? currentUser?.organization ?? '',
    }));

    const { error } = await client
      .from('faqs')
      .update({
        items: payload,
        updated_at: new Date().toISOString(),
        brand: currentBrandValue,
        type: 'detail',
        name: courseDetailCourse.name,
      })
      .eq('id', faqId);
    if (error) throw error;
  };

  const persistCourseFaqCategories = async (nextCategories: CourseFaqCategoryRecord[]) => {
    if (!courseDetailCourse) return;

    if (!isSupabaseConfigured) {
      setCourseFaqCategories(nextCategories);
      return;
    }

    const faqId = await resolveCourseFaqId();
    if (!faqId) return;

    const client = getSupabaseClient();
    const removedCategoryIds = courseFaqCategories.filter((category) => !nextCategories.some((item) => item.id === category.id)).map((category) => category.id);
    if (removedCategoryIds.length) {
      await client.from('faq_categories').delete().eq('brand', currentBrandValue).eq('type', 'detail').in('id', removedCategoryIds);
    }

    for (const category of nextCategories) {
      const { error } = await client.from('faq_categories').upsert({
        id: category.id,
        brand: currentBrandValue,
        name: category.name,
        type: 'detail',
        sort_order: category.sort_order,
        faq_id: faqId,
        created_at: category.created_at ?? new Date().toISOString(),
        updated_at: new Date().toISOString(),
        author_name: category.author_name ?? currentUser?.name ?? null,
        author_team: category.author_team ?? currentUser?.organization ?? null,
      });
      if (error) throw error;
    }

    setCourseFaqCategories(nextCategories);
  };

  const openCourseFaqDialog = (mode: Exclude<CourseFaqDialogState, null>['mode'] = 'add', itemId?: string) => {
    const target = itemId ? courseFaqRows.find((row) => row.id === itemId) ?? null : null;
    setCourseFaqDialogState(mode === 'add' ? { mode } : { mode, itemId: itemId ?? '' });
    setCourseFaqQuestionDraft(mode === 'add' ? '' : target?.question ?? '');
    setCourseFaqAnswerDraft(mode === 'add' ? '' : stripCourseFaqHtml(target?.answer ?? ''));
    setCourseFaqCategoryDraftId(mode === 'add' ? courseFaqCategories[0]?.id ?? '' : target?.category_id ?? courseFaqCategories[0]?.id ?? '');
    setCourseFaqIsHiddenDraft(mode === 'add' ? false : target?.is_hidden ?? false);
    setCourseFaqError(null);
  };

  const saveCourseFaq = async () => {
    if (!courseDetailCourse) return;

    const question = courseFaqQuestionDraft.trim();
    const answer = courseFaqAnswerDraft.trim();
    if (!question) {
      setCourseFaqError('질문을 입력해 주세요.');
      return;
    }
    if (!answer) {
      setCourseFaqError('답변을 입력해 주세요.');
      return;
    }
    if (!courseFaqCategoryDraftId) {
      setCourseFaqError('카테고리를 선택해 주세요.');
      return;
    }

    const baseFaqId = await resolveCourseFaqId();
    if (!baseFaqId) {
      setCourseFaqError('교육과정 FAQ를 찾지 못했습니다.');
      return;
    }

    const now = new Date().toISOString();
    const existingRows = courseFaqRows;
    const targetId = courseFaqDialogState && courseFaqDialogState.mode !== 'add' ? courseFaqDialogState.itemId : null;
    const nextRows =
      targetId && courseFaqDialogState?.mode === 'edit'
        ? existingRows.map((row) =>
            row.id === targetId
              ? {
                  ...row,
                  question,
                  answer,
                  category_id: courseFaqCategoryDraftId,
                  is_hidden: courseFaqIsHiddenDraft,
                  updated_at: now,
                }
              : row,
          )
        : [
            {
              id: typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function' ? crypto.randomUUID() : `course-faq-${Date.now()}`,
              order: (existingRows.reduce((max, row) => Math.max(max, row.order), 0) || 0) + 1,
              question,
              answer,
              category_id: courseFaqCategoryDraftId,
              is_hidden: courseFaqIsHiddenDraft,
              updated_at: now,
              author_name: currentUser?.name ?? '',
              author_team: currentUser?.organization ?? '',
            },
            ...existingRows,
          ];

    try {
      await persistCourseFaqItems(nextRows);
      setCourseFaqDialogState(null);
      setCourseFaqError(null);
      setCourseFaqQuestionDraft('');
      setCourseFaqAnswerDraft('');
      setCourseFaqCategoryDraftId('');
      setCourseFaqIsHiddenDraft(false);
      showSaveModal(courseFaqDialogState?.mode === 'edit' ? '수정되었습니다.' : '등록되었습니다.');
    } catch {
      setCourseFaqError('FAQ를 저장하지 못했습니다.');
    }
  };

  const openCourseCategoryDialog = () => {
    setCourseFaqCategoryError(null);
    setCourseFaqCategoryNameDraft('');
    setCourseFaqCategoryDialogOpen(true);
  };

  const saveCourseFaqCategory = async (options?: { keepOpen?: boolean }) => {
    const name = courseFaqCategoryNameDraft.trim();
    if (!name) {
      setCourseFaqCategoryError('카테고리명을 입력해 주세요.');
      return;
    }
    if (!courseDetailCourse) return;
    const duplicated = courseFaqCategories.some((category) => category.name.trim() === name);
    if (duplicated) {
      setCourseFaqCategoryError('이미 등록된 카테고리입니다.');
      return;
    }

    const faqId = await resolveCourseFaqId();
    if (!faqId) {
      setCourseFaqCategoryError('교육과정 FAQ를 찾지 못했습니다.');
      return;
    }

    const nextCategory: CourseFaqCategoryRecord = {
      id:
        typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
          ? crypto.randomUUID()
          : `course-faq-category-${Date.now()}`,
      brand: currentBrandValue,
      name,
      type: 'detail',
      sort_order: (courseFaqCategories.reduce((max, category) => Math.max(max, category.sort_order ?? 0), 0) || 0) + 1,
      faq_id: faqId,
      created_at: new Date().toISOString(),
      updated_at: new Date().toISOString(),
      author_name: currentUser?.name ?? '',
      author_team: currentUser?.organization ?? '',
    };

    try {
      await persistCourseFaqCategories([...courseFaqCategories, nextCategory]);
      setCourseFaqCategoryNameDraft('');
      setCourseFaqCategoryError(null);
      setCourseFaqCategoryDraftId(nextCategory.id);
      showSaveModal('저장되었습니다.');
      if (!options?.keepOpen) {
        setCourseFaqCategoryDialogOpen(false);
      }
    } catch {
      setCourseFaqCategoryError('카테고리를 저장하지 못했습니다.');
    }
  };

  const reorderCourseFaqCategories = (draggedId: string, targetId: string) => {
    if (draggedId === targetId) return;
    setCourseFaqCategories((current) => {
      const next = current.slice();
      const draggedIndex = next.findIndex((item) => item.id === draggedId);
      const targetIndex = next.findIndex((item) => item.id === targetId);
      if (draggedIndex < 0 || targetIndex < 0) return current;
      const [draggedItem] = next.splice(draggedIndex, 1);
      next.splice(targetIndex, 0, draggedItem);
      return next.map((item, index) => ({ ...item, sort_order: index + 1 }));
    });
  };

  const requestDeleteCourseFaqCategory = (category: CourseFaqCategoryRecord) => {
    setCourseFaqCategoryError(null);
    setPendingCourseFaqCategoryDelete(category);
  };

  const confirmDeleteCourseFaqCategory = async () => {
    if (!pendingCourseFaqCategoryDelete) return;

    const target = pendingCourseFaqCategoryDelete;
    const linkedFaqCount = courseFaqRows.filter((row) => row.category_id === target.id).length;
    if (linkedFaqCount > 0) {
      setCourseFaqCategoryError('연결된 FAQ가 있어 삭제할 수 없습니다.');
      setPendingCourseFaqCategoryDelete(null);
      return;
    }

    try {
      if (isSupabaseConfigured) {
        const client = getSupabaseClient();
        const { error } = await client
          .from('faq_categories')
          .delete()
          .eq('brand', currentBrandValue)
          .eq('type', 'detail')
          .eq('id', target.id);
        if (error) throw error;
      }

      const nextCategories = courseFaqCategories.filter((category) => category.id !== target.id);
      setCourseFaqCategories(nextCategories);
      if (courseFaqCategoryDraftId === target.id) {
        setCourseFaqCategoryDraftId(nextCategories[0]?.id ?? '');
      }
      showSaveModal('삭제되었습니다.');
    } catch {
      setCourseFaqCategoryError('카테고리를 삭제하지 못했습니다.');
    } finally {
      setPendingCourseFaqCategoryDelete(null);
    }
  };

  const handleToggleCourseFaqHidden = async (itemId: string) => {
    const target = courseFaqRows.find((row) => row.id === itemId);
    if (!target) return;
    const nextRows = courseFaqRows.map((row) => (row.id === itemId ? { ...row, is_hidden: !row.is_hidden, updated_at: new Date().toISOString() } : row));
    try {
      await persistCourseFaqItems(nextRows);
      showSaveModal(!target.is_hidden ? '비공개 상태로 변경되었습니다.' : '공개 상태로 변경되었습니다.');
    } catch {
      setCourseFaqError('FAQ 공개 상태를 변경하지 못했습니다.');
    }
  };

  const handleDuplicateCourseFaq = async (itemId: string) => {
    const target = courseFaqRows.find((row) => row.id === itemId);
    if (!target) return;
    const duplicate: CourseFaqItemRecord = {
      ...target,
      id:
        typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
          ? crypto.randomUUID()
          : `course-faq-${Date.now()}`,
      order: (courseFaqRows.reduce((max, row) => Math.max(max, row.order), 0) || 0) + 1,
      updated_at: new Date().toISOString(),
    };
    try {
      await persistCourseFaqItems([duplicate, ...courseFaqRows]);
      showSaveModal('복제되었습니다.');
    } catch {
      setCourseFaqError('FAQ를 복제하지 못했습니다.');
    }
  };

  const handleDeleteCourseFaq = async (itemId: string) => {
    const nextRows = courseFaqRows.filter((row) => row.id !== itemId).map((row, index) => ({ ...row, order: index + 1 }));
    try {
      await persistCourseFaqItems(nextRows);
      setCourseFaqMoreMenuId(null);
      showSaveModal('삭제되었습니다.');
    } catch {
      setCourseFaqError('FAQ를 삭제하지 못했습니다.');
    }
  };

  const resolveBusinessFaqId = async () => {
    if (!selectedBusiness) return null;
    if (businessFaqId) return businessFaqId;
    if (!isSupabaseConfigured) {
      const mockFaqId = `mock-business-faq-${selectedBusiness.id}`;
      setBusinessFaqId(mockFaqId);
      return mockFaqId;
    }

    const client = getSupabaseClient();
    const { data, error } = await client
      .from('faqs')
      .select('id,brand,type,name,items,updated_at,is_hidden,is_archived,author_name,author_team')
      .eq('brand', currentBrandValue)
      .eq('type', 'bussinesses')
      .eq('name', selectedBusiness.name)
      .eq('is_archived', false)
      .limit(1)
      .maybeSingle();

    if (error) throw error;
    if (data?.id) {
      setBusinessFaqId(data.id);
      return data.id;
    }

    const { data: createdFaq, error: createError } = await client
      .from('faqs')
      .insert({
        brand: currentBrandValue,
        type: 'bussinesses',
        name: selectedBusiness.name,
        items: [],
        is_hidden: false,
        is_archived: false,
      })
      .select('id')
      .single();

    if (createError) throw createError;
    setBusinessFaqId(createdFaq?.id ?? null);
    return createdFaq?.id ?? null;
  };

  const persistBusinessFaqItems = async (nextRows: CourseFaqItemRecord[]) => {
    if (!selectedBusiness) return;
    const normalizedRows = normalizeFaqItemsByCategory(nextRows, businessFaqCategories);
    if (!isSupabaseConfigured) {
      setBusinessFaqRows(normalizedRows);
      return;
    }

    const faqId = await resolveBusinessFaqId();
    if (!faqId) return;

    const client = getSupabaseClient();
    const payload = normalizedRows.map((row) => ({
      id: row.id,
      order: row.order,
      question: row.question,
      answer: row.answer,
      category_id: row.category_id,
      is_hidden: row.is_hidden,
      updated_at: new Date().toISOString(),
      author_name: row.author_name ?? currentUser?.name ?? '',
      author_team: row.author_team ?? currentUser?.organization ?? '',
    }));

    const { error } = await client
      .from('faqs')
      .update({
        items: payload,
        updated_at: new Date().toISOString(),
        brand: currentBrandValue,
        type: 'bussinesses',
        name: selectedBusiness.name,
      })
      .eq('id', faqId);
    if (error) throw error;
    setBusinessFaqRows(normalizedRows);
  };

  const persistBusinessFaqCategories = async (nextCategories: CourseFaqCategoryRecord[]) => {
    if (!selectedBusiness) return;
    if (!isSupabaseConfigured) {
      setBusinessFaqCategories(nextCategories);
      return;
    }

    const faqId = await resolveBusinessFaqId();
    if (!faqId) return;

    const client = getSupabaseClient();
    const removedCategoryIds = businessFaqCategories.filter((category) => !nextCategories.some((item) => item.id === category.id)).map((category) => category.id);
    if (removedCategoryIds.length) {
      await client.from('faq_categories').delete().eq('brand', currentBrandValue).eq('type', 'bussinesses').in('id', removedCategoryIds);
    }

    for (const category of nextCategories) {
      const { error } = await client.from('faq_categories').upsert({
        id: category.id,
        brand: currentBrandValue,
        name: category.name,
        type: 'bussinesses',
        sort_order: category.sort_order,
        faq_id: faqId,
        created_at: category.created_at ?? new Date().toISOString(),
        updated_at: new Date().toISOString(),
        author_name: category.author_name ?? currentUser?.name ?? null,
        author_team: category.author_team ?? currentUser?.organization ?? null,
      });
      if (error) throw error;
    }

    setBusinessFaqCategories(nextCategories);
  };

  const openBusinessFaqDialog = (mode: Exclude<CourseFaqDialogState, null>['mode'] = 'add', itemId?: string) => {
    const target = itemId ? businessFaqRows.find((row) => row.id === itemId) ?? null : null;
    setBusinessFaqDialogState(mode === 'add' ? { mode } : { mode, itemId: itemId ?? '' });
    setBusinessFaqQuestionDraft(mode === 'add' ? '' : target?.question ?? '');
    setBusinessFaqAnswerDraft(mode === 'add' ? '' : stripCourseFaqHtml(target?.answer ?? ''));
    setBusinessFaqCategoryDraftId(mode === 'add' ? businessFaqCategories[0]?.id ?? '' : target?.category_id ?? businessFaqCategories[0]?.id ?? '');
    setBusinessFaqIsHiddenDraft(mode === 'add' ? false : target?.is_hidden ?? false);
    setBusinessFaqError(null);
    if (mode === 'add') {
      void resolveBusinessFaqId().catch(() => {});
    }
  };

  const saveBusinessFaq = async () => {
    if (!selectedBusiness) return;

    const question = businessFaqQuestionDraft.trim();
    const answer = businessFaqAnswerDraft.trim();
    if (!question) {
      setBusinessFaqError('질문을 입력해 주세요.');
      return;
    }
    if (!answer) {
      setBusinessFaqError('답변을 입력해 주세요.');
      return;
    }
    if (!businessFaqCategoryDraftId) {
      setBusinessFaqError('카테고리를 선택해 주세요.');
      return;
    }

    let baseFaqId = await resolveBusinessFaqId();
    if (!baseFaqId) {
      if (isSupabaseConfigured) {
        try {
          const client = getSupabaseClient();
          const { data: createdFaq, error: createError } = await client
            .from('faqs')
            .insert({
              brand: currentBrandValue,
              type: 'bussinesses',
              name: selectedBusiness.name,
              items: [],
              is_hidden: false,
              is_archived: false,
            })
            .select('id')
            .single();
          if (createError) throw createError;
          baseFaqId = createdFaq?.id ?? null;
          setBusinessFaqId(baseFaqId);
        } catch {
          setBusinessFaqError('사업 FAQ를 찾지 못했습니다.');
          return;
        }
      } else {
        setBusinessFaqError('사업 FAQ를 찾지 못했습니다.');
        return;
      }
    }

    const now = new Date().toISOString();
    const existingRows = businessFaqRows;
    const targetId = businessFaqDialogState && businessFaqDialogState.mode !== 'add' ? businessFaqDialogState.itemId : null;
    const targetRow = targetId ? existingRows.find((row) => row.id === targetId) ?? null : null;
    const nextOrder =
      targetRow && targetRow.category_id === businessFaqCategoryDraftId
        ? targetRow.order
        : (existingRows.filter((row) => row.category_id === businessFaqCategoryDraftId && row.id !== targetId).length || 0) + 1;
    const nextRows =
      targetId && businessFaqDialogState?.mode === 'edit'
        ? existingRows.map((row) =>
            row.id === targetId
              ? {
                  ...row,
                  question,
                  answer,
                  category_id: businessFaqCategoryDraftId,
                  is_hidden: businessFaqIsHiddenDraft,
                  updated_at: now,
                }
              : row,
          )
        : [
            {
              id: typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function' ? crypto.randomUUID() : `business-faq-${Date.now()}`,
              order: nextOrder,
              question,
              answer,
              category_id: businessFaqCategoryDraftId,
              is_hidden: businessFaqIsHiddenDraft,
              updated_at: now,
              author_name: currentUser?.name ?? '',
              author_team: currentUser?.organization ?? '',
            },
            ...existingRows,
          ];

    try {
      await persistBusinessFaqItems(nextRows);
      setBusinessFaqDialogState(null);
      setBusinessFaqError(null);
      setBusinessFaqQuestionDraft('');
      setBusinessFaqAnswerDraft('');
      setBusinessFaqCategoryDraftId('');
      setBusinessFaqIsHiddenDraft(false);
      showSaveModal(businessFaqDialogState?.mode === 'edit' ? '수정되었습니다.' : '등록되었습니다.');
    } catch {
      setBusinessFaqError('FAQ를 저장하지 못했습니다.');
    }
  };

  const openBusinessFaqCategoryDialog = () => {
    setBusinessFaqCategoryError(null);
    setBusinessFaqCategoryNameDraft('');
    setBusinessFaqCategoryDialogOpen(true);
    void resolveBusinessFaqId().catch(() => {});
  };

  const saveBusinessFaqCategory = async (options?: { keepOpen?: boolean }) => {
    const name = businessFaqCategoryNameDraft.trim();
    if (!name) {
      setBusinessFaqCategoryError('카테고리명을 입력해 주세요.');
      return;
    }
    if (!selectedBusiness) return;
    const duplicated = businessFaqCategories.some((category) => category.name.trim() === name);
    if (duplicated) {
      setBusinessFaqCategoryError('이미 등록된 카테고리입니다.');
      return;
    }

    let faqId = await resolveBusinessFaqId();
    if (!faqId) {
      if (isSupabaseConfigured) {
        try {
          const client = getSupabaseClient();
          const { data: createdFaq, error: createError } = await client
            .from('faqs')
            .insert({
              brand: currentBrandValue,
              type: 'bussinesses',
              name: selectedBusiness.name,
              items: [],
              is_hidden: false,
              is_archived: false,
            })
            .select('id')
            .single();
          if (createError) throw createError;
          faqId = createdFaq?.id ?? null;
          setBusinessFaqId(faqId);
        } catch {
          setBusinessFaqCategoryError('사업 FAQ를 찾지 못했습니다.');
          return;
        }
      } else {
        setBusinessFaqCategoryError('사업 FAQ를 찾지 못했습니다.');
        return;
      }
    }

    const nextCategory: CourseFaqCategoryRecord = {
      id:
        typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
          ? crypto.randomUUID()
          : `business-faq-category-${Date.now()}`,
      brand: currentBrandValue,
      name,
      type: 'bussinesses',
      sort_order: (businessFaqCategories.reduce((max, category) => Math.max(max, category.sort_order ?? 0), 0) || 0) + 1,
      faq_id: faqId,
      created_at: new Date().toISOString(),
      updated_at: new Date().toISOString(),
      author_name: currentUser?.name ?? '',
      author_team: currentUser?.organization ?? '',
    };

    try {
      await persistBusinessFaqCategories([...businessFaqCategories, nextCategory]);
      setBusinessFaqCategoryNameDraft('');
      setBusinessFaqCategoryError(null);
      setBusinessFaqCategoryDraftId(nextCategory.id);
      showSaveModal('저장되었습니다.');
      if (!options?.keepOpen) {
        setBusinessFaqCategoryDialogOpen(false);
      }
    } catch {
      setBusinessFaqCategoryError('카테고리를 저장하지 못했습니다.');
    }
  };

  const reorderBusinessFaqCategories = (draggedId: string, targetId: string) => {
    if (draggedId === targetId) return;
    setBusinessFaqCategories((current) => {
      const next = current.slice();
      const draggedIndex = next.findIndex((item) => item.id === draggedId);
      const targetIndex = next.findIndex((item) => item.id === targetId);
      if (draggedIndex < 0 || targetIndex < 0) return current;
      const [draggedItem] = next.splice(draggedIndex, 1);
      next.splice(targetIndex, 0, draggedItem);
      return next.map((item, index) => ({ ...item, sort_order: index + 1 }));
    });
  };

  const requestDeleteBusinessFaqCategory = (category: CourseFaqCategoryRecord) => {
    setBusinessFaqCategoryError(null);
    setPendingBusinessFaqCategoryDelete(category);
  };

  const confirmDeleteBusinessFaqCategory = async () => {
    if (!pendingBusinessFaqCategoryDelete) return;

    const target = pendingBusinessFaqCategoryDelete;
    const linkedFaqCount = businessFaqRows.filter((row) => row.category_id === target.id).length;
    if (linkedFaqCount > 0) {
      setBusinessFaqCategoryError('연결된 FAQ가 있어 삭제할 수 없습니다.');
      setPendingBusinessFaqCategoryDelete(null);
      return;
    }

    try {
      if (isSupabaseConfigured) {
        const client = getSupabaseClient();
        const { error } = await client
          .from('faq_categories')
          .delete()
          .eq('brand', currentBrandValue)
          .eq('type', 'bussinesses')
          .eq('id', target.id);
        if (error) throw error;
      }

      const nextCategories = businessFaqCategories.filter((category) => category.id !== target.id);
      setBusinessFaqCategories(nextCategories);
      if (businessFaqCategoryDraftId === target.id) {
        setBusinessFaqCategoryDraftId(nextCategories[0]?.id ?? '');
      }
      showSaveModal('삭제되었습니다.');
    } catch {
      setBusinessFaqCategoryError('카테고리를 삭제하지 못했습니다.');
    } finally {
      setPendingBusinessFaqCategoryDelete(null);
    }
  };

  const handleToggleBusinessFaqHidden = async (itemId: string) => {
    const target = businessFaqRows.find((row) => row.id === itemId);
    if (!target) return;
    const nextRows = businessFaqRows.map((row) => (row.id === itemId ? { ...row, is_hidden: !row.is_hidden, updated_at: new Date().toISOString() } : row));
    try {
      await persistBusinessFaqItems(nextRows);
      showSaveModal(!target.is_hidden ? '비공개 상태로 변경되었습니다.' : '공개 상태로 변경되었습니다.');
    } catch {
      setBusinessFaqError('FAQ 공개 상태를 변경하지 못했습니다.');
    }
  };

  const handleDuplicateBusinessFaq = async (itemId: string) => {
    const target = businessFaqRows.find((row) => row.id === itemId);
    if (!target) return;
    const nextOrder = (businessFaqRows.filter((row) => row.category_id === target.category_id && row.id !== target.id).length || 0) + 1;

    const duplicate: CourseFaqItemRecord = {
      ...target,
      id: typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function' ? crypto.randomUUID() : `business-faq-${Date.now()}`,
      question: `${target.question} (복제)`,
      updated_at: new Date().toISOString(),
      author_name: currentUser?.name ?? target.author_name,
      author_team: currentUser?.organization ?? target.author_team,
      order: nextOrder,
    };

    try {
      await persistBusinessFaqItems([duplicate, ...businessFaqRows]);
      showSaveModal('복제되었습니다.');
    } catch {
      setBusinessFaqError('FAQ를 복제하지 못했습니다.');
    }
  };

  const handleDeleteBusinessFaq = async (itemId: string) => {
    const nextRows = businessFaqRows.filter((row) => row.id !== itemId);
    try {
      await persistBusinessFaqItems(nextRows);
      setBusinessFaqMoreMenuId(null);
      setBusinessFaqMoreMenuPosition(null);
      showSaveModal('삭제되었습니다.');
    } catch {
      setBusinessFaqError('FAQ를 삭제하지 못했습니다.');
    }
  };

  const openBusinessFaqMoreMenu = (itemId: string, event: MouseEvent<HTMLButtonElement>) => {
    event.stopPropagation();
    const nextOpen = businessFaqMoreMenuId === itemId ? null : itemId;
    if (!nextOpen) {
      setBusinessFaqMoreMenuId(null);
      setBusinessFaqMoreMenuPosition(null);
      return;
    }

    const rect = event.currentTarget.getBoundingClientRect();
    const menuWidth = 168;
    const estimatedHeight = 120;
    const margin = 16;
    const left = Math.min(Math.max(margin, rect.right - menuWidth), Math.max(margin, window.innerWidth - menuWidth - margin));
    let top = rect.bottom + 8;
    if (top + estimatedHeight > window.innerHeight - margin) {
      top = Math.max(margin, rect.top - 8 - estimatedHeight);
    }
    const maxHeight = Math.max(120, window.innerHeight - top - margin);

    setBusinessFaqMoreMenuId(nextOpen);
    setBusinessFaqMoreMenuPosition({ left, top, maxHeight });
  };

  useEffect(() => {
    if (!businessFaqMoreMenuId) {
      setBusinessFaqMoreMenuPosition(null);
      return;
    }

    const closeMenu = (event: Event) => {
      const target = event.target as HTMLElement | null;
      if (target?.closest('.faq-page__more-menu--portal') || target?.closest('.faq-page__more-button')) {
        return;
      }
      setBusinessFaqMoreMenuId(null);
      setBusinessFaqMoreMenuPosition(null);
    };

    const closeOnViewportChange = () => {
      setBusinessFaqMoreMenuId(null);
      setBusinessFaqMoreMenuPosition(null);
    };

    document.addEventListener('mousedown', closeMenu, true);
    window.addEventListener('resize', closeOnViewportChange);
    window.addEventListener('scroll', closeOnViewportChange, true);

    return () => {
      document.removeEventListener('mousedown', closeMenu, true);
      window.removeEventListener('resize', closeOnViewportChange);
      window.removeEventListener('scroll', closeOnViewportChange, true);
    };
  }, [businessFaqMoreMenuId]);

  const saveMemo = async (businessId: string) => {
    const nextMemoText = memoDraft.trim();
    if (!nextMemoText) return;

    const currentBusiness = businessRows.find((row) => row.id === businessId);
    if (!currentBusiness) return;

    const currentMemos = currentBusiness.memos;
    const nextMemos = memoEditTargetId
      ? currentMemos.map((memo) => (memo.id === memoEditTargetId ? { ...memo, content: nextMemoText } : memo))
      : [createBusinessMemoRecord(nextMemoText, currentUser), ...currentMemos];

    const previousBusinesses = businesses;
    setBusinesses((current) =>
      current.map((business) =>
        business.id === businessId
          ? {
              ...business,
              memos: nextMemos,
            }
          : business,
      ),
    );

    try {
      await persistBusinessMemos(businessId, nextMemos);
      showSaveModal('저장되었습니다.');
      closeMemoDialog();
    } catch {
      setBusinesses(previousBusinesses);
      setLoadWarning('사업 메모를 저장하지 못했습니다.');
    }
  };

  const deleteMemo = async (businessId: string, memoId: string) => {
    const currentBusiness = businessRows.find((row) => row.id === businessId);
    if (!currentBusiness) return;

    const nextMemos = currentBusiness.memos.filter((memo) => memo.id !== memoId);
    const previousBusinesses = businesses;
    setBusinesses((current) =>
      current.map((business) =>
        business.id === businessId
          ? {
              ...business,
              memos: nextMemos,
            }
          : business,
      ),
    );

    try {
      await persistBusinessMemos(businessId, nextMemos);
      if (memoEditTargetId === memoId) {
        setMemoEditTargetId(null);
        setMemoDraft('');
      }
    } catch {
      setBusinesses(previousBusinesses);
      setLoadWarning('사업 메모를 삭제하지 못했습니다.');
    }
  };

  return (
    <section className="business-page" aria-label="사업 관리">
      {!isCourseDetailView ? (
        <div className="business-page__hero">
          <div className="business-page__hero-top business-page__hero-top--compact">
            <div className="business-page__hero-copy">
              <h1 className="business-page__title">사업 관리</h1>
            </div>

            <div className="business-page__hero-actions">
              {isMaster ? (
                <button
                  type="button"
                  className="business-page__option-button"
                  onClick={() => {
                    setOptionEditorError(null);
                    setIsOptionEditorOpen(true);
                  }}
                >
                  주무부처/전담기관 편집
                </button>
              ) : null}
              {isMaster ? (
                <button type="button" className="business-page__register-button" onClick={openCreateDialog}>
                  사업 등록
                </button>
              ) : null}
            </div>
          </div>

          <div className="business-page__year-bar" aria-label="사업 연도 이동">
            <button type="button" className="business-page__year-button" onClick={() => setSelectedYear((current) => current - 1)} aria-label="이전 연도">
              <img src="/assets/arrow-left.svg" alt="" aria-hidden="true" className="business-page__year-button-icon" />
            </button>
            <strong className="business-page__year-label">{selectedYear}년</strong>
            <button type="button" className="business-page__year-button" onClick={() => setSelectedYear((current) => current + 1)} aria-label="다음 연도">
              <img src="/assets/arrow-right.svg" alt="" aria-hidden="true" className="business-page__year-button-icon" />
            </button>
          </div>

          <div className="business-page__view-mode-row" role="tablist" aria-label="사업 보기 방식">
            <button
              type="button"
              role="tab"
              aria-selected={businessPageViewMode === 'business'}
              className={`business-page__view-mode-tab ${businessPageViewMode === 'business' ? 'business-page__view-mode-tab--active' : ''}`}
              onClick={() => setBusinessPageViewMode('business')}
            >
              사업별
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={businessPageViewMode === 'course'}
              className={`business-page__view-mode-tab ${businessPageViewMode === 'course' ? 'business-page__view-mode-tab--active' : ''}`}
              onClick={() => setBusinessPageViewMode('course')}
            >
              교육과정 리스트로 보기
            </button>
          </div>

          <div className="business-page__filter-card">
            <div className="business-page__filter-head">
              <div className="business-page__filter-head-copy">
                <div className="business-page__filter-title">필터</div>
                <button type="button" className="business-page__filter-reset" onClick={() => setFilters(defaultFilters)}>
                  필터 초기화
                </button>
              </div>
            </div>

            <div className="business-page__filter-panel">
              <label className="business-page__search-chip" aria-label="사업 검색">
                <img src="/assets/search.svg" alt="" aria-hidden="true" className="business-page__search-chip-icon" />
                <input
                  type="search"
                  value={filters.query}
                  onChange={(event) => updateFilter('query', event.target.value)}
                  placeholder="사업명 또는 교육과정명 검색"
                />
              </label>

              <FilterMultiChipSelect
                label="주무부처"
                values={filters.ministry}
                options={ministryOptions.filter((option) => option !== '전체').map((option) => ({ label: option, value: option }))}
                onChange={(nextValue) => updateFilter('ministry', nextValue)}
              />

              <FilterMultiChipSelect
                label="전담기관"
                values={filters.agency}
                options={agencyOptions.filter((option) => option !== '전체').map((option) => ({ label: option, value: option }))}
                onChange={(nextValue) => updateFilter('agency', nextValue)}
              />

              <FilterMultiChipSelect
                label="교육대상"
                values={filters.target}
                options={BUSINESS_TARGET_OPTIONS.map((option) => ({ label: option, value: option }))}
                onChange={(nextValue) => updateFilter('target', nextValue)}
              />

              <FilterMultiChipSelect
                label="담당팀"
                values={filters.team}
                options={teamOptions.filter((option) => option !== '전체').map((option) => ({ label: option, value: option }))}
                onChange={(nextValue) => updateFilter('team', nextValue)}
              />
            </div>
          </div>
        </div>
      ) : null}

      {loadWarning ? <div className="business-page__alert">{loadWarning}</div> : null}
      {loadError ? <div className="business-page__alert business-page__alert--error">{loadError}</div> : null}

      {selectedCourseMember ? (
        <MemberDetailPage
          member={selectedCourseMember}
          isTagged={selectedCourseMember.tagValue === 'marked'}
          onBack={() => setSelectedCourseMemberId(null)}
          onCopyValue={(value) => void navigator.clipboard.writeText(value).then(() => showSaveModal('복사되었습니다.')).catch(() => showSaveModal('복사되었습니다.'))}
          onShowToast={showSaveModal}
          onOpenTag={() => void toggleCourseMemberTag(selectedCourseMember.id)}
          onMemoAdd={(memo) => void addCourseMemberMemo(selectedCourseMember.id, memo)}
          onMemoEdit={(memoId, nextMemo) => void editCourseMemberMemo(selectedCourseMember.id, memoId, nextMemo)}
          onMemoDelete={(memoId) => void deleteCourseMemberMemo(selectedCourseMember.id, memoId)}
          onRevokeMarketingConsent={() => revokeCourseMemberMarketingConsent(selectedCourseMember.id)}
        />
      ) : null}

      {isCourseDetailView ? (
        <div className="business-course-page business-course-page--full" role="presentation">
          <div className={`business-course-page__shell ${isCourseMemoPanelCollapsed ? 'business-course-page__shell--memo-collapsed' : ''}`}>
            <div className="business-course-page__main-column">
              <div className="business-course-page__header">
                <div className="business-course-page__header-copy">
                  <div className="business-register-dialog__eyebrow">교육과정 상세</div>
                  <h2 id="business-course-detail-title" className="business-course-page__title">
                    {courseDetailCourse?.name}
                  </h2>
                  <p className="business-course-page__subtitle">{courseDetailSummaryText}</p>
                </div>
                <div className="business-course-page__header-actions">
                  <button
                    type="button"
                    className="business-course-detail-dialog__header-button business-course-detail-dialog__header-button--primary"
                    onClick={() => {
                      if (!courseDetailBusiness || !courseDetailCourse) return;
                      openCourseEdit(courseDetailBusiness.id, courseDetailCourse.id);
                    }}
                  >
                    기본 정보 편집
                  </button>
                  <button
                    type="button"
                    className="business-course-detail-dialog__header-button business-course-detail-dialog__header-button--danger"
                    onClick={() => {
                      if (!courseDetailBusiness || !courseDetailCourse) return;
                      requestCourseDelete(courseDetailBusiness.id, courseDetailCourse.id);
                    }}
                  >
                    삭제
                  </button>
                  <button
                    type="button"
                    className="business-course-detail-dialog__header-button business-course-detail-dialog__header-button--ghost"
                    onClick={() => {
                      if (onOpenBusinessManagementTab) {
                        onOpenBusinessManagementTab();
                        return;
                      }
                      closeCourseDetail();
                    }}
                  >
                    목록으로
                  </button>
                </div>
              </div>

              <div className="business-course-page__hero-summary">
                <div className="business-course-page__hero-card">
                  <span>사업명</span>
                  <strong>{courseDetailBusiness?.name}</strong>
                </div>
                <div className="business-course-page__hero-card">
                  <span>교육 대상</span>
                  <strong>{courseDetailCourse?.targetGroups.join(', ') || '미지정'}</strong>
                </div>
                <div className="business-course-page__hero-card">
                  <span>직무 분야</span>
                  <strong>{courseDetailCourse?.jobFields.join(', ') || '미지정'}</strong>
                </div>
                <div className="business-course-page__hero-card">
                  <span>운영 담당자</span>
                  <strong>
                    {courseDetailCourse?.managerIds.map((managerId) => managerLookup.get(managerId)?.name ?? managerId).join(', ') || '미지정'}
                  </strong>
                </div>
              </div>

              <section className="business-course-page__dashboard" aria-label="모집 현황">
                <div className="business-course-page__section-head">
                  <div>
                    <strong>모집 현황</strong>
                    <span>현재 모집 인원, 목표 인원, 목표 모집율과 마감일을 관리합니다.</span>
                  </div>
                  <div className="business-course-page__section-actions">
                    <button type="button" className="business-course-page__section-button business-course-page__section-button--ghost" onClick={() => setIsCourseRecruitmentHistoryVisible((current) => !current)}>
                      모집 현황 자세히 보기
                    </button>
                    <button type="button" className="business-course-page__section-button" onClick={openCourseRecruitmentDialog}>
                      모집 현황 추가하기
                    </button>
                  </div>
                </div>

                <div className="business-course-page__dashboard-grid">
                  <div className="business-course-page__dashboard-card">
                    <span>현재 모집 인원 / 목표 인원</span>
                    <strong className="business-course-page__dashboard-count">
                      <span>
                        {courseRecruitmentCurrentCount.toLocaleString('ko-KR')}명 / {courseRecruitmentGoalCount.toLocaleString('ko-KR')}명
                      </span>
                      <span
                        className={`business-course-page__dashboard-increase ${
                          (courseDetailCourse?.recruitmentHistory?.[0]?.addCount ?? courseDetailCourse?.todayRecruitIncrease ?? 0) > 0
                            ? 'business-course-page__dashboard-increase--up'
                            : ''
                        }`}
                      >
                        +{courseDetailCourse?.recruitmentHistory?.[0]?.addCount ?? courseDetailCourse?.todayRecruitIncrease ?? 0}
                      </span>
                    </strong>
                  </div>
                  <div className="business-course-page__dashboard-card">
                    <span>목표 모집율</span>
                    <strong>
                      {getCourseRecruitmentStats({
                        currentRecruitCount: courseRecruitmentCurrentCount,
                        goalCount: courseRecruitmentGoalCount,
                        registrationEndDate: courseDetailCourse?.registrationEndDate || '',
                      }).recruitRate.toFixed(0)}
                      %
                    </strong>
                  </div>
                  <div className="business-course-page__dashboard-card business-course-page__dashboard-card--deadline">
                    <span>모집 마감일</span>
                    <strong>
                      {getCourseRecruitmentStats({
                        currentRecruitCount: courseRecruitmentCurrentCount,
                        goalCount: courseRecruitmentGoalCount,
                        registrationEndDate: courseDetailCourse?.registrationEndDate || '',
                      }).deadlineLabel}
                    </strong>
                    <div className="business-course-page__dashboard-subtext">
                      {formatDateLabel(courseDetailCourse?.registrationEndDate ?? '') || '미정'}
                    </div>
                  </div>
                  <div className="business-course-page__dashboard-card">
                    <span>사전 지원자 수</span>
                    <strong>{coursePreApplicantCount.toLocaleString('ko-KR')}명</strong>
                  </div>
                  <div className="business-course-page__dashboard-card">
                    <span>정식 모집 지원자 수</span>
                    <strong>{courseFormalApplicantCount.toLocaleString('ko-KR')}명</strong>
                  </div>
                </div>

                <div className="business-course-page__dashboard-meta">
                  마지막 편집: {formatDateLabel(courseDetailCourse?.recruitmentUpdatedAt ?? courseDetailCourse?.updatedAt ?? '') || '기록 없음'} ·{' '}
                  {courseDetailCourse?.recruitmentUpdatedBy || '운영자'}
                </div>
                {isCourseRecruitmentHistoryVisible ? (
                  <div className="business-course-page__history">
                    <div className="business-course-page__table-shell">
                      <table className="business-course-page__table business-course-page__table--compact">
                        <thead>
                          <tr>
                            <th>일자</th>
                            <th>업데이트 일자</th>
                            <th>추가 인원수</th>
                            <th>변경 후 현재 모집 인원</th>
                          </tr>
                        </thead>
                        <tbody>
                          {activeCourseRecruitmentHistory.length ? (
                            activeCourseRecruitmentHistory.map((item) => (
                              <tr key={item.id}>
                                <td>{formatDateLabel(item.serviceDate) || '미정'}</td>
                                <td>
                                  {item.author} · {formatDateLabel(item.updatedAt)}
                                </td>
                                <td>{item.addCount >= 0 ? `+${item.addCount}` : item.addCount}</td>
                                <td>{item.resultingCount.toLocaleString('ko-KR')}명</td>
                              </tr>
                            ))
                          ) : (
                            <tr>
                              <td colSpan={4} className="business-course-page__empty-cell">
                                모집 현황 이력이 없습니다.
                              </td>
                            </tr>
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>
                ) : null}
                {courseRecruitmentError ? <div className="business-register-dialog__error">{courseRecruitmentError}</div> : null}
              </section>

              <div className="business-course-page__tabs business-course-page__tabs--inline" role="tablist" aria-label="교육과정 상세 탭">
                {[
                  { id: 'basic', label: '기본정보' },
                  { id: 'page', label: '상세페이지/썸네일/배너/FAQ' },
                  { id: 'applicants', label: '지원자 리스트' },
                  { id: 'students', label: '수강생 리스트' },
                ].map((tab) => (
                  <button
                    key={tab.id}
                    type="button"
                    role="tab"
                    aria-selected={courseDetailTab === tab.id}
                    className={`business-course-page__tab ${courseDetailTab === tab.id ? 'business-course-page__tab--active' : ''}`}
                    onClick={() => setCourseDetailTab(tab.id as BusinessCourseDetailTab)}
                  >
                    {tab.label}
                  </button>
                ))}
              </div>

              <main className="business-course-page__main" role="tabpanel">
                {courseDetailCourse && courseDetailBusiness && courseDetailTab === 'basic' ? (
                  <div className="business-course-detail-dialog__basic">
                    <div className="business-course-detail-dialog__section-head business-course-detail-dialog__section-head--split">
                      <div>
                        <strong>기본정보</strong>
                        <span>교육과정의 기본 정보와 편집 이력을 관리합니다.</span>
                      </div>
                      <div className="business-course-page__section-actions">
                        {isCourseBasicEditing ? (
                          <>
                            <button
                              type="button"
                              className="business-course-page__section-button business-course-page__section-button--ghost"
                              onClick={() => {
                                setCourseBasicDraft({
                                  name: courseDetailCourse.name,
                                  targetGroups: [...courseDetailCourse.targetGroups],
                                  jobFields: [...courseDetailCourse.jobFields],
                                  studentCount: courseDetailCourse.studentCount !== null ? formatCurrency(String(courseDetailCourse.studentCount)) : '',
                                  goalCount: courseDetailCourse.goalCount !== null ? formatCurrency(String(courseDetailCourse.goalCount)) : '',
                                  cumulativeStudentCount:
                                    courseDetailCourse.cumulativeStudentCount !== null ? formatCurrency(String(courseDetailCourse.cumulativeStudentCount)) : '',
                                  managerIds: [...courseDetailCourse.managerIds],
                                  googleDriveLink: courseDetailCourse.googleDriveLink,
                                  homepagePublic: courseDetailCourse.homepagePublic,
                                  feeMode: courseDetailCourse.feeMode,
                                  baseFee: courseDetailCourse.baseFee !== null ? formatCurrency(String(courseDetailCourse.baseFee)) : '',
                                  discountRate: courseDetailCourse.discountRate !== null ? String(courseDetailCourse.discountRate) : '',
                                  finalFee: courseDetailCourse.finalFee !== null ? formatCurrency(String(courseDetailCourse.finalFee)) : '',
                                  registrationStartDate: courseDetailCourse.registrationStartDate,
                                  registrationEndDate: courseDetailCourse.registrationEndDate,
                                  registrationLink: courseDetailCourse.registrationLink,
                                  preregistrationEnabled: courseDetailCourse.preregistrationEnabled,
                                  preregistrationStartDate: courseDetailCourse.preregistrationStartDate,
                                  preregistrationEndDate: courseDetailCourse.preregistrationEndDate,
                                  preregistrationLink: courseDetailCourse.preregistrationLink,
                                  totalPeriodFlexible: courseDetailCourse.totalPeriodFlexible,
                                  totalStartDate: courseDetailCourse.totalStartDate,
                                  totalEndDate: courseDetailCourse.totalEndDate,
                                  detailLink: courseDetailCourse.detailLink,
                                  slug: courseDetailCourse.slug,
                                  thumbnail: courseDetailCourse.thumbnail,
                                  partnerCompanies: [...courseDetailCourse.partnerCompanies],
                                  mentorNames: [...courseDetailCourse.mentorNames],
                                  instructorNames: [...courseDetailCourse.instructorNames],
                                });
                                setCourseBasicError(null);
                                setIsCourseBasicEditing(false);
                              }}
                            >
                              취소
                            </button>
                            <button type="button" className="business-course-page__section-button" onClick={() => void saveCourseBasicInfo()}>
                              저장
                            </button>
                          </>
                        ) : (
                          <button type="button" className="business-course-page__section-button" onClick={() => setIsCourseBasicEditing(true)}>
                            기본 정보 수정
                          </button>
                        )}
                      </div>
                    </div>

                    {!isCourseBasicEditing ? (
                      <div className="company-detail__panel">
                        <div className="company-detail__panel-title">기본 정보</div>
                        <div className="company-detail__info-list">
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">과정명</div>
                            <div className="company-detail__info-value">{courseDetailCourse.name}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">슬러그</div>
                            <div className="company-detail__info-value">{courseDetailCourse.slug || '미등록'}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">상세페이지 URL</div>
                            <div className="company-detail__info-value">{courseDetailCourse.detailLink || '미등록'}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">홈페이지 공개 여부</div>
                            <div className="company-detail__info-value">{courseDetailCourse.homepagePublic === 'public' ? '공개' : '비공개'}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">교육비</div>
                            <div className="company-detail__info-value">
                              {courseDetailCourse.feeMode === 'free'
                                ? '무료'
                                : `${courseDetailCourse.finalFee?.toLocaleString('ko-KR') ?? '0'}원${courseDetailCourse.discountRate !== null ? ` (할인율 ${courseDetailCourse.discountRate}%)` : ''}`}
                            </div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">교육 인원</div>
                            <div className="company-detail__info-value">{courseDetailCourse.studentCount !== null ? `${courseDetailCourse.studentCount.toLocaleString('ko-KR')}명` : '미정'}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">모집 목표 인원</div>
                            <div className="company-detail__info-value">{courseDetailCourse.goalCount !== null ? `${courseDetailCourse.goalCount.toLocaleString('ko-KR')}명` : '미정'}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">교육 대상</div>
                            <div className="company-detail__info-value">{courseDetailCourse.targetGroups.join(', ') || '미지정'}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">직무 분야</div>
                            <div className="company-detail__info-value">{courseDetailCourse.jobFields.join(', ') || '미지정'}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">정식 모집 기간</div>
                            <div className="company-detail__info-value">{formatCoursePeriod(courseDetailCourse.registrationStartDate, courseDetailCourse.registrationEndDate)}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">정식 모집 신청 링크</div>
                            <div className="company-detail__info-value">{courseDetailCourse.registrationLink || '미등록'}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">사전 모집 여부</div>
                            <div className="company-detail__info-value">{courseDetailCourse.preregistrationEnabled ? '진행' : '안 함'}</div>
                          </div>
                          {courseDetailCourse.preregistrationEnabled ? (
                            <>
                              <div className="company-detail__info-item">
                                <div className="company-detail__info-label">사전 모집 기간</div>
                                <div className="company-detail__info-value">{formatCoursePeriod(courseDetailCourse.preregistrationStartDate, courseDetailCourse.preregistrationEndDate)}</div>
                              </div>
                              <div className="company-detail__info-item">
                                <div className="company-detail__info-label">사전 모집 신청 링크</div>
                                <div className="company-detail__info-value">{courseDetailCourse.preregistrationLink || '미등록'}</div>
                              </div>
                            </>
                          ) : null}
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">총 교육기간</div>
                            <div className="company-detail__info-value">
                              {courseDetailCourse.totalPeriodFlexible ? '미정/상시' : formatCoursePeriod(courseDetailCourse.totalStartDate, courseDetailCourse.totalEndDate)}
                            </div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">구글 드라이브 링크</div>
                            <div className="company-detail__info-value">{courseDetailCourse.googleDriveLink || '미등록'}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">참여기업</div>
                            <div className="company-detail__info-value">{courseDetailCourse.partnerCompanies.join(', ') || '미지정'}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">멘토</div>
                            <div className="company-detail__info-value">{courseDetailCourse.mentorNames.join(', ') || '미지정'}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">강사</div>
                            <div className="company-detail__info-value">{courseDetailCourse.instructorNames.join(', ') || '미지정'}</div>
                          </div>
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">운영 담당자</div>
                            <div className="company-detail__info-value">
                              {courseDetailCourse.managerIds.map((managerId) => managerLookup.get(managerId)?.name ?? managerId).join(', ') || '미지정'}
                            </div>
                          </div>
                          {isInsideOutBrand ? (
                            <div className="company-detail__info-item">
                              <div className="company-detail__info-label">누적 수강생 수</div>
                              <div className="company-detail__info-value">{courseDetailCourse.cumulativeStudentCount !== null ? `${courseDetailCourse.cumulativeStudentCount.toLocaleString('ko-KR')}명` : '미정'}</div>
                            </div>
                          ) : null}
                          <div className="company-detail__info-item">
                            <div className="company-detail__info-label">마지막 업데이트</div>
                            <div className="company-detail__info-value">
                              {formatDateLabel(courseDetailCourse.updatedAt) || '기록 없음'} · {courseDetailCourse.recruitmentUpdatedBy || '운영자'}
                            </div>
                          </div>
                        </div>
                      </div>
                    ) : null}

                    {isCourseBasicEditing ? (
                      <div className="business-course-detail-dialog__edit-grid">
                        <label className="business-course-detail-dialog__edit-field business-course-detail-dialog__edit-field--wide">
                          <span>과정명 <span className="business-register-dialog__required">필수</span></span>
                          <input
                            type="text"
                            value={courseBasicDraft.name}
                            onChange={(event) => setCourseBasicDraft((current) => ({ ...current, name: event.target.value }))}
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field">
                          <span>교육 대상 <span className="business-register-dialog__required">필수</span></span>
                          <MultiDropdownSelect
                            label="교육 대상"
                            values={courseBasicDraft.targetGroups}
                            placeholder="교육 대상 선택"
                            options={(courseDetailBusiness.targetGroups.length ? courseDetailBusiness.targetGroups : BUSINESS_TARGET_OPTIONS).map((option) => ({
                              label: option,
                              value: option,
                            }))}
                            onChange={(nextValues) => setCourseBasicDraft((current) => ({ ...current, targetGroups: nextValues }))}
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field">
                          <span>직무 분야 <span className="business-register-dialog__required">필수</span></span>
                          <MultiDropdownSelect
                            label="직무 분야"
                            values={courseBasicDraft.jobFields}
                            placeholder="직무 분야 선택"
                            options={COURSE_JOB_FIELD_OPTIONS.map((option) => ({ label: option, value: option }))}
                            onChange={(nextValues) => setCourseBasicDraft((current) => ({ ...current, jobFields: nextValues }))}
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field">
                          <span>교육 인원 <span className="business-register-dialog__required">필수</span></span>
                          <input
                            type="text"
                            inputMode="numeric"
                            value={courseBasicDraft.studentCount}
                            onChange={(event) =>
                              setCourseBasicDraft((current) => ({
                                ...current,
                                studentCount: formatCurrency(event.target.value),
                              }))
                            }
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field">
                          <span>모집 목표 인원 <span className="business-register-dialog__required">필수</span></span>
                          <input
                            type="text"
                            inputMode="numeric"
                            value={courseBasicDraft.goalCount}
                            onChange={(event) =>
                              setCourseBasicDraft((current) => ({
                                ...current,
                                goalCount: formatCurrency(event.target.value),
                              }))
                            }
                          />
                        </label>
                        {isInsideOutBrand ? (
                          <label className="business-course-detail-dialog__edit-field">
                            <span>누적 수강생 수</span>
                            <input
                              type="text"
                              inputMode="numeric"
                              value={courseBasicDraft.cumulativeStudentCount}
                              onChange={(event) =>
                                setCourseBasicDraft((current) => ({
                                  ...current,
                                cumulativeStudentCount: formatCurrency(event.target.value),
                              }))
                            }
                          />
                        </label>
                        ) : null}
                        <label className="business-course-detail-dialog__edit-field business-course-detail-dialog__edit-field--wide">
                          <span>상세페이지 URL</span>
                          <input
                            type="url"
                            value={courseBasicDraft.detailLink}
                            onChange={(event) => setCourseBasicDraft((current) => ({ ...current, detailLink: event.target.value }))}
                            placeholder="https://..."
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field">
                          <span>슬러그</span>
                          <input
                            type="text"
                            value={courseBasicDraft.slug}
                            onChange={(event) => setCourseBasicDraft((current) => ({ ...current, slug: event.target.value }))}
                            placeholder="course-slug"
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field">
                          <span>썸네일 URL</span>
                          <input
                            type="url"
                            value={courseBasicDraft.thumbnail}
                            onChange={(event) => setCourseBasicDraft((current) => ({ ...current, thumbnail: event.target.value }))}
                            placeholder="https://..."
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field">
                          <span>홈페이지 공개 여부</span>
                          <select
                            value={courseBasicDraft.homepagePublic}
                            onChange={(event) =>
                              setCourseBasicDraft((current) => ({
                                ...current,
                                homepagePublic: event.target.value === 'public' ? 'public' : 'private',
                              }))
                            }
                          >
                            <option value="private">비공개</option>
                            <option value="public">공개</option>
                          </select>
                        </label>
                        <label className="business-course-detail-dialog__edit-field">
                          <span>정식 모집 시작일</span>
                          <input
                            type="date"
                            value={courseBasicDraft.registrationStartDate}
                            onChange={(event) => setCourseBasicDraft((current) => ({ ...current, registrationStartDate: event.target.value }))}
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field">
                          <span>정식 모집 종료일</span>
                          <input
                            type="date"
                            value={courseBasicDraft.registrationEndDate}
                            onChange={(event) => setCourseBasicDraft((current) => ({ ...current, registrationEndDate: event.target.value }))}
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field business-course-detail-dialog__edit-field--wide">
                          <span>정식 모집 신청 링크</span>
                          <input
                            type="url"
                            value={courseBasicDraft.registrationLink}
                            onChange={(event) => setCourseBasicDraft((current) => ({ ...current, registrationLink: event.target.value }))}
                            placeholder="https://..."
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field business-course-detail-dialog__edit-field--wide">
                          <span>사전 모집 여부</span>
                          <select
                            value={courseBasicDraft.preregistrationEnabled ? 'yes' : 'no'}
                            onChange={(event) =>
                              setCourseBasicDraft((current) => ({
                                ...current,
                                preregistrationEnabled: event.target.value === 'yes',
                              }))
                            }
                          >
                            <option value="no">안 함</option>
                            <option value="yes">진행</option>
                          </select>
                        </label>
                        {courseBasicDraft.preregistrationEnabled ? (
                          <>
                            <label className="business-course-detail-dialog__edit-field">
                              <span>사전 모집 시작일</span>
                              <input
                                type="date"
                                value={courseBasicDraft.preregistrationStartDate}
                                onChange={(event) => setCourseBasicDraft((current) => ({ ...current, preregistrationStartDate: event.target.value }))}
                              />
                            </label>
                            <label className="business-course-detail-dialog__edit-field">
                              <span>사전 모집 종료일</span>
                              <input
                                type="date"
                                value={courseBasicDraft.preregistrationEndDate}
                                onChange={(event) => setCourseBasicDraft((current) => ({ ...current, preregistrationEndDate: event.target.value }))}
                              />
                            </label>
                            <label className="business-course-detail-dialog__edit-field business-course-detail-dialog__edit-field--wide">
                              <span>사전 모집 신청 링크</span>
                              <input
                                type="url"
                                value={courseBasicDraft.preregistrationLink}
                                onChange={(event) => setCourseBasicDraft((current) => ({ ...current, preregistrationLink: event.target.value }))}
                                placeholder="https://..."
                              />
                            </label>
                          </>
                        ) : null}
                        <label className="business-course-detail-dialog__edit-field business-course-detail-dialog__edit-field--wide">
                          <span>총 교육일자 미정 또는 상시</span>
                          <select
                            value={courseBasicDraft.totalPeriodFlexible ? 'yes' : 'no'}
                            onChange={(event) =>
                              setCourseBasicDraft((current) => ({
                                ...current,
                                totalPeriodFlexible: event.target.value === 'yes',
                              }))
                            }
                          >
                            <option value="no">아니오</option>
                            <option value="yes">예</option>
                          </select>
                        </label>
                        {!courseBasicDraft.totalPeriodFlexible ? (
                          <>
                            <label className="business-course-detail-dialog__edit-field">
                              <span>총 교육 시작일</span>
                              <input
                                type="date"
                                value={courseBasicDraft.totalStartDate}
                                onChange={(event) => setCourseBasicDraft((current) => ({ ...current, totalStartDate: event.target.value }))}
                              />
                            </label>
                            <label className="business-course-detail-dialog__edit-field">
                              <span>총 교육 종료일</span>
                              <input
                                type="date"
                                value={courseBasicDraft.totalEndDate}
                                onChange={(event) => setCourseBasicDraft((current) => ({ ...current, totalEndDate: event.target.value }))}
                              />
                            </label>
                          </>
                        ) : null}
                        <label className="business-course-detail-dialog__edit-field business-course-detail-dialog__edit-field--wide">
                          <span>구글 드라이브 링크</span>
                          <input
                            type="url"
                            value={courseBasicDraft.googleDriveLink}
                            onChange={(event) => setCourseBasicDraft((current) => ({ ...current, googleDriveLink: event.target.value }))}
                            placeholder="https://drive.google.com/..."
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field">
                          <span>참여기업</span>
                          <input
                            type="text"
                            value={courseBasicDraft.partnerCompanies.join(', ')}
                            onChange={(event) =>
                              setCourseBasicDraft((current) => ({
                                ...current,
                                partnerCompanies: event.target.value.split(',').map((item) => item.trim()).filter(Boolean),
                              }))
                            }
                            placeholder="기업1, 기업2"
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field">
                          <span>멘토</span>
                          <input
                            type="text"
                            value={courseBasicDraft.mentorNames.join(', ')}
                            onChange={(event) =>
                              setCourseBasicDraft((current) => ({
                                ...current,
                                mentorNames: event.target.value.split(',').map((item) => item.trim()).filter(Boolean),
                              }))
                            }
                            placeholder="멘토1, 멘토2"
                          />
                        </label>
                        <label className="business-course-detail-dialog__edit-field">
                          <span>강사</span>
                          <input
                            type="text"
                            value={courseBasicDraft.instructorNames.join(', ')}
                            onChange={(event) =>
                              setCourseBasicDraft((current) => ({
                                ...current,
                                instructorNames: event.target.value.split(',').map((item) => item.trim()).filter(Boolean),
                              }))
                            }
                            placeholder="강사1, 강사2"
                          />
                        </label>
                      </div>
                    ) : null}
                    {courseBasicError ? <div className="business-register-dialog__error">{courseBasicError}</div> : null}
                  </div>
                ) : null}

                {courseDetailCourse && courseDetailBusiness && courseDetailTab === 'page' ? (
                  <div className="business-course-detail-dialog__page">
                    <section className="business-course-detail-dialog__page-section">
                      <div className="business-course-detail-dialog__section-head business-course-detail-dialog__section-head--split">
                        <div>
                          <strong>상세페이지 / 썸네일 / 배너 / FAQ</strong>
                          <span>상세페이지 URL, slug, 썸네일과 연결된 배너, FAQ를 확인합니다.</span>
                        </div>
                        <div className="business-course-page__section-actions">
                          {isCoursePageEditing ? (
                            <>
                              <button
                                type="button"
                                className="business-course-page__section-button business-course-page__section-button--ghost"
                                onClick={() => {
                                  setCoursePageDraft({
                                    detailLink: courseDetailCourse.detailLink,
                                    slug: courseDetailCourse.slug,
                                    thumbnail: courseDetailCourse.thumbnail,
                                  });
                                  setCoursePageError(null);
                                  setIsCoursePageEditing(false);
                                }}
                              >
                                취소
                              </button>
                              <button type="button" className="business-course-page__section-button" onClick={() => void saveCoursePageInfo()}>
                                저장
                              </button>
                            </>
                          ) : (
                            <button type="button" className="business-course-page__section-button" onClick={() => setIsCoursePageEditing(true)}>
                              상세페이지 수정
                            </button>
                          )}
                        </div>
                      </div>
                      {isCoursePageEditing ? (
                        <div className="business-course-detail-dialog__page-editor">
                          <label className="business-course-detail-dialog__edit-field business-course-detail-dialog__edit-field--wide">
                            <span>상세페이지 URL</span>
                            <input
                              type="url"
                              value={coursePageDraft.detailLink}
                              onChange={(event) => setCoursePageDraft((current) => ({ ...current, detailLink: event.target.value }))}
                              placeholder="https://..."
                            />
                          </label>
                          <label className="business-course-detail-dialog__edit-field business-course-detail-dialog__edit-field--wide">
                            <span>slug</span>
                            <input
                              type="text"
                              value={coursePageDraft.slug}
                              onChange={(event) => setCoursePageDraft((current) => ({ ...current, slug: event.target.value }))}
                              placeholder="course-slug"
                            />
                          </label>
                          <div className="business-course-detail-dialog__asset-grid business-course-detail-dialog__asset-grid--single">
                            <div className="business-course-detail-dialog__asset-card">
                              <span>썸네일</span>
                              <div className="business-course-detail-dialog__thumbnail-preview">
                                {coursePageDraft.thumbnail || courseDetailCourse.thumbnail ? (
                                  <img src={coursePageDraft.thumbnail || courseDetailCourse.thumbnail} alt="" className="business-course-detail-dialog__thumbnail-image" />
                                ) : (
                                  <div className="business-course-detail-dialog__thumbnail-placeholder">THUMB</div>
                                )}
                              </div>
                              <label className="business-course-detail-dialog__thumbnail-upload">
                                <span>이미지 업로드</span>
                                <input
                                  type="file"
                                  accept="image/*"
                                  onChange={(event) => {
                                    const file = event.target.files?.[0];
                                    if (!file) return;
                                    const reader = new FileReader();
                                    reader.onload = () => {
                                      setCoursePageDraft((current) => ({ ...current, thumbnail: String(reader.result ?? '') }));
                                    };
                                    reader.readAsDataURL(file);
                                  }}
                                />
                              </label>
                            </div>
                            <div className="business-course-detail-dialog__asset-card">
                              <span>배너</span>
                              <div className="business-course-detail-dialog__banner-preview">
                                <div className="business-course-detail-dialog__banner-preview-copy">
                                  <strong>{courseDetailCourse.name}</strong>
                                  <span>{courseDetailBusiness.name}</span>
                                </div>
                              </div>
                            </div>
                            <div className="business-course-detail-dialog__asset-card business-course-detail-dialog__asset-card--wide">
                              <span>FAQ</span>
                              <div className="business-course-detail-dialog__faq-list">
                                {buildBusinessFaqItems(courseDetailBusiness).map((item) => (
                                  <article key={item.q} className="business-course-detail-dialog__faq-item">
                                    <strong>{item.q}</strong>
                                    <p>{item.a}</p>
                                  </article>
                                ))}
                              </div>
                            </div>
                          </div>
                        </div>
                      ) : (
                        <div className="business-course-detail-dialog__page-view">
                          <div className="business-course-detail-dialog__info-grid business-course-detail-dialog__info-grid--page">
                            <div className="business-course-detail-dialog__info-block business-course-detail-dialog__info-block--wide">
                              <span>상세페이지 URL</span>
                              <strong>{courseDetailCourse.detailLink || '미등록'}</strong>
                            </div>
                            <div className="business-course-detail-dialog__info-block business-course-detail-dialog__info-block--wide">
                              <span>slug</span>
                              <strong>{courseDetailCourse.slug || '미등록'}</strong>
                            </div>
                          </div>

                          <div className="business-course-detail-dialog__asset-grid business-course-detail-dialog__asset-grid--single">
                            <div className="business-course-detail-dialog__asset-card">
                              <span>썸네일</span>
                              <div className="business-course-detail-dialog__thumbnail-preview">
                                {courseDetailCourse.thumbnail ? (
                                  <img src={courseDetailCourse.thumbnail} alt="" className="business-course-detail-dialog__thumbnail-image" />
                                ) : (
                                  <div className="business-course-detail-dialog__thumbnail-placeholder">THUMB</div>
                                )}
                              </div>
                            </div>

                          <div className="business-course-detail-dialog__asset-card">
                            <div className="business-course-detail-dialog__section-head business-course-detail-dialog__section-head--split">
                              <div>
                                <strong>배너</strong>
                                <span>이 교육과정과 연결된 배너를 확인하고 새 배너를 등록합니다.</span>
                              </div>
                              <div className="business-course-page__section-actions">
                                <button type="button" className="business-course-page__section-button" onClick={openCourseBannerDialog}>
                                  배너 추가
                                </button>
                              </div>
                            </div>
                            <div className="business-course-page__table-shell">
                              <table className="business-course-page__table business-course-page__table--compact business-course-detail-dialog__banner-table">
                                  <thead>
                                    <tr>
                                      <th>배너 제목</th>
                                      <th>타입</th>
                                      <th>이미지</th>
                                      <th>노출 기간</th>
                                      <th>공개 여부</th>
                                      <th>작성자</th>
                                      <th>업데이트일</th>
                                    </tr>
                                  </thead>
                                  <tbody>
                                    {courseBanners.filter((banner) => banner.linked_program_id === courseDetailCourse.id).length ? (
                                      courseBanners
                                        .filter((banner) => banner.linked_program_id === courseDetailCourse.id)
                                        .map((banner) => (
                                          <tr key={banner.id}>
                                            <td>{banner.title || '-'}</td>
                                            <td>{banner.type}</td>
                                            <td>
                                              <div className="business-course-detail-dialog__banner-images">
                                                <span>{banner.image_url ? 'PC' : '-'}</span>
                                                <span>{banner.mobile_image_url ? 'MO' : '-'}</span>
                                              </div>
                                            </td>
                                            <td>{banner.is_always_visible ? '상시 노출' : `${banner.display_start_at ?? '-'} ~ ${banner.display_end_at ?? '-'}`}</td>
                                            <td>{banner.is_hidden ? '숨김' : '공개'}</td>
                                            <td>{banner.author_name || banner.author_team || '-'}</td>
                                            <td>{formatDateLabel(banner.updated_at ?? '') || '-'}</td>
                                          </tr>
                                        ))
                                    ) : (
                                      <tr>
                                        <td colSpan={7} className="business-course-page__empty-cell">
                                          연결된 배너가 없습니다.
                                        </td>
                                      </tr>
                                    )}
                                  </tbody>
                              </table>
                            </div>
                          </div>
                          </div>
                          <section className="business-course-detail-dialog__faq-section">
                            <div className="business-course-detail-dialog__section-head business-course-detail-dialog__section-head--split">
                              <div>
                                <strong>FAQ</strong>
                                <span>이 교육과정에 연결된 FAQ를 관리합니다.</span>
                              </div>
                              <div className="business-course-page__section-actions">
                                <button type="button" className="business-course-page__section-button business-course-page__section-button--ghost" onClick={openCourseCategoryDialog}>
                                  카테고리 추가
                                </button>
                                <button type="button" className="business-course-page__section-button" onClick={() => openCourseFaqDialog('add')}>
                                  FAQ 추가
                                </button>
                              </div>
                            </div>

                            <div className="business-course-page__table-shell">
                              <table className="faq-page__table business-course-detail-dialog__faq-table">
                                <thead>
                                  <tr>
                                    <th className="faq-page__col--check">
                                      <input type="checkbox" checked={false} readOnly aria-label="전체 선택" />
                                    </th>
                                    <th className="faq-page__col--drag" />
                                    <th className="faq-page__col--order">카테고리 순서</th>
                                    <th>카테고리</th>
                                    <th>질문</th>
                                    <th>답변 일부</th>
                                    <th>공개 여부</th>
                                    <th className="faq-page__col--actions">더보기</th>
                                  </tr>
                                </thead>
                                <tbody>
                                  {courseFaqRowsWithCategory.length ? (
                                    courseFaqRowsWithCategory.map((row) => (
                                      <tr key={row.id} className="faq-page__row" onClick={() => openCourseFaqDialog('edit', row.id)}>
                                        <td onClick={(event) => event.stopPropagation()}>
                                          <input type="checkbox" aria-label={`${row.question} 선택`} />
                                        </td>
                                        <td onClick={(event) => event.stopPropagation()}>
                                          <button type="button" className="faq-page__drag-handle" aria-label="순서 이동">
                                            <span />
                                            <span />
                                            <span />
                                          </button>
                                        </td>
                                        <td>{row.order}</td>
                                        <td>{row.categoryName}</td>
                                        <td>
                                          <div className="faq-page__question">{row.question}</div>
                                        </td>
                                        <td>
                                          <div className="faq-page__answer">{getCourseFaqSnippet(row.answer)}</div>
                                        </td>
                                        <td onClick={(event) => event.stopPropagation()}>
                                          <button
                                            type="button"
                                            className={`faq-page__visibility-switch ${row.is_hidden ? '' : 'faq-page__visibility-switch--active'}`}
                                            aria-pressed={!row.is_hidden}
                                            aria-label={`FAQ ${row.is_hidden ? '비공개' : '공개'} 전환`}
                                            onClick={(event) => {
                                              event.stopPropagation();
                                              void handleToggleCourseFaqHidden(row.id);
                                            }}
                                          >
                                            <span className="faq-page__visibility-switch-copy">
                                              <span className="faq-page__visibility-switch-title">공개 여부</span>
                                              <span className="faq-page__visibility-switch-state">{row.is_hidden ? '비공개' : '공개'}</span>
                                            </span>
                                            <span className="faq-page__visibility-switch-track" aria-hidden="true">
                                              <span className="faq-page__visibility-switch-thumb" />
                                            </span>
                                          </button>
                                        </td>
                                        <td onClick={(event) => event.stopPropagation()}>
                                          <div className="faq-page__more">
                                            <button
                                              type="button"
                                              className="faq-page__more-button"
                                              onClick={(event) => {
                                                event.stopPropagation();
                                                setCourseFaqMoreMenuId((current) => (current === row.id ? null : row.id));
                                              }}
                                            >
                                              더보기
                                            </button>
                                            {courseFaqMoreMenuId === row.id ? (
                                              <div className="faq-page__more-menu" onClick={(event) => event.stopPropagation()} onMouseDown={(event) => event.stopPropagation()}>
                                                <button type="button" onClick={() => openCourseFaqDialog('edit', row.id)}>
                                                  정보 편집
                                                </button>
                                                <button type="button" onClick={() => void handleDuplicateCourseFaq(row.id)}>
                                                  복제
                                                </button>
                                                <button type="button" className="faq-page__more-menu--danger" onClick={() => void handleDeleteCourseFaq(row.id)}>
                                                  삭제
                                                </button>
                                              </div>
                                            ) : null}
                                          </div>
                                        </td>
                                      </tr>
                                    ))
                                  ) : (
                                    <tr>
                                      <td colSpan={8}>
                                        <div className="faq-page__empty">표시할 FAQ가 없습니다.</div>
                                      </td>
                                    </tr>
                                  )}
                                </tbody>
                              </table>
                            </div>
                          </section>
                        </div>
                      )}
                      {coursePageError ? <div className="business-register-dialog__error">{coursePageError}</div> : null}
                    </section>
                  </div>
                ) : null}

                {courseFaqCategoryDialogOpen ? (
                  <div className="faq-dialog faq-dialog--category" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && setCourseFaqCategoryDialogOpen(false)}>
                    <div className="faq-dialog__panel" role="dialog" aria-modal="true" aria-label="교육과정 FAQ 카테고리 추가">
                      <div className="faq-dialog__header">
                        <div>
                          <div className="faq-dialog__eyebrow">카테고리 추가</div>
                          <h2 className="faq-dialog__title">{courseDetailCourse?.name ?? '교육과정'} FAQ 카테고리</h2>
                        </div>
                        <button type="button" className="faq-dialog__close" onClick={() => setCourseFaqCategoryDialogOpen(false)}>
                          ×
                        </button>
                      </div>
                      <div className="faq-dialog__body">
                        <div className="faq-dialog__category-create-row faq-dialog__category-create-row--input">
                          <label className="faq-dialog__field faq-dialog__field--grow">
                            <span>카테고리명</span>
                            <input
                              value={courseFaqCategoryNameDraft}
                              onChange={(event) => setCourseFaqCategoryNameDraft(event.target.value)}
                              placeholder="카테고리명을 입력하세요"
                            />
                          </label>
                          <button type="button" className="faq-dialog__inline-button faq-dialog__inline-button--add" onClick={() => void saveCourseFaqCategory({ keepOpen: true })}>
                            추가
                          </button>
                        </div>
                        {courseFaqCategoryError ? <div className="faq-dialog__error faq-dialog__error--category">{courseFaqCategoryError}</div> : null}
                        <div className="faq-dialog__category-list">
                          {courseFaqCategories.map((category) => (
                            <div
                              key={category.id}
                              className="faq-dialog__category-item"
                              draggable
                              onDragStart={() => setCourseFaqCategoryDraggingId(category.id)}
                              onDragOver={(event) => event.preventDefault()}
                              onDrop={() => {
                                if (courseFaqCategoryDraggingId) {
                                  reorderCourseFaqCategories(courseFaqCategoryDraggingId, category.id);
                                  setCourseFaqCategoryDraggingId(null);
                                }
                              }}
                              onDragEnd={() => setCourseFaqCategoryDraggingId(null)}
                            >
                              <div className="faq-dialog__category-item-head">
                                <div className="faq-dialog__category-item-head-copy">
                                  <button type="button" className="faq-dialog__category-drag" aria-label="카테고리 순서 이동" draggable onDragStart={() => setCourseFaqCategoryDraggingId(category.id)}>
                                    <img src="/assets/order.svg" alt="" aria-hidden="true" />
                                  </button>
                                  <strong>
                                    {category.sort_order ?? 0}. {category.name}
                                  </strong>
                                </div>
                                <button type="button" className="faq-dialog__category-delete" onClick={() => requestDeleteCourseFaqCategory(category)}>
                                  삭제
                                </button>
                              </div>
                              <div className="faq-dialog__category-meta-text">
                                <span>등록일자 {formatDateLabel(category.created_at ?? '') || '-'}</span>
                                <span>등록한 사람 {category.author_name || '-'}</span>
                                <span>업데이트일자 {formatDateLabel(category.updated_at ?? '') || '-'}</span>
                                <span>업데이트한 사람 {category.author_name || '-'}</span>
                              </div>
                            </div>
                          ))}
                        </div>
                      </div>
                      <div className="faq-dialog__actions">
                        <button type="button" className="faq-dialog__secondary" onClick={() => setCourseFaqCategoryDialogOpen(false)}>
                          취소
                        </button>
                        <button type="button" className="faq-dialog__primary" onClick={() => void saveCourseFaqCategory()}>
                          저장
                        </button>
                      </div>
                    </div>
                  </div>
                ) : null}

      {pendingCourseFaqCategoryDelete
        ? createPortal(
            <TagDialog
              className="company-tag-dialog--faq-category-delete"
              titleId="course-faq-category-delete-dialog-title"
              eyebrow="카테고리 삭제"
              title="삭제하시겠습니까?"
              description={`"${pendingCourseFaqCategoryDelete.name}" 카테고리를 삭제합니다.`}
              isRemoval
              showField={false}
              value=""
              confirmLabel="확인"
              onChange={() => undefined}
              onClose={() => setPendingCourseFaqCategoryDelete(null)}
              onConfirm={() => void confirmDeleteCourseFaqCategory()}
            />,
            document.body,
          )
        : null}

                {courseFaqDialogState ? (
                  <div className="faq-dialog faq-dialog--faq" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && setCourseFaqDialogState(null)}>
                    <div className="faq-dialog__panel faq-dialog__panel--large" role="dialog" aria-modal="true" aria-label="교육과정 FAQ 추가 및 수정">
                      <div className="faq-dialog__header">
                        <div>
                          <div className="faq-dialog__eyebrow">
                            FAQ {courseFaqDialogState.mode === 'edit' ? '수정' : courseFaqDialogState.mode === 'duplicate' ? '복제' : '추가'}
                          </div>
                          <h2 className="faq-dialog__title">{courseDetailCourse?.name ?? '교육과정'} FAQ</h2>
                        </div>
                        <button type="button" className="faq-dialog__close" onClick={() => setCourseFaqDialogState(null)}>
                          ×
                        </button>
                      </div>
                      <div className="faq-dialog__body faq-dialog__body--grid">
                        <div className="faq-dialog__left">
                          <label className="faq-dialog__field">
                            <span>카테고리</span>
                            <div className="faq-dialog__category-picker">
                              <select value={courseFaqCategoryDraftId} onChange={(event) => setCourseFaqCategoryDraftId(event.target.value)}>
                                <option value="">카테고리 선택</option>
                                {courseFaqCategories.map((category) => (
                                  <option key={category.id} value={category.id}>
                                    {category.sort_order ?? 0}. {category.name}
                                  </option>
                                ))}
                              </select>
                              <button type="button" className="faq-dialog__inline-button" onClick={openCourseCategoryDialog}>
                                카테고리 추가
                              </button>
                            </div>
                          </label>
                          <label className="faq-dialog__field">
                            <span>질문</span>
                            <input value={courseFaqQuestionDraft} onChange={(event) => setCourseFaqQuestionDraft(event.target.value)} placeholder="질문을 입력하세요" />
                          </label>
                          <label className="faq-dialog__field">
                            <span>답변</span>
                            <textarea
                              className="faq-dialog__answer-textarea"
                              value={courseFaqAnswerDraft}
                              onChange={(event) => setCourseFaqAnswerDraft(normalizeFaqAnswerInput(event.target.value))}
                              placeholder="답변을 입력하세요"
                              rows={12}
                            />
                          </label>
                        </div>
                        <div className="faq-dialog__right">
                          <button
                            type="button"
                            className={`business-course-dialog__switch ${!courseFaqIsHiddenDraft ? 'business-course-dialog__switch--active' : ''}`}
                            onClick={() => setCourseFaqIsHiddenDraft((current) => !current)}
                            aria-pressed={!courseFaqIsHiddenDraft}
                          >
                            <span className="business-course-dialog__switch-copy">
                              <span className="business-course-dialog__switch-title">FAQ 공개</span>
                              <span className="business-course-dialog__switch-state">{courseFaqIsHiddenDraft ? '비공개' : '공개'}</span>
                            </span>
                            <span className="business-course-dialog__switch-track" aria-hidden="true">
                              <span className="business-course-dialog__switch-thumb" />
                            </span>
                          </button>
                          <div className="faq-dialog__helper">질문, 답변, 공개 여부를 설정한 뒤 저장합니다.</div>
                          <div className="faq-dialog__preview">
                            <div className="faq-dialog__preview-title">미리보기</div>
                            <strong>{courseFaqQuestionDraft || '질문이 표시됩니다.'}</strong>
                            <div className="faq-dialog__preview-answer">{courseFaqAnswerDraft || '답변이 표시됩니다.'}</div>
                          </div>
                        </div>
                      </div>
                      {courseFaqError ? <div className="business-register-dialog__error">{courseFaqError}</div> : null}
                      <div className="faq-dialog__actions">
                        <button type="button" className="faq-dialog__secondary" onClick={() => setCourseFaqDialogState(null)}>
                          취소
                        </button>
                        <button type="button" className="faq-dialog__primary" onClick={() => void saveCourseFaq()}>
                          저장
                        </button>
                      </div>
                    </div>
                  </div>
                ) : null}

                {courseDetailTab === 'applicants' ? (
                  <div className="business-course-page__list-tabs">
                    <div className="business-course-page__chip-row">
                      <button
                        type="button"
                        className={`business-course-page__chip ${courseApplicantChip === 'pre' ? 'business-course-page__chip--active' : ''}`}
                        onClick={() => setCourseApplicantChip('pre')}
                      >
                        사전 모집 지원자 <span>{courseApplicantRowsByChip.pre.length}</span>
                      </button>
                      <button
                        type="button"
                        className={`business-course-page__chip ${courseApplicantChip === 'formal' ? 'business-course-page__chip--active' : ''}`}
                        onClick={() => setCourseApplicantChip('formal')}
                      >
                        정식 모집 지원자 <span>{courseApplicantRowsByChip.formal.length}</span>
                      </button>
                    </div>

                    {courseApplicantChip === 'formal' ? (
                      <div className="business-course-page__chip-row business-course-page__chip-row--sub">
                        {formalApplicantStageOptions.map((option) => {
                          const count = formalApplicantRows.filter((row) => row.normalizedStage === option.value).length;
                          const isActive = courseFormalApplicantStageChip === option.value;
                          return (
                            <button
                              key={option.value}
                              type="button"
                              className={`business-course-page__chip ${isActive ? 'business-course-page__chip--active' : ''}`}
                              onClick={() => setCourseFormalApplicantStageChip(option.value)}
                            >
                              {option.label} <span>{count}</span>
                            </button>
                          );
                        })}
                      </div>
                    ) : null}

                    <div className="business-course-page__list-toolbar">
                      <div className="business-course-detail-dialog__section-head">
                        <strong>{courseApplicantChip === 'formal' ? '정식 모집 지원자' : '사전 모집 지원자'}</strong>
                        <span>{selectedCourseApplicantRows.length}명</span>
                      </div>
                      <div className="business-course-page__list-actions">
                        {courseApplicantChip === 'formal' ? (
                          <button type="button" className="member-page__secondary-button" onClick={openCourseStagesDialog}>
                            모집 전형 설정
                          </button>
                        ) : null}
                        <button
                          type="button"
                          className="member-page__secondary-button"
                          onClick={() =>
                            downloadCourseApplicantExcel(
                              selectedCourseApplicantDownloadRows.length ? selectedCourseApplicantDownloadRows : selectedCourseApplicantRows,
                            )
                          }
                        >
                          {getApplicantExcelButtonLabel(selectedCourseApplicantDownloadRows.length)}
                        </button>
                        {courseApplicantChip === 'formal' ? (
                          <button type="button" className="member-page__secondary-button" onClick={downloadFormalApplicantExcelTemplate}>
                            엑셀 템플릿 다운로드
                          </button>
                        ) : null}
                        {courseApplicantChip === 'formal' ? (
                          <button type="button" className="member-page__primary-button" onClick={openFormalApplicantUploadDialog}>
                            정식 지원자 업로드
                          </button>
                        ) : null}
                      </div>
                    </div>
                    <PaginationControls
                      totalCount={selectedCourseApplicantRows.length}
                      pageSize={courseApplicantPageSize}
                      currentPage={courseApplicantCurrentPage}
                      pageCount={courseApplicantPageCount}
                      startIndex={courseApplicantStartIndex}
                      endIndex={courseApplicantEndIndex}
                      hasPreviousPage={hasPreviousCourseApplicantPage}
                      hasNextPage={hasNextCourseApplicantPage}
                      onPageSizeChange={setCourseApplicantPageSize}
                      onPreviousPage={goToPreviousCourseApplicantPage}
                      onNextPage={goToNextCourseApplicantPage}
                      label="교육과정 지원자 페이지네이션"
                      className="business-course-page__pagination"
                    />

                    {courseApplicantLoadWarning ? <div className="member-page__alert member-page__alert--warning">{courseApplicantLoadWarning}</div> : null}
                    {courseApplicantLoading ? <div className="business-course-page__infinite-loading">불러오는 중...</div> : null}

                    <div className="business-course-page__table-shell">
                      <table className="business-course-page__table">
                        <thead>
                          {courseApplicantChip === 'pre' ? (
                            <tr>
                              <th className="member-page__th member-page__th--check">
                                  <input
                                    type="checkbox"
                                    aria-label="현재 목록 전체 선택"
                                    checked={
                                    visibleCourseApplicantRows.length > 0 &&
                                    visibleCourseApplicantRows.every((row) => courseApplicantSelectedIds.includes(row.id))
                                  }
                                  ref={(element) => {
                                    if (element) {
                                      const selectedCount = visibleCourseApplicantRows.filter((row) => courseApplicantSelectedIds.includes(row.id)).length;
                                      element.indeterminate = selectedCount > 0 && selectedCount < visibleCourseApplicantRows.length;
                                    }
                                  }}
                                  onChange={(event) => {
                                    const nextChecked = event.target.checked;
                                    setCourseApplicantSelectedIds((current) => {
                                      const visibleIds = visibleCourseApplicantRows.map((row) => row.id);
                                      if (!nextChecked) {
                                        return current.filter((id) => !visibleIds.includes(id));
                                      }
                                      return Array.from(new Set([...current, ...visibleIds]));
                                    });
                                  }}
                                />
                              </th>
                              <th>이름</th>
                              <th>생년월일 및 나이</th>
                              <th>전화번호</th>
                              <th>이메일</th>
                              <th>지원경로</th>
                              <th>지원일</th>
                              <th>태그/메모</th>
                              <th>문자 전송 이력</th>
                              <th>프로필 보기</th>
                            </tr>
                          ) : (
                            <tr>
                              <th className="member-page__th member-page__th--check">
                                  <input
                                    type="checkbox"
                                    aria-label="현재 목록 전체 선택"
                                    checked={
                                    visibleCourseApplicantRows.length > 0 &&
                                    visibleCourseApplicantRows.every((row) => courseApplicantSelectedIds.includes(row.id))
                                  }
                                  ref={(element) => {
                                    if (element) {
                                      const selectedCount = visibleCourseApplicantRows.filter((row) => courseApplicantSelectedIds.includes(row.id)).length;
                                      element.indeterminate = selectedCount > 0 && selectedCount < visibleCourseApplicantRows.length;
                                    }
                                  }}
                                  onChange={(event) => {
                                    const nextChecked = event.target.checked;
                                    setCourseApplicantSelectedIds((current) => {
                                      const visibleIds = visibleCourseApplicantRows.map((row) => row.id);
                                      if (!nextChecked) {
                                        return current.filter((id) => !visibleIds.includes(id));
                                      }
                                      return Array.from(new Set([...current, ...visibleIds]));
                                    });
                                  }}
                                />
                              </th>
                              <th>이름</th>
                              <th>전화번호</th>
                              <th>이메일</th>
                              <th>모집전형 상태</th>
                              <th>가입여부</th>
                              <th>지원일</th>
                              <th>태그/메모</th>
                              <th>지원 내용</th>
                              <th>프로필 보기</th>
                            </tr>
                          )}
                        </thead>
                        <tbody>
                          {!selectedCourseApplicantRows.length && !courseApplicantLoading ? (
                            <tr>
                              <td className="business-course-page__empty" colSpan={courseApplicantChip === 'pre' ? 10 : 10}>
                                {courseApplicantChip === 'formal'
                                  ? '현재 조건에 맞는 정식 모집 지원자가 없습니다.'
                                  : '현재 조건에 맞는 사전 모집 지원자가 없습니다.'}
                              </td>
                            </tr>
                          ) : null}

                          {visibleCourseApplicantRows.map((row) => {
                            const linkedMember =
                              (row.linkedMemberId ? courseApplicantLinkedMemberById.get(row.linkedMemberId) ?? null : null) ??
                              courseApplicantLinkedMemberByContact.get(`${row.name.trim()}|${row.phone.replace(/[^\d]/g, '')}`) ??
                              null;
                            const isSelected = courseApplicantSelectedIds.includes(row.id);
                            const isTagged = linkedMember?.tagValue === 'marked';

                            return courseApplicantChip === 'pre' ? (
                              <tr key={row.id} className={isSelected ? 'member-page__row member-page__row--selected' : 'member-page__row'}>
                                <td className="member-page__td">
                                  <label className="selection-checkbox" onClick={(event) => event.stopPropagation()}>
                                    <input
                                      type="checkbox"
                                      checked={isSelected}
                                      onChange={(event) => {
                                        const nextChecked = event.target.checked;
                                        setCourseApplicantSelectedIds((current) =>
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
                                  </div>
                                </td>
                                <td className="member-page__td">
                                  <span className="member-page__meta">
                                    {row.age === null ? '-' : `${row.ageLabel} / ${linkedMember?.birthDateLabel || '-'}`}
                                  </span>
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
                                          showSaveModal('복사되었습니다.');
                                          void navigator.clipboard.writeText(row.phone).catch(() => {});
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
                                          showSaveModal('복사되었습니다.');
                                          void navigator.clipboard.writeText(row.email).catch(() => {});
                                        }}
                                      >
                                        <img src="/assets/copy.svg" alt="" aria-hidden="true" className="company-detail__copy-icon" />
                                      </button>
                                    ) : null}
                                  </div>
                                </td>
                                <td className="member-page__td">
                                  <span className="member-page__chip">{row.referralSource}</span>
                                </td>
                                <td className="member-page__td">
                                  <span className="member-page__meta">{row.appliedAtLabel}</span>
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
                                      stopPropagation
                                      onClick={() =>
                                        linkedMember
                                          ? openCourseApplicantTagDialog(linkedMember.id, !isTagged)
                                          : showSaveModal('연결된 가입 회원이 없습니다.')
                                      }
                                    />

                                    <div
                                      ref={(node) => {
                                        courseApplicantMemoActionRefs.current[row.id] = node;
                                      }}
                                      className={`company-card__reply-wrap ${courseApplicantActiveMemoMemberId === row.id ? 'company-card__reply-wrap--open' : ''}`}
                                      onMouseEnter={() => {
                                        clearCourseApplicantMemoHideTimer();
                                        setCourseApplicantActiveMemoMemberId(row.id);
                                        window.requestAnimationFrame(() => updateCourseApplicantMemoPopoverPosition(row.id));
                                      }}
                                      onMouseLeave={scheduleCourseApplicantMemoPopoverClose}
                                    >
                                      <button
                                        type="button"
                                        className="company-card__reply-count"
                                        aria-label={`${row.name} 메모 ${linkedMember?.memos?.length ?? 0}개 보기`}
                                        aria-expanded={courseApplicantActiveMemoMemberId === row.id}
                                        onClick={() => openCourseApplicantMemoPopover(row.id)}
                                      >
                                        <img src="/assets/chat.svg" alt="" aria-hidden="true" className="company-card__reply-icon" />
                                        <span>{linkedMember?.memos?.length ?? 0}</span>
                                      </button>

                                      {courseApplicantActiveMemoMemberId === row.id && courseApplicantMemoPopoverPosition
                                        ? createPortal(
                                            <div
                                              className="company-card__reply-popover company-card__reply-popover--floating"
                                              role="tooltip"
                                              style={
                                                {
                                                  position: 'fixed',
                                                  left: `${courseApplicantMemoPopoverPosition.left}px`,
                                                  top: `${courseApplicantMemoPopoverPosition.top}px`,
                                                  maxHeight: `${courseApplicantMemoPopoverPosition.maxHeight}px`,
                                                  opacity: 1,
                                                  transform: 'none',
                                                  pointerEvents: 'auto',
                                                } as CSSProperties
                                              }
                                              onMouseEnter={clearCourseApplicantMemoHideTimer}
                                              onMouseLeave={scheduleCourseApplicantMemoPopoverClose}
                                            >
                                              <div className="company-card__reply-popover-head">
                                                <div className="company-card__reply-popover-title">메모</div>
                                        <button
                                          type="button"
                                          className="company-card__reply-add"
                                          onClick={() => (linkedMember ? openCourseApplicantMemoDialog(linkedMember.id) : showSaveModal('연결된 가입 회원이 없습니다.'))}
                                        >
                                          메모 추가
                                        </button>
                                              </div>
                                              {linkedMember?.memos?.length ? (
                                                <div className="company-card__reply-popover-list">
                                                  {linkedMember.memos.map((memo) => {
                                                    const isMine = memo.authorId === currentUser?.id;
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
                                                            <button type="button" onClick={() => openCourseApplicantMemoDialog(linkedMember.id, memo)}>
                                                              수정
                                                            </button>
                                                            <button type="button" onClick={() => void deleteCourseApplicantMemo(linkedMember.id, memo.id)}>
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
                                  <span className="member-page__chip">{row.smsHistoryLabel}</span>
                                </td>
                                <td className="member-page__td">
                                      <button
                                        type="button"
                                        className="member-page__secondary-button business-course-page__profile-button"
                                        onClick={(event) => {
                                          event.stopPropagation();
                                          openCourseMemberDetailInTopTab(
                                            linkedMember?.id ?? row.linkedMemberId ?? row.userId ?? null,
                                            linkedMember?.name ?? row.name,
                                          );
                                        }}
                                      >
                                        프로필 보기
                                  </button>
                                </td>
                              </tr>
                            ) : (
                              <tr key={row.id}>
                                <td className="member-page__td">
                                  <label className="selection-checkbox" onClick={(event) => event.stopPropagation()}>
                                    <input
                                      type="checkbox"
                                      checked={courseApplicantSelectedIds.includes(row.id)}
                                      onChange={(event) => {
                                        const nextChecked = event.target.checked;
                                        setCourseApplicantSelectedIds((current) =>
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
                                    <span className="member-page__meta">{row.programName}</span>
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
                                          showSaveModal('복사되었습니다.');
                                          void navigator.clipboard.writeText(row.phone).catch(() => {});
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
                                          showSaveModal('복사되었습니다.');
                                          void navigator.clipboard.writeText(row.email).catch(() => {});
                                        }}
                                      >
                                        <img src="/assets/copy.svg" alt="" aria-hidden="true" className="company-detail__copy-icon" />
                                      </button>
                                    ) : null}
                                  </div>
                                </td>
                                <td className="member-page__td">
                                  <select
                                    className="business-course-page__stage-select"
                                    value={normalizeFormalApplicantStage(row.stage)}
                                    onChange={(event) => {
                                      event.stopPropagation();
                                      void updateFormalApplicantStage(row.id, event.target.value as CourseFormalStageValue);
                                    }}
                                    onClick={(event) => event.stopPropagation()}
                                  >
                                    {formalApplicantStageOptions.map((option) => (
                                      <option key={option.value} value={option.value}>
                                        {option.label}
                                      </option>
                                    ))}
                                  </select>
                                </td>
                                <td className="member-page__td">
                                  <span className={`member-page__chip ${row.signupStatus === '가입 완료' ? 'member-page__chip--active' : ''}`}>{row.signupStatus}</span>
                                </td>
                                <td className="member-page__td">
                                  <span className="member-page__meta">{row.appliedAtLabel}</span>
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
                                      stopPropagation
                                      onClick={() =>
                                        linkedMember
                                          ? openCourseApplicantTagDialog(linkedMember.id, !isTagged)
                                          : showSaveModal('연결된 가입 회원이 없습니다.')
                                      }
                                    />

                                    <div
                                      ref={(node) => {
                                        courseApplicantMemoActionRefs.current[row.id] = node;
                                      }}
                                      className={`company-card__reply-wrap ${courseApplicantActiveMemoMemberId === row.id ? 'company-card__reply-wrap--open' : ''}`}
                                      onMouseEnter={() => {
                                        clearCourseApplicantMemoHideTimer();
                                        setCourseApplicantActiveMemoMemberId(row.id);
                                        window.requestAnimationFrame(() => updateCourseApplicantMemoPopoverPosition(row.id));
                                      }}
                                      onMouseLeave={scheduleCourseApplicantMemoPopoverClose}
                                    >
                                      <button
                                        type="button"
                                        className="company-card__reply-count"
                                        aria-label={`${row.name} 메모 ${linkedMember?.memos?.length ?? 0}개 보기`}
                                        aria-expanded={courseApplicantActiveMemoMemberId === row.id}
                                        onClick={() => openCourseApplicantMemoPopover(row.id)}
                                      >
                                        <img src="/assets/chat.svg" alt="" aria-hidden="true" className="company-card__reply-icon" />
                                        <span>{linkedMember?.memos?.length ?? 0}</span>
                                      </button>

                                      {courseApplicantActiveMemoMemberId === row.id && courseApplicantMemoPopoverPosition
                                        ? createPortal(
                                            <div
                                              className="company-card__reply-popover company-card__reply-popover--floating"
                                              role="tooltip"
                                              style={
                                                {
                                                  position: 'fixed',
                                                  left: `${courseApplicantMemoPopoverPosition.left}px`,
                                                  top: `${courseApplicantMemoPopoverPosition.top}px`,
                                                  maxHeight: `${courseApplicantMemoPopoverPosition.maxHeight}px`,
                                                  opacity: 1,
                                                  transform: 'none',
                                                  pointerEvents: 'auto',
                                                } as CSSProperties
                                              }
                                              onMouseEnter={clearCourseApplicantMemoHideTimer}
                                              onMouseLeave={scheduleCourseApplicantMemoPopoverClose}
                                            >
                                              <div className="company-card__reply-popover-head">
                                                <div className="company-card__reply-popover-title">메모</div>
                                                <button
                                                  type="button"
                                                  className="company-card__reply-add"
                                                  onClick={() => (linkedMember ? openCourseApplicantMemoDialog(linkedMember.id) : showSaveModal('연결된 가입 회원이 없습니다.'))}
                                                >
                                                  메모 추가
                                                </button>
                                              </div>
                                              {linkedMember?.memos?.length ? (
                                                <div className="company-card__reply-popover-list">
                                                  {linkedMember.memos.map((memo) => {
                                                    const isMine = memo.authorId === currentUser?.id;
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
                                                            <button type="button" onClick={() => openCourseApplicantMemoDialog(linkedMember.id, memo)}>
                                                              수정
                                                            </button>
                                                            <button type="button" onClick={() => void deleteCourseApplicantMemo(linkedMember.id, memo.id)}>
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
                                  <div className="business-course-page__form-data-list">
                                    {row.formDataItems.length ? (
                                      row.formDataItems.map((item, index) => (
                                        <div key={`${row.id}-form-${index}`} className="business-course-page__form-data-item">
                                          <strong>{item.question || '질문 없음'}</strong>
                                          <span>{item.answer || '-'}</span>
                                        </div>
                                      ))
                                    ) : (
                                      <span className="member-page__meta">-</span>
                                    )}
                                  </div>
                                </td>
                                <td className="member-page__td">
                                      <button
                                        type="button"
                                        className="member-page__secondary-button business-course-page__profile-button"
                                        onClick={(event) => {
                                          event.stopPropagation();
                                          openCourseMemberDetailInTopTab(
                                            linkedMember?.id ?? row.linkedMemberId ?? row.userId ?? null,
                                            linkedMember?.name ?? row.name,
                                          );
                                        }}
                                      >
                                        프로필 보기
                                  </button>
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  </div>
                ) : null}

                {courseDetailTab === 'students' ? (
                  <section className="business-course-page__list-section">
                    <div className="business-course-page__list-toolbar">
                      <div className="business-course-detail-dialog__section-head">
                        <strong>수강생 리스트</strong>
                        <span>{courseStudentRows.length}명</span>
                      </div>
                      <div className="business-course-page__list-actions">
                        <button
                          type="button"
                          className="member-page__secondary-button"
                          onClick={() => downloadCourseStudentExcel(selectedCourseStudentDownloadRows.length ? selectedCourseStudentDownloadRows : courseStudentRows)}
                        >
                          {selectedCourseStudentDownloadRows.length > 0
                            ? `선택 엑셀로 다운로드(${selectedCourseStudentDownloadRows.length})`
                            : '엑셀로 전체 다운로드'}
                        </button>
                        <button type="button" className="member-page__secondary-button" onClick={downloadStudentExcelTemplate}>
                          엑셀 템플릿 다운로드
                        </button>
                        <button type="button" className="member-page__primary-button" onClick={openStudentUploadDialog}>
                          수강생 업로드
                        </button>
                      </div>
                    </div>
                    <PaginationControls
                      totalCount={courseStudentRows.length}
                      pageSize={courseStudentPageSize}
                      currentPage={courseStudentCurrentPage}
                      pageCount={courseStudentPageCount}
                      startIndex={courseStudentStartIndex}
                      endIndex={courseStudentEndIndex}
                      hasPreviousPage={hasPreviousCourseStudentPage}
                      hasNextPage={hasNextCourseStudentPage}
                      onPageSizeChange={setCourseStudentPageSize}
                      onPreviousPage={goToPreviousCourseStudentPage}
                      onNextPage={goToNextCourseStudentPage}
                      label="수강생 페이지네이션"
                      className="business-course-page__pagination"
                    />
                    <div className="business-course-page__table-shell">
                      <table className="business-course-page__table">
                        <thead>
                          <tr>
                            <th className="member-page__th member-page__th--check">
                              <input
                                type="checkbox"
                                aria-label="현재 수강생 목록 전체 선택"
                                checked={visibleCourseStudentRows.length > 0 && visibleCourseStudentRows.every((row) => courseStudentSelectedIds.includes(row.id))}
                                ref={(element) => {
                                  if (element) {
                                    const selectedCount = visibleCourseStudentRows.filter((row) => courseStudentSelectedIds.includes(row.id)).length;
                                    element.indeterminate = selectedCount > 0 && selectedCount < visibleCourseStudentRows.length;
                                  }
                                }}
                                onChange={(event) => {
                                  const nextChecked = event.target.checked;
                                  setCourseStudentSelectedIds((current) => {
                                    const visibleIds = visibleCourseStudentRows.map((row) => row.id);
                                    if (!nextChecked) {
                                      return current.filter((id) => !visibleIds.includes(id));
                                    }
                                    return Array.from(new Set([...current, ...visibleIds]));
                                  });
                                }}
                              />
                            </th>
                            <th>이름</th>
                            <th>전화번호</th>
                            <th>이메일</th>
                            <th>가입여부</th>
                            <th>프로필 보기</th>
                          </tr>
                        </thead>
                        <tbody>
                          {visibleCourseStudentRows.map((row) => (
                            <tr key={row.id}>
                              <td className="member-page__td">
                                <label className="selection-checkbox" onClick={(event) => event.stopPropagation()}>
                                  <input
                                    type="checkbox"
                                    checked={courseStudentSelectedIds.includes(row.id)}
                                    onChange={(event) => {
                                      const nextChecked = event.target.checked;
                                      setCourseStudentSelectedIds((current) =>
                                        nextChecked ? Array.from(new Set([...current, row.id])) : current.filter((id) => id !== row.id),
                                      );
                                    }}
                                  />
                                  <span />
                                </label>
                              </td>
                              <td>{row.name}</td>
                              <td>{row.phone}</td>
                              <td>{row.email}</td>
                              <td>
                                <span className={`member-page__chip ${row.signupStatus === '가입 완료' ? 'member-page__chip--active' : ''}`}>{row.signupStatus}</span>
                              </td>
                              <td>
                                <button
                                  type="button"
                                  className="member-page__secondary-button business-course-page__profile-button"
                                  onClick={(event) => {
                                    event.stopPropagation();
                                    openCourseMemberDetailInTopTab(row.memberId, row.name);
                                  }}
                                >
                                  프로필 보기
                                </button>
                              </td>
                            </tr>
                          ))}
                          {!courseStudentRows.length && !courseApplicantLoading ? (
                            <tr>
                              <td className="business-course-page__empty" colSpan={6}>
                                현재 조건에 맞는 수강생이 없습니다.
                              </td>
                            </tr>
                          ) : null}
                        </tbody>
                      </table>
                    </div>
                  </section>
                ) : null}
              </main>
            </div>

            {formalApplicantUploadDialogOpen ? (
              <div
                className="business-register-dialog"
                role="presentation"
                onMouseDown={(event) => {
                  if (event.target === event.currentTarget) {
                    closeFormalApplicantUploadDialog();
                  }
                }}
              >
                <div className="business-register-dialog__panel business-register-dialog__panel--course" role="dialog" aria-modal="true" aria-labelledby="formal-applicant-upload-title">
                  <div className="business-register-dialog__header">
                    <div>
                      <div className="business-register-dialog__eyebrow">정식 지원자 업로드</div>
                      <h2 id="formal-applicant-upload-title" className="business-register-dialog__title">
                        엑셀 파일로 정식 지원자를 등록합니다
                      </h2>
                    </div>
                    <button type="button" className="business-register-dialog__close" aria-label="정식 지원자 업로드 닫기" onClick={closeFormalApplicantUploadDialog}>
                      ×
                    </button>
                  </div>

                  <div className="business-register-dialog__body business-register-dialog__body--course">
                    <div className="business-register-dialog__field business-register-dialog__field--wide">
                      <span className="business-register-dialog__label">엑셀 템플릿</span>
                      <div className="company-excel-register-dialog__template-wrap">
                        <div className="company-excel-register-dialog__template-copy">
                          <div className="company-excel-register-dialog__template-title">이름 / 전화번호 / 이메일</div>
                          <p>엑셀 1행의 컬럼명을 그대로 사용해 주세요.</p>
                        </div>
                        <button type="button" className="company-excel-register-dialog__template-button" onClick={downloadFormalApplicantExcelTemplate}>
                          엑셀 템플릿 다운로드
                        </button>
                      </div>
                    </div>

                    <div className="business-register-dialog__field business-register-dialog__field--wide">
                      <span className="business-register-dialog__label">컬럼 매핑</span>
                      <div className="company-excel-register-dialog__mapping-grid">
                        <label className="business-register-dialog__field">
                          <span className="business-register-dialog__label">이름</span>
                          <select
                            value={formalApplicantExcelColumnMap.name}
                            onChange={(event) =>
                              setFormalApplicantExcelColumnMap((current) => ({
                                ...current,
                                name: event.target.value,
                              }))
                            }
                          >
                            <option value="">선택하세요</option>
                            {(formalApplicantExcelSheet?.headers ?? []).map((header) => (
                              <option key={`formal-name-${header}`} value={header}>
                                {header}
                              </option>
                            ))}
                          </select>
                        </label>

                        <label className="business-register-dialog__field">
                          <span className="business-register-dialog__label">전화번호</span>
                          <select
                            value={formalApplicantExcelColumnMap.phone}
                            onChange={(event) =>
                              setFormalApplicantExcelColumnMap((current) => ({
                                ...current,
                                phone: event.target.value,
                              }))
                            }
                          >
                            <option value="">선택하세요</option>
                            {(formalApplicantExcelSheet?.headers ?? []).map((header) => (
                              <option key={`formal-phone-${header}`} value={header}>
                                {header}
                              </option>
                            ))}
                          </select>
                        </label>

                        <label className="business-register-dialog__field">
                          <span className="business-register-dialog__label">이메일</span>
                          <select
                            value={formalApplicantExcelColumnMap.email}
                            onChange={(event) =>
                              setFormalApplicantExcelColumnMap((current) => ({
                                ...current,
                                email: event.target.value,
                              }))
                            }
                          >
                            <option value="__none__">없음</option>
                            {(formalApplicantExcelSheet?.headers ?? []).map((header) => (
                              <option key={`formal-email-${header}`} value={header}>
                                {header}
                              </option>
                            ))}
                          </select>
                        </label>
                      </div>
                    </div>

                    <label className="company-excel-register-dialog__dropzone business-register-dialog__field business-register-dialog__field--wide">
                      <input
                        ref={formalApplicantExcelInputRef}
                        type="file"
                        accept=".xlsx,.xls"
                        className="company-excel-register-dialog__file-input"
                        onChange={parseFormalApplicantExcel}
                      />
                      <div className="company-excel-register-dialog__dropzone-title">{formalApplicantExcelFileName || '엑셀 파일 업로드'}</div>
                      <div className="company-excel-register-dialog__dropzone-desc">업로드 후 미리보기를 확인하고 등록할 수 있습니다.</div>
                    </label>

                    {formalApplicantExcelPreview.length ? (
                      <div className="company-excel-register-dialog__sheet-preview">
                        <div className="company-excel-register-dialog__sheet-meta">
                          <strong>미리보기</strong>
                          <span className="company-excel-register-dialog__sheet-count">{formalApplicantExcelPreview.length}건</span>
                        </div>
                        <div className="company-excel-register-dialog__sheet-table-wrap">
                          <table className="company-excel-register-dialog__sheet-table">
                            <thead>
                              <tr>
                                {formalApplicantExcelSheet?.headers.map((header) => (
                                  <th
                                    key={`formal-preview-${header}`}
                                    className={
                                      header === formalApplicantExcelColumnMap.name ||
                                      header === formalApplicantExcelColumnMap.phone ||
                                      (formalApplicantExcelColumnMap.email !== '__none__' && header === formalApplicantExcelColumnMap.email)
                                        ? 'company-excel-register-dialog__sheet-table-th--mapped'
                                        : undefined
                                    }
                                  >
                                    {header}
                                  </th>
                                ))}
                                <th>상태</th>
                              </tr>
                            </thead>
                            <tbody>
                              {formalApplicantExcelPreview.map((row) => (
                                <tr
                                  key={`formal-preview-${row.rowNumber}`}
                                  className={row.duplicate ? 'company-excel-register-dialog__sheet-table-row--error' : undefined}
                                >
                                  {formalApplicantExcelSheet?.headers.map((header) => (
                                    <td key={`formal-preview-${row.rowNumber}-${header}`}>{row.values[header] || '-'}</td>
                                  ))}
                                  <td>{row.duplicate || '등록 가능'}</td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    ) : null}

                    {formalApplicantExcelError ? <div className="business-register-dialog__error">{formalApplicantExcelError}</div> : null}
                    <div className="faq-dialog__actions">
                      <button type="button" className="faq-dialog__secondary" onClick={closeFormalApplicantUploadDialog}>
                        취소
                      </button>
                      <button type="button" className="faq-dialog__primary" onClick={() => void submitFormalApplicantExcel()} disabled={formalApplicantExcelSubmitting}>
                        {formalApplicantExcelSubmitting ? '등록 중...' : '정식 지원자 등록'}
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            ) : null}

            {pendingExcelUploadConfirmation ? (
              <div
                className="business-register-dialog business-register-dialog--floating"
                role="presentation"
                onMouseDown={(event) => {
                  if (event.target === event.currentTarget) {
                    setPendingExcelUploadConfirmation(null);
                  }
                }}
              >
                <div className="business-register-dialog__panel business-register-dialog__panel--course" role="dialog" aria-modal="true" aria-labelledby="excel-duplicate-confirm-title">
                  <div className="business-register-dialog__header">
                    <div>
                      <div className="business-register-dialog__eyebrow">중복 확인</div>
                      <h2 id="excel-duplicate-confirm-title" className="business-register-dialog__title">
                        중복된 사람은 제외하고 업로드할까요?
                      </h2>
                    </div>
                    <button
                      type="button"
                      className="business-register-dialog__close"
                      aria-label="중복 확인 닫기"
                      onClick={() => setPendingExcelUploadConfirmation(null)}
                    >
                      ×
                    </button>
                  </div>

                  <div className="business-register-dialog__body business-register-dialog__body--course">
                    <div className="business-register-dialog__field business-register-dialog__field--wide">
                      <span className="business-register-dialog__label">
                        {pendingExcelUploadConfirmation.title}에서 {pendingExcelUploadConfirmation.duplicates.length}명의 중복이 확인되었습니다.
                      </span>
                      <div className="company-excel-register-dialog__duplicate-note">
                        중복된 사람은 제외하고 업로드를 진행합니다. 아래 목록을 확인해 주세요.
                      </div>
                    </div>

                    <div className="company-excel-register-dialog__duplicate-list">
                      {pendingExcelUploadConfirmation.duplicates.map((row) => (
                        <div key={`${pendingExcelUploadConfirmation.kind}-${row.rowNumber}-${row.mapped.name}-${row.mapped.phone}`} className="company-excel-register-dialog__duplicate-item">
                          <div className="company-excel-register-dialog__duplicate-item-top">
                            <strong>{row.mapped.name || `행 ${row.rowNumber}`}</strong>
                            <span>{row.duplicate}</span>
                          </div>
                          <div className="company-excel-register-dialog__duplicate-item-row">
                            <span>{row.mapped.phone || '-'}</span>
                            <span>{row.mapped.email || '-'}</span>
                          </div>
                          <div className="company-excel-register-dialog__duplicate-item-row">
                            <span>{`행 ${row.rowNumber}`}</span>
                          </div>
                        </div>
                      ))}
                    </div>

                    {pendingExcelUploadConfirmation.validRows.length ? (
                      <div className="company-excel-register-dialog__duplicate-summary">
                        제외 후 업로드할 신규 데이터 {pendingExcelUploadConfirmation.validRows.length}건이 남아 있습니다.
                      </div>
                    ) : (
                      <div className="company-excel-register-dialog__duplicate-summary company-excel-register-dialog__duplicate-summary--warning">
                        중복을 제외하면 업로드할 신규 데이터가 없습니다.
                      </div>
                    )}

                    <div className="faq-dialog__actions">
                      <button type="button" className="faq-dialog__secondary" onClick={() => setPendingExcelUploadConfirmation(null)}>
                        취소
                      </button>
                      <button type="button" className="faq-dialog__primary" onClick={() => void confirmDuplicateExcelUpload()}>
                        중복 제외하고 업로드
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            ) : null}

            {courseStagesDialogOpen && courseDetailCourse ? (
              <div
                className="business-register-dialog"
                role="presentation"
                onMouseDown={(event) => {
                  if (event.target === event.currentTarget) {
                    closeCourseStagesDialog();
                  }
                }}
              >
                <div className="business-register-dialog__panel business-register-dialog__panel--course" role="dialog" aria-modal="true" aria-labelledby="course-stages-dialog-title">
                  <div className="business-register-dialog__header">
                    <div>
                      <div className="business-register-dialog__eyebrow">모집 전형 설정</div>
                      <h2 id="course-stages-dialog-title" className="business-register-dialog__title">
                        면접과 레벨테스트 사용 여부를 설정합니다
                      </h2>
                    </div>
                    <button type="button" className="business-register-dialog__close" aria-label="모집 전형 설정 닫기" onClick={closeCourseStagesDialog}>
                      ×
                    </button>
                  </div>

                  <div className="business-register-dialog__body business-register-dialog__body--course">
                    <button
                      type="button"
                      className={`business-course-dialog__switch ${courseStagesDraft.interview ? 'business-course-dialog__switch--active' : ''}`}
                      onClick={() => setCourseStagesDraft((current) => ({ ...current, interview: !current.interview }))}
                      aria-pressed={courseStagesDraft.interview}
                    >
                      <span className="business-course-dialog__switch-copy">
                        <span className="business-course-dialog__switch-title">면접</span>
                        <span className="business-course-dialog__switch-state">{courseStagesDraft.interview ? '사용' : '미사용'}</span>
                      </span>
                      <span className="business-course-dialog__switch-track" aria-hidden="true">
                        <span className="business-course-dialog__switch-thumb" />
                      </span>
                    </button>

                    <button
                      type="button"
                      className={`business-course-dialog__switch ${courseStagesDraft.levelTest ? 'business-course-dialog__switch--active' : ''}`}
                      onClick={() => setCourseStagesDraft((current) => ({ ...current, levelTest: !current.levelTest }))}
                      aria-pressed={courseStagesDraft.levelTest}
                    >
                      <span className="business-course-dialog__switch-copy">
                        <span className="business-course-dialog__switch-title">레벨테스트</span>
                        <span className="business-course-dialog__switch-state">{courseStagesDraft.levelTest ? '사용' : '미사용'}</span>
                      </span>
                      <span className="business-course-dialog__switch-track" aria-hidden="true">
                        <span className="business-course-dialog__switch-thumb" />
                      </span>
                    </button>
                  </div>

                  <div className="faq-dialog__actions">
                    <button type="button" className="faq-dialog__secondary" onClick={closeCourseStagesDialog}>
                      취소
                    </button>
                    <button type="button" className="faq-dialog__primary" onClick={() => void saveCourseStagesDialog()}>
                      저장
                    </button>
                  </div>
                </div>
              </div>
            ) : null}

            {studentUploadDialogOpen ? (
              <div
                className="business-register-dialog"
                role="presentation"
                onMouseDown={(event) => {
                  if (event.target === event.currentTarget) {
                    closeStudentUploadDialog();
                  }
                }}
              >
                <div className="business-register-dialog__panel business-register-dialog__panel--course" role="dialog" aria-modal="true" aria-labelledby="student-upload-title">
                  <div className="business-register-dialog__header">
                    <div>
                      <div className="business-register-dialog__eyebrow">수강생 업로드</div>
                      <h2 id="student-upload-title" className="business-register-dialog__title">
                        엑셀 파일로 수강생을 등록합니다
                      </h2>
                    </div>
                    <button type="button" className="business-register-dialog__close" aria-label="수강생 업로드 닫기" onClick={closeStudentUploadDialog}>
                      ×
                    </button>
                  </div>

                  <div className="business-register-dialog__body business-register-dialog__body--course">
                    <div className="business-register-dialog__field business-register-dialog__field--wide">
                      <span className="business-register-dialog__label">엑셀 템플릿</span>
                      <div className="company-excel-register-dialog__template-wrap">
                        <div className="company-excel-register-dialog__template-copy">
                          <div className="company-excel-register-dialog__template-title">이름 / 전화번호 / 이메일</div>
                          <p>첫 번째 시트의 컬럼명을 그대로 사용해 주세요.</p>
                        </div>
                        <button type="button" className="company-excel-register-dialog__template-button" onClick={downloadStudentExcelTemplate}>
                          엑셀 템플릿 다운로드
                        </button>
                      </div>
                    </div>

                    <div className="business-register-dialog__field business-register-dialog__field--wide">
                      <span className="business-register-dialog__label">컬럼 매핑</span>
                      <div className="company-excel-register-dialog__mapping-grid">
                        <label className="business-register-dialog__field">
                          <span className="business-register-dialog__label">이름</span>
                          <select
                            value={studentExcelColumnMap.name}
                            onChange={(event) =>
                              setStudentExcelColumnMap((current) => ({
                                ...current,
                                name: event.target.value,
                              }))
                            }
                          >
                            <option value="">선택하세요</option>
                            {(studentExcelSheet?.headers ?? []).map((header) => (
                              <option key={`student-name-${header}`} value={header}>
                                {header}
                              </option>
                            ))}
                          </select>
                        </label>

                        <label className="business-register-dialog__field">
                          <span className="business-register-dialog__label">전화번호</span>
                          <select
                            value={studentExcelColumnMap.phone}
                            onChange={(event) =>
                              setStudentExcelColumnMap((current) => ({
                                ...current,
                                phone: event.target.value,
                              }))
                            }
                          >
                            <option value="">선택하세요</option>
                            {(studentExcelSheet?.headers ?? []).map((header) => (
                              <option key={`student-phone-${header}`} value={header}>
                                {header}
                              </option>
                            ))}
                          </select>
                        </label>

                        <label className="business-register-dialog__field">
                          <span className="business-register-dialog__label">이메일</span>
                          <select
                            value={studentExcelColumnMap.email}
                            onChange={(event) =>
                              setStudentExcelColumnMap((current) => ({
                                ...current,
                                email: event.target.value,
                              }))
                            }
                          >
                            <option value="__none__">없음</option>
                            {(studentExcelSheet?.headers ?? []).map((header) => (
                              <option key={`student-email-${header}`} value={header}>
                                {header}
                              </option>
                            ))}
                          </select>
                        </label>
                      </div>
                    </div>

                    <label className="company-excel-register-dialog__dropzone business-register-dialog__field business-register-dialog__field--wide">
                      <input
                        ref={studentExcelInputRef}
                        type="file"
                        accept=".xlsx,.xls"
                        className="company-excel-register-dialog__file-input"
                        onChange={parseStudentExcel}
                      />
                      <div className="company-excel-register-dialog__dropzone-title">{studentExcelFileName || '엑셀 파일 업로드'}</div>
                      <div className="company-excel-register-dialog__dropzone-desc">업로드 후 미리보기를 확인하고 등록할 수 있습니다.</div>
                    </label>

                    {studentExcelPreview.length ? (
                      <div className="company-excel-register-dialog__sheet-preview">
                        <div className="company-excel-register-dialog__sheet-meta">
                          <strong>미리보기</strong>
                          <span className="company-excel-register-dialog__sheet-count">{studentExcelPreview.length}건</span>
                        </div>
                        <div className="company-excel-register-dialog__sheet-table-wrap">
                          <table className="company-excel-register-dialog__sheet-table">
                            <thead>
                              <tr>
                                {studentExcelSheet?.headers.map((header) => (
                                  <th
                                    key={`student-preview-${header}`}
                                    className={
                                      header === studentExcelColumnMap.name ||
                                      header === studentExcelColumnMap.phone ||
                                      (studentExcelColumnMap.email !== '__none__' && header === studentExcelColumnMap.email)
                                        ? 'company-excel-register-dialog__sheet-table-th--mapped'
                                        : undefined
                                    }
                                  >
                                    {header}
                                  </th>
                                ))}
                                <th>상태</th>
                              </tr>
                            </thead>
                            <tbody>
                              {studentExcelPreview.map((row) => (
                                <tr
                                  key={`student-preview-${row.rowNumber}`}
                                  className={row.duplicate ? 'company-excel-register-dialog__sheet-table-row--error' : undefined}
                                >
                                  {studentExcelSheet?.headers.map((header) => (
                                    <td key={`student-preview-${row.rowNumber}-${header}`}>{row.values[header] || '-'}</td>
                                  ))}
                                  <td>{row.duplicate || '등록 가능'}</td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    ) : null}

                    {studentExcelError ? <div className="business-register-dialog__error">{studentExcelError}</div> : null}
                    <div className="faq-dialog__actions">
                      <button type="button" className="faq-dialog__secondary" onClick={closeStudentUploadDialog}>
                        취소
                      </button>
                      <button type="button" className="faq-dialog__primary" onClick={() => void submitStudentExcel()} disabled={studentExcelSubmitting}>
                        {studentExcelSubmitting ? '등록 중...' : '수강생 등록'}
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            ) : null}

            {isCourseRecruitmentDialogOpen && courseDetailCourse ? (
              <div
                className="business-register-dialog"
                role="presentation"
                onMouseDown={(event) => {
                  if (event.target === event.currentTarget) {
                    closeCourseRecruitmentDialog();
                  }
                }}
              >
                <div className="business-register-dialog__panel business-register-dialog__panel--course" role="dialog" aria-modal="true" aria-labelledby="course-recruitment-dialog-title">
                  <div className="business-register-dialog__header">
                    <div>
                      <div className="business-register-dialog__eyebrow">모집 현황 추가</div>
                      <h2 id="course-recruitment-dialog-title" className="business-register-dialog__title">
                        모집 현황을 추가합니다
                      </h2>
                    </div>
                    <button type="button" className="business-register-dialog__close" aria-label="모집 현황 닫기" onClick={closeCourseRecruitmentDialog}>
                      ×
                    </button>
                  </div>

                  <div className="business-register-dialog__body business-register-dialog__body--course">
                    <div className="business-register-dialog__field business-register-dialog__field--wide">
                      <span className="business-register-dialog__label">날짜</span>
                    <DateField
                      label="날짜"
                      value={courseRecruitmentAddDraft.serviceDate}
                      onChange={(nextValue) => setCourseRecruitmentAddDraft((current) => ({ ...current, serviceDate: nextValue }))}
                      maxDate={formatDateValue(new Date())}
                    />
                  </div>
                    <div className="business-register-dialog__field business-register-dialog__field--wide">
                      <span className="business-register-dialog__label">추가 인원수</span>
                      <div className="business-course-dialog__goal-row business-course-page__recruitment-row">
                        <button
                          type="button"
                          className="business-course-dialog__goal-button"
                          onClick={() =>
                            setCourseRecruitmentAddDraft((current) => ({
                              ...current,
                              addCount: String(Math.max(0, (parseIntegerOrNull(current.addCount) ?? 0) - 1)),
                            }))
                          }
                        >
                          -
                        </button>
                        <input
                          type="text"
                          inputMode="numeric"
                          value={courseRecruitmentAddDraft.addCount}
                          onChange={(event) =>
                            setCourseRecruitmentAddDraft((current) => ({
                              ...current,
                              addCount: formatCurrency(event.target.value),
                            }))
                          }
                        />
                        <button
                          type="button"
                          className="business-course-dialog__goal-button"
                          onClick={() =>
                            setCourseRecruitmentAddDraft((current) => ({
                              ...current,
                              addCount: String((parseIntegerOrNull(current.addCount) ?? 0) + 1),
                            }))
                          }
                        >
                          +
                        </button>
                      </div>
                      <div className="business-register-dialog__help-text">
                        현재 모집 인원 {courseRecruitmentCurrentCount.toLocaleString('ko-KR')}명에서{' '}
                        {(courseRecruitmentCurrentCount + (parseIntegerOrNull(courseRecruitmentAddDraft.addCount) ?? 0)).toLocaleString('ko-KR')}명으로 변경됩니다.
                      </div>
                    </div>
                    {courseRecruitmentAddError ? <div className="business-register-dialog__error">{courseRecruitmentAddError}</div> : null}
                  </div>

                  <div className="business-register-dialog__footer">
                    <button type="button" className="business-register-dialog__button business-register-dialog__button--secondary" onClick={closeCourseRecruitmentDialog}>
                      닫기
                    </button>
                    <button type="button" className="business-register-dialog__button" onClick={() => void saveCourseRecruitmentEntry()}>
                      등록하기
                    </button>
                  </div>
                </div>
              </div>
            ) : null}

            {isCourseBannerDialogOpen && courseDetailCourse ? (
              <div
                className="banner-page__dialog"
                role="presentation"
                onMouseDown={(event) => {
                  if (event.target === event.currentTarget) {
                    closeCourseBannerDialog();
                  }
                }}
              >
                <div className="banner-page__dialog-panel banner-page__dialog-panel--register" role="dialog" aria-modal="true" aria-label="배너 등록">
                  <div className="banner-page__dialog-head">
                    <div>
                      <h3 className="banner-page__dialog-title">배너 등록</h3>
                      <p className="banner-page__dialog-subtitle">{courseDetailCourse.name} 배너를 등록합니다. 연결 교육과정과 브랜드는 자동으로 입력됩니다.</p>
                    </div>
                    <button type="button" className="banner-page__icon-button" onClick={closeCourseBannerDialog} aria-label="닫기">
                      ×
                    </button>
                  </div>

                  <div className="banner-page__dialog-body banner-page__dialog-body--register">
                    <div className="banner-register-dialog__layout">
                      <div className="banner-register-dialog__main">
                        <section className="banner-register-dialog__card">
                          <div className="banner-register-dialog__card-head">
                            <h4 className="banner-register-dialog__card-title">기본정보</h4>
                          </div>

                          <div className="banner-register-dialog__grid banner-register-dialog__grid--two">
                            <label className="banner-page__dialog-field banner-page__dialog-field--wide">
                              <span className="banner-page__dialog-label">연결 교육과정</span>
                              <input className="banner-page__dialog-control" type="text" value={courseDetailCourse.name} readOnly />
                            </label>
                            <label className="banner-page__dialog-field">
                              <span className="banner-page__dialog-label">브랜드</span>
                              <input className="banner-page__dialog-control" type="text" value={currentBrandLabel} readOnly />
                            </label>
                            <label className="banner-page__dialog-field banner-page__dialog-field--wide">
                              <span className="banner-page__dialog-label">배너 제목</span>
                              <input
                                className="banner-page__dialog-control"
                                type="text"
                                placeholder="배너 제목 입력"
                                value={courseBannerDraft.title}
                                onChange={(event) => updateCourseBannerDraft('title', event.target.value)}
                              />
                            </label>
                            <label className="banner-page__dialog-field">
                              <span className="banner-page__dialog-label">배너 위치</span>
                              <select className="banner-page__dialog-control" value={courseBannerDraft.type} onChange={(event) => updateCourseBannerDraft('type', event.target.value)}>
                                {COURSE_BANNER_TYPE_OPTIONS.map((option) => (
                                  <option key={option.value} value={option.value}>
                                    {option.label}
                                  </option>
                                ))}
                              </select>
                            </label>

                            <div className="banner-register-dialog__switch-row">
                              <button
                                type="button"
                                className={`banner-page__switch ${courseBannerDraft.isHidden ? 'banner-page__switch--off' : 'banner-page__switch--on'}`}
                                onClick={() => updateCourseBannerDraft('isHidden', !courseBannerDraft.isHidden)}
                                aria-pressed={!courseBannerDraft.isHidden}
                              >
                                <span className="banner-page__switch-thumb" />
                              </button>
                              <div className="banner-register-dialog__switch-copy">
                                <strong>{courseBannerDraft.isHidden ? '숨김' : '공개'}</strong>
                                <span>배너 공개 여부</span>
                              </div>
                            </div>

                            <div className="banner-register-dialog__switch-row">
                              <button
                                type="button"
                                className={`banner-page__switch ${courseBannerDraft.isAlwaysVisible ? 'banner-page__switch--on' : 'banner-page__switch--off'}`}
                                onClick={() => updateCourseBannerDraft('isAlwaysVisible', !courseBannerDraft.isAlwaysVisible)}
                                aria-pressed={courseBannerDraft.isAlwaysVisible}
                              >
                                <span className="banner-page__switch-thumb" />
                              </button>
                              <div className="banner-register-dialog__switch-copy">
                                <strong>{courseBannerDraft.isAlwaysVisible ? '상시 노출' : '기간 노출'}</strong>
                                <span>노출 기간을 지정합니다.</span>
                              </div>
                            </div>

                            <div className="banner-register-dialog__date-grid">
                              <label className="banner-page__dialog-field">
                                <span className="banner-page__dialog-label">노출 시작일</span>
                                <DateField
                                  label="노출 시작일"
                                  value={courseBannerDraft.displayStartDate}
                                  disabled={courseBannerDraft.isAlwaysVisible}
                                  onChange={(nextValue) => updateCourseBannerDraft('displayStartDate', nextValue)}
                                />
                              </label>
                              <label className="banner-page__dialog-field">
                                <span className="banner-page__dialog-label">노출 시작 시간</span>
                                <input
                                  className="banner-page__dialog-control"
                                  type="time"
                                  value={courseBannerDraft.displayStartTime}
                                  disabled={courseBannerDraft.isAlwaysVisible}
                                  onChange={(event) => updateCourseBannerDraft('displayStartTime', event.target.value)}
                                />
                              </label>
                              <label className="banner-page__dialog-field">
                                <span className="banner-page__dialog-label">노출 종료일</span>
                                <DateField
                                  label="노출 종료일"
                                  value={courseBannerDraft.displayEndDate}
                                  disabled={courseBannerDraft.isAlwaysVisible}
                                  onChange={(nextValue) => updateCourseBannerDraft('displayEndDate', nextValue)}
                                />
                              </label>
                              <label className="banner-page__dialog-field">
                                <span className="banner-page__dialog-label">노출 종료 시간</span>
                                <input
                                  className="banner-page__dialog-control"
                                  type="time"
                                  value={courseBannerDraft.displayEndTime}
                                  disabled={courseBannerDraft.isAlwaysVisible}
                                  onChange={(event) => updateCourseBannerDraft('displayEndTime', event.target.value)}
                                />
                              </label>
                            </div>

                            <div className="banner-register-dialog__environment">
                              <div className="banner-page__dialog-label">노출환경</div>
                              <div className="banner-register-dialog__environment-row">
                                <button
                                  type="button"
                                  className={`banner-page__switch ${courseBannerDraft.pcEnabled ? 'banner-page__switch--on' : 'banner-page__switch--off'}`}
                                  onClick={() => updateCourseBannerDraft('pcEnabled', !courseBannerDraft.pcEnabled)}
                                  aria-pressed={courseBannerDraft.pcEnabled}
                                >
                                  <span className="banner-page__switch-thumb" />
                                </button>
                                <span>PC</span>
                                <button
                                  type="button"
                                  className={`banner-page__switch ${courseBannerDraft.moEnabled ? 'banner-page__switch--on' : 'banner-page__switch--off'}`}
                                  onClick={() => updateCourseBannerDraft('moEnabled', !courseBannerDraft.moEnabled)}
                                  aria-pressed={courseBannerDraft.moEnabled}
                                >
                                  <span className="banner-page__switch-thumb" />
                                </button>
                                <span>MO</span>
                              </div>
                            </div>
                          </div>
                        </section>

                        <section className="banner-register-dialog__card">
                          <div className="banner-register-dialog__card-head">
                            <h4 className="banner-register-dialog__card-title">배너 이미지 및 링크</h4>
                          </div>

                          <div className="banner-register-dialog__grid banner-register-dialog__grid--two">
                            <label className="banner-page__dialog-field banner-page__dialog-field--wide">
                              <span className="banner-page__dialog-label">배너 클릭 시 연결 링크</span>
                              <input
                                className="banner-page__dialog-control"
                                type="url"
                                placeholder="https://..."
                                value={courseBannerDraft.link}
                                onChange={(event) => updateCourseBannerDraft('link', event.target.value)}
                              />
                            </label>
                            <label className="banner-page__dialog-field">
                              <span className="banner-page__dialog-label">배경 색</span>
                              <input
                                className="banner-page__dialog-control"
                                type="color"
                                value={activeCourseBannerContent.bgColor}
                                onChange={(event) => updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'bgColor', event.target.value)}
                              />
                            </label>

                            <div className="banner-register-dialog__upload-card">
                              <div className="banner-register-dialog__upload-head">
                                <div>
                                  <div className="banner-register-dialog__upload-title">PC 이미지 업로드</div>
                                  <div className="banner-register-dialog__upload-subtitle">배너 이미지 미리보기와 함께 등록합니다.</div>
                                </div>
                                <button type="button" className="banner-page__button banner-page__button--secondary" onClick={() => updateCourseBannerDraft('pcImage', '')} disabled={!courseBannerDraft.pcImage}>
                                  삭제
                                </button>
                              </div>
                              <label className="banner-register-dialog__upload-zone">
                                {courseBannerDraft.pcImage ? <img src={courseBannerDraft.pcImage} alt="PC 미리보기" /> : <span>PC 이미지를 선택하세요</span>}
                                <input type="file" accept="image/*" onChange={(event) => void setCourseBannerImage('pc', event.target.files?.[0] ?? null)} />
                              </label>
                            </div>

                            <div className="banner-register-dialog__upload-card">
                              <div className="banner-register-dialog__upload-head">
                                <div>
                                  <div className="banner-register-dialog__upload-title">MO 이미지 업로드</div>
                                  <div className="banner-register-dialog__upload-subtitle">모바일 배너 이미지 미리보기와 함께 등록합니다.</div>
                                </div>
                                <button type="button" className="banner-page__button banner-page__button--secondary" onClick={() => updateCourseBannerDraft('moImage', '')} disabled={!courseBannerDraft.moImage}>
                                  삭제
                                </button>
                              </div>
                              <label className="banner-register-dialog__upload-zone banner-register-dialog__upload-zone--mobile">
                                {courseBannerDraft.moImage ? <img src={courseBannerDraft.moImage} alt="MO 미리보기" /> : <span>MO 이미지를 선택하세요</span>}
                                <input type="file" accept="image/*" onChange={(event) => void setCourseBannerImage('mo', event.target.files?.[0] ?? null)} />
                              </label>
                            </div>

                            <div className="banner-register-dialog__switch-row">
                              <button
                                type="button"
                                className={`banner-page__switch ${courseBannerDraft.imageOnly ? 'banner-page__switch--on' : 'banner-page__switch--off'}`}
                                onClick={() => updateCourseBannerDraft('imageOnly', !courseBannerDraft.imageOnly)}
                                aria-pressed={courseBannerDraft.imageOnly}
                              >
                                <span className="banner-page__switch-thumb" />
                              </button>
                              <div className="banner-register-dialog__switch-copy">
                                <strong>{courseBannerDraft.imageOnly ? '이미지만 사용' : '텍스트 포함'}</strong>
                                <span>텍스트 없이 이미지만 보여줄 수 있습니다.</span>
                              </div>
                            </div>
                          </div>
                        </section>

                        <section className="banner-register-dialog__card">
                          <div className="banner-register-dialog__card-head">
                            <h4 className="banner-register-dialog__card-title">배너 내용</h4>
                            <div className="banner-register-dialog__tabs" role="tablist" aria-label="배너 내용 탭">
                              <button
                                type="button"
                                className={`banner-register-dialog__tab ${courseBannerDraft.activeContentTab === 'pc' ? 'banner-register-dialog__tab--active' : ''}`}
                                onClick={() => updateCourseBannerDraft('activeContentTab', 'pc')}
                              >
                                PC
                              </button>
                              <button
                                type="button"
                                className={`banner-register-dialog__tab ${courseBannerDraft.activeContentTab === 'mo' ? 'banner-register-dialog__tab--active' : ''}`}
                                onClick={() => updateCourseBannerDraft('activeContentTab', 'mo')}
                              >
                                MO
                              </button>
                            </div>
                          </div>

                          <div className="banner-register-dialog__grid banner-register-dialog__grid--content">
                            <label className="banner-page__dialog-field banner-page__dialog-field--wide">
                              <span className="banner-page__dialog-label">상단 텍스트</span>
                              <input
                                className="banner-page__dialog-control"
                                type="text"
                                value={courseBannerDraft.activeContentTab === 'pc' ? courseBannerDraft.pcContent.topText : courseBannerDraft.moContent.topText}
                                onChange={(event) => updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'topText', event.target.value)}
                              />
                            </label>
                            <label className="banner-page__dialog-field">
                              <span className="banner-page__dialog-label">텍스트 색</span>
                              <input
                                className="banner-page__dialog-control"
                                type="color"
                                value={courseBannerDraft.activeContentTab === 'pc' ? courseBannerDraft.pcContent.topTextColor : courseBannerDraft.moContent.topTextColor}
                                onChange={(event) => updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'topTextColor', event.target.value)}
                              />
                            </label>
                            <label className="banner-page__dialog-field">
                              <span className="banner-page__dialog-label">텍스트 정렬</span>
                              <select
                                className="banner-page__dialog-control"
                                value={courseBannerDraft.activeContentTab === 'pc' ? courseBannerDraft.pcContent.topTextAlign : courseBannerDraft.moContent.topTextAlign}
                                onChange={(event) =>
                                  updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'topTextAlign', event.target.value as CourseBannerContentDraft['topTextAlign'])
                                }
                              >
                                <option value="left">왼쪽</option>
                                <option value="center">가운데</option>
                                <option value="right">오른쪽</option>
                              </select>
                            </label>

                            <label className="banner-page__dialog-field banner-page__dialog-field--wide">
                              <span className="banner-page__dialog-label">타이틀 텍스트</span>
                              <input
                                className="banner-page__dialog-control"
                                type="text"
                                value={courseBannerDraft.activeContentTab === 'pc' ? courseBannerDraft.pcContent.titleText : courseBannerDraft.moContent.titleText}
                                onChange={(event) => updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'titleText', event.target.value)}
                              />
                            </label>
                            <label className="banner-page__dialog-field">
                              <span className="banner-page__dialog-label">텍스트 색</span>
                              <input
                                className="banner-page__dialog-control"
                                type="color"
                                value={courseBannerDraft.activeContentTab === 'pc' ? courseBannerDraft.pcContent.titleTextColor : courseBannerDraft.moContent.titleTextColor}
                                onChange={(event) => updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'titleTextColor', event.target.value)}
                              />
                            </label>
                            <label className="banner-page__dialog-field">
                              <span className="banner-page__dialog-label">텍스트 정렬</span>
                              <select
                                className="banner-page__dialog-control"
                                value={courseBannerDraft.activeContentTab === 'pc' ? courseBannerDraft.pcContent.titleTextAlign : courseBannerDraft.moContent.titleTextAlign}
                                onChange={(event) =>
                                  updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'titleTextAlign', event.target.value as CourseBannerContentDraft['titleTextAlign'])
                                }
                              >
                                <option value="left">왼쪽</option>
                                <option value="center">가운데</option>
                                <option value="right">오른쪽</option>
                              </select>
                            </label>

                            <label className="banner-page__dialog-field banner-page__dialog-field--wide">
                              <span className="banner-page__dialog-label">하단 텍스트</span>
                              <input
                                className="banner-page__dialog-control"
                                type="text"
                                value={courseBannerDraft.activeContentTab === 'pc' ? courseBannerDraft.pcContent.bottomText : courseBannerDraft.moContent.bottomText}
                                onChange={(event) => updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'bottomText', event.target.value)}
                              />
                            </label>
                            <label className="banner-page__dialog-field">
                              <span className="banner-page__dialog-label">텍스트 색</span>
                              <input
                                className="banner-page__dialog-control"
                                type="color"
                                value={courseBannerDraft.activeContentTab === 'pc' ? courseBannerDraft.pcContent.bottomTextColor : courseBannerDraft.moContent.bottomTextColor}
                                onChange={(event) => updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'bottomTextColor', event.target.value)}
                              />
                            </label>
                            <label className="banner-page__dialog-field">
                              <span className="banner-page__dialog-label">텍스트 정렬</span>
                              <select
                                className="banner-page__dialog-control"
                                value={courseBannerDraft.activeContentTab === 'pc' ? courseBannerDraft.pcContent.bottomTextAlign : courseBannerDraft.moContent.bottomTextAlign}
                                onChange={(event) =>
                                  updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'bottomTextAlign', event.target.value as CourseBannerContentDraft['bottomTextAlign'])
                                }
                              >
                                <option value="left">왼쪽</option>
                                <option value="center">가운데</option>
                                <option value="right">오른쪽</option>
                              </select>
                            </label>

                            <div className="banner-register-dialog__switch-row banner-register-dialog__switch-row--wide">
                              <button
                                type="button"
                                className={`banner-page__switch ${activeCourseBannerButtonEnabled ? 'banner-page__switch--on' : 'banner-page__switch--off'}`}
                                onClick={() =>
                                  updateCourseBannerContentDraft(
                                    courseBannerDraft.activeContentTab,
                                    'buttonEnabled',
                                    !activeCourseBannerButtonEnabled,
                                  )
                                }
                                aria-pressed={activeCourseBannerButtonEnabled}
                              >
                                <span className="banner-page__switch-thumb" />
                              </button>
                              <div className="banner-register-dialog__switch-copy">
                                <strong>{activeCourseBannerButtonEnabled ? '버튼 사용' : '버튼 미사용'}</strong>
                                <span>버튼 사용 여부를 선택합니다.</span>
                              </div>
                            </div>

                            <label className="banner-page__dialog-field">
                              <span className="banner-page__dialog-label">버튼 텍스트</span>
                              <input
                                className="banner-page__dialog-control"
                                type="text"
                                value={activeCourseBannerContent.buttonText}
                                onChange={(event) => updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'buttonText', event.target.value)}
                                disabled={!activeCourseBannerButtonEnabled}
                              />
                            </label>
                            <label className="banner-page__dialog-field">
                              <span className="banner-page__dialog-label">버튼 배경 색</span>
                              <input
                                className="banner-page__dialog-control"
                                type="color"
                                value={activeCourseBannerContent.buttonBgColor}
                                onChange={(event) => updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'buttonBgColor', event.target.value)}
                                disabled={!activeCourseBannerButtonEnabled}
                              />
                            </label>
                            <label className="banner-page__dialog-field">
                              <span className="banner-page__dialog-label">버튼 텍스트 색</span>
                              <input
                                className="banner-page__dialog-control"
                                type="color"
                                value={activeCourseBannerContent.buttonTextColor}
                                onChange={(event) => updateCourseBannerContentDraft(courseBannerDraft.activeContentTab, 'buttonTextColor', event.target.value)}
                                disabled={!activeCourseBannerButtonEnabled}
                              />
                            </label>
                          </div>
                        </section>
                      </div>

                      <aside className="banner-register-dialog__preview">
                        <div className="banner-register-dialog__preview-head">
                          <h4 className="banner-register-dialog__card-title">미리보기</h4>
                          <span className="banner-page__dialog-subtitle">{courseDetailCourse.name}</span>
                        </div>
                        <div className="banner-register-dialog__preview-grid">
                          {(['pc', 'mo'] as const).map((tab) => {
                            const content = tab === 'pc' ? courseBannerDraft.pcContent : courseBannerDraft.moContent;
                            const image = tab === 'pc' ? courseBannerDraft.pcImage : courseBannerDraft.moImage;
                            const previewWidth = tab === 'pc' ? 360 : 240;
                            return (
                              <article
                                key={tab}
                                className={`banner-register-dialog__preview-card banner-register-dialog__preview-card--${tab}`}
                                style={{ backgroundColor: content.bgColor, width: `${previewWidth}px` }}
                              >
                                <div className="banner-register-dialog__preview-label">{tab.toUpperCase()}</div>
                                <div className="banner-register-dialog__preview-image">
                                  {image ? <img src={image} alt={`${tab.toUpperCase()} 배너 미리보기`} /> : <span>이미지 없음</span>}
                                </div>
                                <div className="banner-register-dialog__preview-copy">
                                  <p style={{ color: content.topTextColor, textAlign: content.topTextAlign }}>{content.topText || '상단 텍스트'}</p>
                                  <h5 style={{ color: content.titleTextColor, textAlign: content.titleTextAlign }}>{content.titleText || '타이틀 텍스트'}</h5>
                                  <div style={{ color: content.bottomTextColor, textAlign: content.bottomTextAlign }}>{content.bottomText || '하단 텍스트'}</div>
                                  {content.buttonEnabled ? (
                                    <span
                                      className="banner-register-dialog__preview-button"
                                      style={{ backgroundColor: content.buttonBgColor, color: content.buttonTextColor }}
                                    >
                                      {content.buttonText || '버튼'}
                                    </span>
                                  ) : null}
                                </div>
                              </article>
                            );
                          })}
                        </div>
                      </aside>
                    </div>
                  </div>

                  {courseBannerError ? <div className="banner-page__dialog-error">{courseBannerError}</div> : null}

                  <div className="banner-page__dialog-actions banner-page__dialog-actions--sticky">
                    <button type="button" className="banner-page__button banner-page__button--secondary" onClick={closeCourseBannerDialog}>
                      취소
                    </button>
                    <button type="button" className="banner-page__button" onClick={() => void saveCourseBanner()} disabled={isSavingCourseBanner}>
                      {isSavingCourseBanner ? '등록 중' : '등록'}
                    </button>
                  </div>
                </div>
              </div>
            ) : null}

            <DetailMemoPanel
              ariaLabel="교육과정 메모"
              title="메모"
              note="가장 최근에 작성한 메모가 상단에 표시됩니다."
              items={orderedCourseMemoEntries.map(
                (memo): DetailMemoPanelItem => ({
                  id: memo.id,
                  date: memo.date,
                  author: memo.author,
                  body: memo.memo,
                  onEdit: memo.isMine && courseDetailCourse ? () => handleEditCourseMemo(courseDetailCourse.id, memo) : undefined,
                  onDelete: memo.isMine && courseDetailCourse ? () => handleDeleteCourseMemo(courseDetailCourse.id, memo.id) : undefined,
                }),
              )}
              emptyMessage="등록된 메모가 없습니다."
              collapsed={isCourseMemoPanelCollapsed}
              onToggleCollapsed={setIsCourseMemoPanelCollapsed}
              composer={
                courseDetailCourse
                  ? {
                      mode: 'textarea',
                      title: activeCourseMemoEditEntry ? '메모 수정 : Enter / 줄바꿈 : Shift + Enter' : '메모 등록 : Enter / 줄바꿈 : Shift + Enter',
                      submitLabel: activeCourseMemoEditEntry ? '수정' : '등록',
                      value: activeCourseMemoDraft,
                      onChange: (value) => handleCourseMemoDraftChange(courseDetailCourse.id, value),
                      onSubmit: () => handleSaveCourseMemo(courseDetailCourse.id),
                      onKeyDown: (event) => {
                        if (event.key !== 'Enter' || event.shiftKey || event.nativeEvent.isComposing || event.repeat) return;
                        event.preventDefault();
                        event.stopPropagation();
                        handleSaveCourseMemo(courseDetailCourse.id);
                      },
                      placeholder: '메모를 입력하세요',
                      rows: 4,
                    }
                  : undefined
              }
            />
          </div>
        </div>
      ) : isLoading ? (
        <div className="business-page__empty">사업 데이터를 불러오는 중입니다.</div>
      ) : visibleBusinesses.length ? (
        businessPageViewMode === 'business' ? (
          <div className="business-page__content">
            <div className="business-page__content-main">
              <PaginationControls
                totalCount={visibleBusinesses.length}
                pageSize={businessCardPageSize}
                currentPage={businessCardCurrentPage}
                pageCount={businessCardPageCount}
                startIndex={businessCardStartIndex}
                endIndex={businessCardEndIndex}
                hasPreviousPage={hasPreviousBusinessCardPage}
                hasNextPage={hasNextBusinessCardPage}
                onPageSizeChange={setBusinessCardPageSize}
                onPreviousPage={goToPreviousBusinessCardPage}
                onNextPage={goToNextBusinessCardPage}
                label="사업 카드 페이지네이션"
                className="business-page__pagination"
              />
              <div className="business-card-list" aria-label="사업 목록">
                {visibleBusinessCards.map((business) => {
                  const isMemoOpen = activeMemoBusinessId === business.id;
                  const isSelected = selectedBusinessId === business.id;

                  return (
                    <article
                      key={business.id}
                      className={isSelected ? 'business-card business-card--selected' : 'business-card'}
                      role="button"
                      tabIndex={0}
                      onClick={() => setSelectedBusinessId(business.id)}
                      onKeyDown={(event) => {
                        if (event.key === 'Enter' || event.key === ' ') {
                          event.preventDefault();
                          setSelectedBusinessId(business.id);
                        }
                      }}
                    >
                      <div className="business-card__head">
                        <div className="business-card__title-wrap">
                          <strong className="business-card__title">{business.name}</strong>
                          <p className="business-card__overview">{business.overview || '사업 개요가 없습니다.'}</p>
                        </div>

                        <div className="business-card__actions">
                          <div
                            ref={(node) => {
                              memoActionRefs.current[business.id] = node;
                            }}
                            className={`company-card__reply-wrap ${isMemoOpen ? 'company-card__reply-wrap--open' : ''}`}
                            onMouseEnter={() => {
                              clearMemoHideTimer();
                              setActiveMemoBusinessId(business.id);
                              window.requestAnimationFrame(() => updateMemoPopoverPosition(business.id));
                            }}
                            onMouseLeave={scheduleMemoPopoverClose}
                          >
                            <button
                              type="button"
                              className="company-card__reply-count"
                              aria-label={`${business.name} 메모 ${business.memos.length}개 보기`}
                              aria-expanded={isMemoOpen}
                              onClick={(event) => {
                                event.stopPropagation();
                                openMemoPopover(business.id);
                              }}
                            >
                              <img src="/assets/chat.svg" alt="" aria-hidden="true" className="company-card__reply-icon" />
                              <span>{business.memos.length}</span>
                            </button>

                            {isMemoOpen && memoPopoverPosition
                              ? createPortal(
                                  <div
                                    className="company-card__reply-popover company-card__reply-popover--floating"
                                    role="tooltip"
                                    style={
                                      {
                                        position: 'fixed',
                                        left: `${memoPopoverPosition.left}px`,
                                        top: `${memoPopoverPosition.top}px`,
                                        maxHeight: `${memoPopoverPosition.maxHeight}px`,
                                        opacity: 1,
                                        transform: 'none',
                                        pointerEvents: 'auto',
                                      } as CSSProperties
                                    }
                                    onMouseEnter={clearMemoHideTimer}
                                    onMouseLeave={scheduleMemoPopoverClose}
                                  >
                                    <div className="company-card__reply-popover-head">
                                      <div className="company-card__reply-popover-title">메모</div>
                                      <button type="button" className="company-card__reply-add" onClick={() => openMemoDialog(business.id)}>
                                        메모 추가
                                      </button>
                                    </div>
                                    {business.memos.length ? (
                                      <div className="company-card__reply-popover-list">
                                        {business.memos.map((memo) => {
                                          const isMine = memo.authorId === currentUser?.id;
                                          return (
                                            <div key={memo.id} className="company-card__reply-popover-item">
                                              <div className="company-card__reply-popover-meta">
                                                <span>{memo.authorName || '운영자'}</span>
                                                <span>{formatMemoDateLabel(memo.createdAt)}</span>
                                              </div>
                                              <p>{memo.content}</p>
                                              {isMine ? (
                                                <div className="company-card__reply-popover-actions">
                                                  <button type="button" onClick={() => openMemoDialog(business.id, memo)}>
                                                    수정
                                                  </button>
                                                  <button type="button" onClick={() => void deleteMemo(business.id, memo.id)}>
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

                          <div
                            ref={(node) => {
                              menuWrapRefs.current[business.id] = node;
                            }}
                            className={`company-card__menu-wrap ${openMenuBusinessId === business.id ? 'company-card__menu-wrap--open' : ''}`}
                          >
                            <button
                              type="button"
                              className="company-card__menu-button"
                              aria-label={`${business.name} 더보기`}
                              aria-haspopup="menu"
                              aria-expanded={openMenuBusinessId === business.id}
                              onClick={(event) => {
                                event.stopPropagation();
                                setOpenMenuBusinessId((current) => (current === business.id ? null : business.id));
                              }}
                            >
                              <span className="company-card__menu-icon" aria-hidden="true">
                                ⋯
                              </span>
                            </button>
                          </div>
                        </div>
                      </div>

                      <div className="business-card__info-grid">
                        <div className="business-card__info-item">
                          <span>교육 대상</span>
                          <strong>{business.targetGroups.length ? business.targetGroups.join(', ') : '미지정'}</strong>
                        </div>
                        <div className="business-card__info-item">
                          <span>주무부처</span>
                          <strong>{business.ministries.join(', ') || '미지정'}</strong>
                        </div>
                        <div className="business-card__info-item">
                          <span>전담기관</span>
                          <strong>{business.agencies.join(', ') || '미지정'}</strong>
                        </div>
                        <div className="business-card__info-item">
                          <span>사업 기간</span>
                          <strong>{formatPeriod(business.startDate, business.endDate)}</strong>
                        </div>
                        <div className="business-card__info-item">
                          <span>사업비</span>
                          <strong>{formatBudgetLabel(business.budget)}</strong>
                        </div>
                        <div className="business-card__info-item">
                          <span>담당팀</span>
                          <strong>{business.teamLabel}</strong>
                        </div>
                        <div className="business-card__info-item business-card__info-item--full">
                          <span>등록된 교육과정</span>
                          <strong>{business.courses.length ? `${business.courses.length}개` : '없음'}</strong>
                        </div>
                      </div>
                    </article>
                  );
                })}
              </div>
            </div>
            <aside className="business-detail-panel" aria-label="선택한 사업 상세">
            {selectedBusiness ? (
              <>
                <div className="business-detail-panel__head">
                  <div className="business-detail-panel__title-wrap">
                    <h3 className="business-detail-panel__title">{selectedBusiness.name}</h3>
                    <p className="business-detail-panel__subtitle">{selectedBusiness.overview || '사업 한줄 소개가 없습니다.'}</p>
                  </div>
                </div>

                <div className="business-detail-panel__summary-grid">
                  <div className="business-detail-panel__summary-item">
                    <span>교육 대상</span>
                    <strong>{selectedBusiness.targetGroups.length ? selectedBusiness.targetGroups.join(', ') : '미지정'}</strong>
                  </div>
                  <div className="business-detail-panel__summary-item">
                    <span>주무부처</span>
                    <strong>{selectedBusiness.ministries.join(', ') || '미지정'}</strong>
                  </div>
                  <div className="business-detail-panel__summary-item">
                    <span>전담기관</span>
                    <strong>{selectedBusiness.agencies.join(', ') || '미지정'}</strong>
                  </div>
                  <div className="business-detail-panel__summary-item">
                    <span>사업 기간</span>
                    <strong>{formatPeriod(selectedBusiness.startDate, selectedBusiness.endDate)}</strong>
                  </div>
                  <div className="business-detail-panel__summary-item">
                    <span>사업비</span>
                    <strong>{formatBudgetLabel(selectedBusiness.budget)}</strong>
                  </div>
                  <div className="business-detail-panel__summary-item">
                    <span>담당팀</span>
                    <strong>{selectedBusiness.teamLabel}</strong>
                  </div>
                </div>

                <div className="business-detail-panel__tabs" role="tablist" aria-label="사업 상세 탭">
                  <button
                    type="button"
                    role="tab"
                    aria-selected={businessDetailTab === 'courses'}
                    className={`business-detail-panel__tab ${businessDetailTab === 'courses' ? 'business-detail-panel__tab--active' : ''}`}
                    onClick={() => setBusinessDetailTab('courses')}
                  >
                    등록된 교육과정
                  </button>
                  <button
                    type="button"
                    role="tab"
                    aria-selected={businessDetailTab === 'faq'}
                    className={`business-detail-panel__tab ${businessDetailTab === 'faq' ? 'business-detail-panel__tab--active' : ''}`}
                    onClick={() => setBusinessDetailTab('faq')}
                  >
                    사업 FAQ
                  </button>
                </div>

                {businessDetailTab === 'courses' ? (
                  <div className="business-detail-panel__section">
                    <div className="business-detail-panel__section-head business-detail-panel__section-head--split">
                      <div className="business-detail-panel__section-head-copy">
                        <strong>등록된 교육과정</strong>
                        <span>{selectedBusiness.courses.length}개</span>
                      </div>
                      <button type="button" className="business-detail-panel__inline-button" onClick={() => openCourseDialog(selectedBusiness.id)}>
                        교육과정 등록
                      </button>
                    </div>
                    <PaginationControls
                      totalCount={selectedBusiness.courses.length}
                      pageSize={businessDetailCoursePageSize}
                      currentPage={businessDetailCourseCurrentPage}
                      pageCount={businessDetailCoursePageCount}
                      startIndex={businessDetailCourseStartIndex}
                      endIndex={businessDetailCourseEndIndex}
                      hasPreviousPage={hasPreviousBusinessDetailCoursePage}
                      hasNextPage={hasNextBusinessDetailCoursePage}
                      onPageSizeChange={setBusinessDetailCoursePageSize}
                      onPreviousPage={goToPreviousBusinessDetailCoursePage}
                      onNextPage={goToNextBusinessDetailCoursePage}
                      label="사업 상세 교육과정 페이지네이션"
                      className="business-detail-panel__pagination"
                    />
                    {selectedBusiness.courses.length ? (
                      <div className="business-detail-panel__course-list">
                        {visibleBusinessDetailCourses.map((course) => {
                          const recruitmentStats = getCourseRecruitmentStats(course);
                          const statusLabel = getCourseRecruitmentStatusLabel(course);
                          return (
                            <article
                              key={course.id}
                              className="business-detail-panel__course-item business-detail-panel__course-item--clickable"
                              role="button"
                              tabIndex={0}
                              onClick={() => openCourseDetail(selectedBusiness.id, course.id)}
                              onKeyDown={(event) => {
                                if (event.key === 'Enter' || event.key === ' ') {
                                  event.preventDefault();
                                  openCourseDetail(selectedBusiness.id, course.id);
                                }
                              }}
                            >
                              <div className="business-detail-panel__course-thumb">
                                {course.thumbnail ? (
                                  <img src={course.thumbnail} alt="" />
                                ) : (
                                  <div className="business-detail-panel__course-thumb-empty">썸네일 미등록</div>
                                )}
                              </div>
                              <div className="business-detail-panel__course-body">
                                <div className="business-detail-panel__course-head">
                                  <div className="business-detail-panel__course-head-copy">
                                    <div className="business-detail-panel__course-badges">
                                      <span className="business-detail-panel__course-status">{statusLabel}</span>
                                      {getCourseStatusDdayBadge(course) ? (
                                        <span className="business-detail-panel__course-deadline">{getCourseStatusDdayBadge(course)}</span>
                                      ) : null}
                                      <span
                                        className={`business-detail-panel__course-visibility ${
                                          course.homepagePublic === 'public'
                                            ? 'business-detail-panel__course-visibility--public'
                                            : 'business-detail-panel__course-visibility--private'
                                        }`}
                                      >
                                        {course.homepagePublic === 'public' ? '홈페이지 공개' : '홈페이지 비공개'}
                                      </span>
                                    </div>
                                    <strong>{course.name}</strong>
                                    <span className="business-detail-panel__course-business">{course.businessName}</span>
                                    {course.detailLink ? (
                                      <a
                                        className="business-detail-panel__course-link"
                                        href={course.detailLink}
                                        target="_blank"
                                        rel="noreferrer"
                                        onClick={(event) => event.stopPropagation()}
                                      >
                                        상세페이지 보러가기
                                      </a>
                                    ) : null}
                                  </div>
                                  <div
                                  ref={(node) => {
                                    courseMenuWrapRefs.current[`${selectedBusiness.id}:${course.id}`] = node;
                                  }}
                                  className={`company-card__menu-wrap ${openCourseMenuKey === `${selectedBusiness.id}:${course.id}` ? 'company-card__menu-wrap--open' : ''}`}
                                  onClick={(event) => event.stopPropagation()}
                                >
                                  <button
                                    type="button"
                                    className="company-card__menu-button"
                                    aria-label={`${course.name} 더보기`}
                                    aria-haspopup="menu"
                                    aria-expanded={openCourseMenuKey === `${selectedBusiness.id}:${course.id}`}
                                    onClick={(event) => {
                                      event.stopPropagation();
                                      setOpenCourseMenuKey((current) => (current === `${selectedBusiness.id}:${course.id}` ? null : `${selectedBusiness.id}:${course.id}`));
                                    }}
                                    >
                                      <span className="company-card__menu-icon" aria-hidden="true">
                                        ⋯
                                      </span>
                                    </button>
                                  <div className="company-card__menu company-card__menu--floating" role="menu" aria-label={`${course.name} 메뉴`}>
                                    <button
                                      type="button"
                                      className="company-card__menu-item"
                                      onClick={(event) => {
                                        event.stopPropagation();
                                        openCourseEdit(selectedBusiness.id, course.id);
                                      }}
                                    >
                                      기본 정보 편집
                                    </button>
                                    <button
                                      type="button"
                                      className="company-card__menu-item company-card__menu-item--danger"
                                      onClick={(event) => {
                                        event.stopPropagation();
                                        requestCourseDelete(selectedBusiness.id, course.id);
                                      }}
                                    >
                                      삭제
                                      </button>
                                    </div>
                                  </div>
                                </div>
                                <div className="business-detail-panel__course-meta">
                                  <span className="business-detail-panel__course-meta-item">{course.targetGroups.join(', ') || '교육 대상 미지정'}</span>
                                  <span className="business-detail-panel__course-meta-item">{course.jobFields.join(', ') || '강의 분야 미지정'}</span>
                                  <span className="business-detail-panel__course-meta-item">{course.period || '기간 미정'}</span>
                                </div>
                                <div className="business-detail-panel__course-stats">
                                  <span className="business-course-stat-chip" data-tooltip="이 교육과정의 전체 교육 인원입니다." data-tooltip-side="top">
                                    교육 인원 {course.studentCount ?? 0}명
                                  </span>
                                  <span className="business-course-stat-chip" data-tooltip="현재까지 모집된 인원과 목표 인원을 보여줍니다." data-tooltip-side="top">
                                    {recruitmentStats.currentRecruitCount.toLocaleString('ko-KR')}명 / {recruitmentStats.goalCount.toLocaleString('ko-KR')}명
                                  </span>
                                  <span
                                    className={`business-course-stat-chip business-card__course-increase ${course.todayRecruitIncrease > 0 ? 'business-card__course-increase--up' : ''}`}
                                    data-tooltip="오늘 새롭게 추가된 모집 인원 증가 수입니다."
                                    data-tooltip-side="top"
                                  >
                                    +{course.todayRecruitIncrease}
                                  </span>
                                  <span className="business-course-stat-chip" data-tooltip="목표 인원 대비 현재 모집 인원의 비율입니다." data-tooltip-side="top">
                                    목표 모집율 {recruitmentStats.recruitRate.toFixed(0)}%
                                  </span>
                                </div>
                              </div>
                            </article>
                          );
                        })}
                      </div>
                    ) : (
                      <div className="business-detail-panel__empty">등록된 교육과정이 없습니다. 버튼을 눌러 첫 과정을 등록해 주세요.</div>
                    )}
                  </div>
                ) : (
                  <div className="business-detail-panel__section">
                    <div className="business-detail-panel__faq-head">
                      <div className="business-detail-panel__faq-head-copy">
                        <strong className="business-detail-panel__faq-title">
                          사업 FAQ
                          <button
                            type="button"
                            className="icon-button business-detail-panel__help-icon icon-button--with-tooltip"
                            aria-label="사업 FAQ 도움말"
                            data-tooltip="웹사이트에서 해당 사업의 랜딩/사업 페이지에 보여지는 faq입니다."
                            data-tooltip-side="top"
                          >
                            ?
                          </button>
                          <span className="business-detail-panel__faq-count">{visibleBusinessFaqItems.length}</span>
                        </strong>
                      </div>
                      <div className="business-detail-panel__faq-actions">
                        <button type="button" className="business-course-page__section-button business-course-page__section-button--ghost" onClick={() => void openBusinessFaqCategoryDialog()}>
                          카테고리 추가 및 관리
                        </button>
                        <button type="button" className="business-course-page__section-button" onClick={() => void openBusinessFaqDialog('add')}>
                          FAQ 추가
                        </button>
                      </div>
                    </div>

                    <div className="business-course-page__chip-row" role="tablist" aria-label="FAQ 카테고리 필터">
                      <button
                        type="button"
                        className={`business-course-page__chip business-course-page__chip--faq ${businessFaqCategoryFilterId === '전체' ? 'business-course-page__chip--active' : ''}`}
                        onClick={() => setBusinessFaqCategoryFilterId('전체')}
                      >
                        전체
                      </button>
                      {businessFaqCategories.map((category) => (
                        <button
                          key={category.id}
                          type="button"
                          className={`business-course-page__chip business-course-page__chip--faq ${businessFaqCategoryFilterId === category.id ? 'business-course-page__chip--active' : ''}`}
                          onClick={() => setBusinessFaqCategoryFilterId(category.id)}
                        >
                          {category.name}
                        </button>
                      ))}
                    </div>

                    {visibleBusinessFaqItems.length ? (
                      <div className="business-course-page__table-shell">
                        <table className="faq-page__table business-course-detail-dialog__faq-table">
                          <thead>
                            <tr>
                              <th className="faq-page__col--order">FAQ 순서</th>
                              <th>카테고리</th>
                              <th>질문/답변</th>
                              <th>공개 여부</th>
                              <th className="faq-page__col--actions">더보기</th>
                            </tr>
                          </thead>
                          <tbody>
                            {visibleBusinessFaqItems.map((item) => {
                              const isExpanded = businessFaqExpandedId === item.id;
                              return (
                                <Fragment key={item.id}>
                                  <tr
                                    className={`faq-page__row ${isExpanded ? 'faq-page__row--expanded' : ''}`}
                                    onClick={() => setBusinessFaqExpandedId((current) => (current === item.id ? null : item.id))}
                                  >
                                    <td>{item.order}</td>
                                    <td>{item.categoryName}</td>
                                    <td>
                                      <div className="faq-page__qa-copy">
                                        <div className="faq-page__question">{item.question}</div>
                                        <div className="faq-page__answer">{getCourseFaqSnippet(item.answer)}</div>
                                      </div>
                                    </td>
                                    <td onClick={(event) => event.stopPropagation()}>
                                      <button
                                        type="button"
                                        className={`faq-page__visibility-switch faq-page__visibility-switch--small ${item.is_hidden ? '' : 'faq-page__visibility-switch--active'}`}
                                        aria-pressed={!item.is_hidden}
                                        aria-label={`FAQ ${item.is_hidden ? '비공개' : '공개'} 전환`}
                                        onClick={(event) => {
                                          event.stopPropagation();
                                          void handleToggleBusinessFaqHidden(item.id);
                                        }}
                                      >
                                        <span className="faq-page__visibility-switch-state">{item.is_hidden ? '비공개' : '공개'}</span>
                                        <span className="faq-page__visibility-switch-track" aria-hidden="true">
                                          <span className="faq-page__visibility-switch-thumb" />
                                        </span>
                                      </button>
                                    </td>
                                    <td onClick={(event) => event.stopPropagation()}>
                                      <div className="faq-page__more">
                                        <button
                                          type="button"
                                          className="faq-page__more-button"
                                          aria-label={`${item.question} 더보기`}
                                          onClick={(event) => openBusinessFaqMoreMenu(item.id, event)}
                                        >
                                          <img src="/assets/dots.svg" alt="" aria-hidden="true" className="faq-page__more-icon" />
                                        </button>
                                      </div>
                                    </td>
                                  </tr>
                                      {isExpanded ? (
                                    <tr className="faq-page__expanded-row">
                                      <td colSpan={5}>
                                        <div className="faq-page__expanded-answer">
                                          <strong>답변</strong>
                                          <p className="faq-page__expanded-answer-text">{item.answer}</p>
                                        </div>
                                      </td>
                                    </tr>
                                  ) : null}
                                </Fragment>
                              );
                            })}
                          </tbody>
                        </table>
                      </div>
                    ) : (
                      <div className="business-detail-panel__empty">FAQ가 없습니다.</div>
                    )}
                  </div>
                )}
              </>
            ) : (
              <div className="business-detail-panel__empty business-detail-panel__empty--center">선택한 사업이 없습니다.</div>
            )}
            </aside>
          </div>
        ) : visibleBusinessCourseCards.length ? (
          <div className="business-page__course-view" aria-label="교육과정 목록">
            <PaginationControls
              totalCount={visibleBusinessCourses.length}
              pageSize={businessCoursePageSize}
              currentPage={businessCourseCurrentPage}
              pageCount={businessCoursePageCount}
              startIndex={businessCourseStartIndex}
              endIndex={businessCourseEndIndex}
              hasPreviousPage={hasPreviousBusinessCoursePage}
              hasNextPage={hasNextBusinessCoursePage}
              onPageSizeChange={setBusinessCoursePageSize}
              onPreviousPage={goToPreviousBusinessCoursePage}
              onNextPage={goToNextBusinessCoursePage}
              label="교육과정 카드 페이지네이션"
              className="business-page__pagination"
            />
            <div className="business-card-list business-card-list--course-view">
              {visibleBusinessCourseCards.map((course) => {
                const recruitmentStats = getCourseRecruitmentStats(course);
                const statusLabel = getCourseRecruitmentStatusLabel(course);
                return (
                  <article
                    key={course.id}
                    className="business-detail-panel__course-item business-detail-panel__course-item--clickable business-detail-panel__course-item--course-view"
                    role="button"
                    tabIndex={0}
                    onClick={() => openCourseDetail(course.businessId, course.id)}
                    onKeyDown={(event) => {
                      if (event.key === 'Enter' || event.key === ' ') {
                        event.preventDefault();
                        openCourseDetail(course.businessId, course.id);
                      }
                    }}
                  >
                    <div className="business-detail-panel__course-thumb">
                      {course.thumbnail ? (
                        <img src={course.thumbnail} alt="" />
                      ) : (
                        <div className="business-detail-panel__course-thumb-empty">썸네일 미등록</div>
                      )}
                    </div>
                    <div className="business-detail-panel__course-body">
                        <div className="business-detail-panel__course-head">
                          <div className="business-detail-panel__course-head-copy">
                            <div className="business-detail-panel__course-badges">
                              <span className="business-detail-panel__course-status">{statusLabel}</span>
                              {getCourseStatusDdayBadge(course) ? (
                                <span className="business-detail-panel__course-deadline">{getCourseStatusDdayBadge(course)}</span>
                              ) : null}
                              <span
                                className={`business-detail-panel__course-visibility ${
                                  course.homepagePublic === 'public'
                                    ? 'business-detail-panel__course-visibility--public'
                                    : 'business-detail-panel__course-visibility--private'
                              }`}
                            >
                              {course.homepagePublic === 'public' ? '홈페이지 공개' : '홈페이지 비공개'}
                            </span>
                          </div>
                          <strong>{course.name}</strong>
                          <span className="business-detail-panel__course-business">{course.businessName}</span>
                          {course.detailLink ? (
                            <a
                              className="business-detail-panel__course-link"
                              href={course.detailLink}
                              target="_blank"
                              rel="noreferrer"
                              onClick={(event) => event.stopPropagation()}
                            >
                              상세페이지 보러가기
                            </a>
                          ) : null}
                        </div>
                      </div>
                      <div className="business-detail-panel__course-meta">
                        <span className="business-detail-panel__course-meta-item">{course.targetGroups.join(', ') || '교육 대상 미지정'}</span>
                        <span className="business-detail-panel__course-meta-item">{course.jobFields.join(', ') || '강의 분야 미지정'}</span>
                        <span className="business-detail-panel__course-meta-item">{course.period || '기간 미정'}</span>
                      </div>
                      <div className="business-detail-panel__course-stats">
                        <span className="business-course-stat-chip" data-tooltip="이 교육과정의 전체 교육 인원입니다." data-tooltip-side="top">
                          교육 인원 {course.studentCount ?? 0}명
                        </span>
                        <span className="business-course-stat-chip" data-tooltip="현재까지 모집된 인원과 목표 인원을 보여줍니다." data-tooltip-side="top">
                          {recruitmentStats.currentRecruitCount.toLocaleString('ko-KR')}명 / {recruitmentStats.goalCount.toLocaleString('ko-KR')}명
                        </span>
                        <span
                          className={`business-course-stat-chip business-card__course-increase ${course.todayRecruitIncrease > 0 ? 'business-card__course-increase--up' : ''}`}
                          data-tooltip="오늘 새롭게 추가된 모집 인원 증가 수입니다."
                          data-tooltip-side="top"
                        >
                          +{course.todayRecruitIncrease}
                        </span>
                        <span className="business-course-stat-chip" data-tooltip="목표 인원 대비 현재 모집 인원의 비율입니다." data-tooltip-side="top">
                          목표 모집율 {recruitmentStats.recruitRate.toFixed(0)}%
                        </span>
                      </div>
                    </div>
                  </article>
                );
              })}
            </div>
          </div>
        ) : (
          <div className="business-page__empty">선택한 조건에 맞는 교육과정이 없습니다.</div>
        )
      ) : (
        <div className="business-page__empty">선택한 조건에 맞는 사업이 없습니다.</div>
      )}
      {isDialogOpen ? (
        <div
          className="business-register-dialog"
          role="presentation"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) {
              closeDialog();
            }
          }}
        >
          <div className="business-register-dialog__panel" role="dialog" aria-modal="true" aria-labelledby="business-register-dialog-title">
            <div className="business-register-dialog__header">
              <div>
                <div className="business-register-dialog__eyebrow">{dialogMode === 'edit' ? '사업 정보 편집' : '사업 등록'}</div>
                <h2 id="business-register-dialog-title" className="business-register-dialog__title">
                  {dialogMode === 'edit' ? '사업 정보를 수정합니다' : '신규 사업을 등록합니다'}
                </h2>
              </div>
              <button type="button" className="business-register-dialog__close" aria-label="사업 등록 닫기" onClick={closeDialog}>
                ×
              </button>
            </div>

            <div className="business-register-dialog__body">
              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">
                  사업명 <span className="business-register-dialog__required">필수</span>
                </span>
                <input
                  type="text"
                  value={draft.name}
                  aria-invalid={Boolean(draftErrors.name)}
                  onChange={(event) => setDraft((current) => ({ ...current, name: event.target.value }))}
                  placeholder="사업명을 입력해 주세요"
                />
                {draftErrors.name ? <div className="business-register-dialog__error">{draftErrors.name}</div> : null}
              </label>

              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">브랜드</span>
                <input type="text" value={currentBrandLabel} readOnly />
              </label>

              <label className="business-register-dialog__field business-register-dialog__field--wide">
                <span className="business-register-dialog__label">사업 개요</span>
                <textarea
                  value={draft.overview}
                  onChange={(event) => setDraft((current) => ({ ...current, overview: event.target.value.slice(0, 200) }))}
                  placeholder="최대 200자까지 입력할 수 있습니다"
                />
                <div className="business-register-dialog__counter">{draft.overview.length}/200</div>
              </label>

              <fieldset className="business-register-dialog__field business-register-dialog__field--wide">
                <legend className="business-register-dialog__label">
                  교육 대상 <span className="business-register-dialog__required">필수</span>
                </legend>
                <div className="business-register-dialog__toggle-group">
                  {BUSINESS_TARGET_OPTIONS.map((target) => {
                    const isActive = draft.targetGroups.includes(target);
                    return (
                      <button
                        key={target}
                        type="button"
                        className={`business-register-dialog__toggle ${isActive ? 'business-register-dialog__toggle--active' : ''}`}
                        onClick={() =>
                          setDraft((current) => ({
                            ...current,
                            targetGroups: current.targetGroups.includes(target)
                              ? current.targetGroups.filter((item) => item !== target)
                              : [...current.targetGroups, target],
                          }))
                        }
                      >
                        {target}
                      </button>
                    );
                  })}
                </div>
                {draftErrors.targetGroups ? <div className="business-register-dialog__error">{draftErrors.targetGroups}</div> : null}
              </fieldset>

              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">주무부처</span>
                <MultiDropdownSelect
                  label="주무부처"
                  values={draft.ministries}
                  placeholder="주무부처 선택"
                  options={ministryOptions.filter((option) => option !== '전체').map((option) => ({ label: option, value: option }))}
                  onChange={(nextValues) => setDraft((current) => ({ ...current, ministries: nextValues }))}
                  ariaInvalid={Boolean(draftErrors.ministry)}
                />
                {draftErrors.ministry ? <div className="business-register-dialog__error">{draftErrors.ministry}</div> : null}
              </label>

              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">전담기관</span>
                <MultiDropdownSelect
                  label="전담기관"
                  values={draft.agencies}
                  placeholder="전담기관 선택"
                  options={agencyOptions.filter((option) => option !== '전체').map((option) => ({ label: option, value: option }))}
                  onChange={(nextValues) => setDraft((current) => ({ ...current, agencies: nextValues }))}
                  ariaInvalid={Boolean(draftErrors.agency)}
                />
                {draftErrors.agency ? <div className="business-register-dialog__error">{draftErrors.agency}</div> : null}
              </label>

              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">
                  시작일 <span className="business-register-dialog__required">필수</span>
                </span>
                <DateField
                  label="시작일"
                  value={draft.startDate}
                  ariaInvalid={Boolean(draftErrors.startDate)}
                  onChange={(nextValue) => updateDraftDates('startDate', nextValue)}
                />
                {draftErrors.startDate ? <div className="business-register-dialog__error">{draftErrors.startDate}</div> : null}
              </label>

              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">
                  종료일 <span className="business-register-dialog__required">필수</span>
                </span>
                <DateField
                  label="종료일"
                  value={draft.endDate}
                  ariaInvalid={Boolean(draftErrors.endDate)}
                  onChange={(nextValue) => updateDraftDates('endDate', nextValue)}
                />
                {draftErrors.endDate ? <div className="business-register-dialog__error">{draftErrors.endDate}</div> : null}
              </label>

              <div className="business-register-dialog__field business-register-dialog__field--wide business-register-dialog__field--summary" aria-live="polite">
                <span className="business-register-dialog__label">기간</span>
                <div className={`business-register-dialog__summary-value${durationLabel ? '' : ' business-register-dialog__summary-value--placeholder'}`}>
                  {durationLabel ?? '시작일과 종료일을 선택하면 자동 계산됩니다.'}
                </div>
              </div>

              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">사업비</span>
                <div className="business-register-dialog__input-affix">
                  <input
                    type="text"
                    inputMode="numeric"
                    value={draft.budget}
                    aria-invalid={Boolean(draftErrors.budget)}
                    onChange={(event) => setDraft((current) => ({ ...current, budget: formatCurrency(event.target.value) }))}
                    placeholder="0"
                  />
                  <span className="business-register-dialog__input-suffix" aria-hidden="true">
                    원
                  </span>
                </div>
                {budgetUnitLabel ? <div className="business-register-dialog__helper">단위 환산: {budgetUnitLabel}</div> : null}
                {draftErrors.budget ? <div className="business-register-dialog__error">{draftErrors.budget}</div> : null}
              </label>

              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">
                  담당팀 <span className="business-register-dialog__required">필수</span>
                </span>
                <MultiDropdownSelect
                  label="담당팀"
                  values={draft.teams}
                  placeholder="담당팀 선택"
                  options={teamSelectOptions}
                  onChange={(nextValues) => setDraft((current) => ({ ...current, teams: nextValues }))}
                  ariaInvalid={Boolean(draftErrors.team)}
                />
                {draftErrors.team ? <div className="business-register-dialog__error">{draftErrors.team}</div> : null}
              </label>
            </div>

            <div className="business-register-dialog__footer">
              <button type="button" className="business-register-dialog__button business-register-dialog__button--secondary" onClick={closeDialog}>
                취소
              </button>
              <button
                type="button"
                className="business-register-dialog__button business-register-dialog__button--primary"
                onClick={() => void submitDialog()}
                disabled={isSubmitting}
              >
                {isSubmitting ? '저장 중...' : dialogMode === 'edit' ? '수정' : '등록'}
              </button>
            </div>
          </div>
        </div>
      ) : null}

      {isMaster && isOptionEditorOpen ? (
        <div
          className="business-register-dialog"
          role="presentation"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) {
              setIsOptionEditorOpen(false);
              setOptionEditorError(null);
            }
          }}
        >
          <div className="business-register-dialog__panel business-register-dialog__panel--options" role="dialog" aria-modal="true" aria-labelledby="business-option-dialog-title">
            <div className="business-register-dialog__header">
              <div>
                <div className="business-register-dialog__eyebrow">옵션 편집</div>
                <h2 id="business-option-dialog-title" className="business-register-dialog__title">
                  주무부처 / 전담기관 편집
                </h2>
              </div>
              <button
                type="button"
                className="business-register-dialog__close"
                aria-label="옵션 편집 닫기"
                onClick={() => {
                  setIsOptionEditorOpen(false);
                  setOptionEditorError(null);
                }}
              >
                ×
              </button>
            </div>

            <div className="business-register-dialog__body business-register-dialog__body--options">
              <ManagedOptionColumn
                title="주무부처"
                items={ministryOptions.filter((option) => option !== '전체')}
                placeholder="주무부처 추가"
                onAdd={async (value) => {
                  setIsOptionEditorSubmitting(true);
                  try {
                    const created = await createBusinessOption('ministry', value, businessOptions.filter((option) => option.type === 'ministry').length);
                    setBusinessOptions((current) => [...current, created]);
                    setOptionEditorError(null);
                    showSaveModal('추가되었습니다.');
                    return true;
                  } catch (error) {
                    setOptionEditorError(error instanceof Error ? error.message : '주무부처를 저장하지 못했습니다.');
                    return false;
                  } finally {
                    setIsOptionEditorSubmitting(false);
                  }
                }}
                onRemove={async (value) => {
                  const isInUse = businesses.some((business) => normalizeStringArray(business.ministries).includes(value));
                  if (isInUse) {
                    setOptionEditorError('등록된 사업에서 사용 중인 주무부처는 삭제할 수 없습니다.');
                    return;
                  }
                  setOptionEditorError(null);
                  setPendingOptionDelete({ type: 'ministry', label: value });
                }}
              />

              <ManagedOptionColumn
                title="전담기관"
                items={agencyOptions.filter((option) => option !== '전체')}
                placeholder="전담기관 추가"
                onAdd={async (value) => {
                  setIsOptionEditorSubmitting(true);
                  try {
                    const created = await createBusinessOption('agency', value, businessOptions.filter((option) => option.type === 'agency').length);
                    setBusinessOptions((current) => [...current, created]);
                    setOptionEditorError(null);
                    showSaveModal('추가되었습니다.');
                    return true;
                  } catch (error) {
                    setOptionEditorError(error instanceof Error ? error.message : '전담기관을 저장하지 못했습니다.');
                    return false;
                  } finally {
                    setIsOptionEditorSubmitting(false);
                  }
                }}
                onRemove={async (value) => {
                  const isInUse = businesses.some((business) => normalizeStringArray(business.agencies).includes(value));
                  if (isInUse) {
                    setOptionEditorError('등록된 사업에서 사용 중인 전담기관은 삭제할 수 없습니다.');
                    return;
                  }
                  setOptionEditorError(null);
                  setPendingOptionDelete({ type: 'agency', label: value });
                }}
              />
            </div>

            {optionEditorError ? <div className="business-register-dialog__error business-register-dialog__error--dialog">{optionEditorError}</div> : null}

            <div className="business-register-dialog__footer">
              <button
                type="button"
                className="business-register-dialog__button business-register-dialog__button--secondary"
                onClick={() => {
                  setIsOptionEditorOpen(false);
                  setOptionEditorError(null);
                }}
                disabled={isOptionEditorSubmitting}
              >
                닫기
              </button>
            </div>
          </div>
        </div>
      ) : null}

      {deletingBusinessId ? (
        <TagDialog
          titleId="business-delete-dialog-title"
          eyebrow="사업 삭제"
          title="사업을 삭제하시겠습니까?"
          description="삭제한 사업 정보는 되돌릴 수 없습니다."
          isRemoval
          showField={false}
          value=""
          confirmLabel="확인"
          onChange={() => undefined}
          onClose={() => setDeletingBusinessId(null)}
          onConfirm={() => void confirmDeleteBusiness()}
        />
      ) : null}

      {pendingOptionDelete ? (
        <TagDialog
          titleId="business-option-delete-dialog-title"
          eyebrow={pendingOptionDelete.type === 'ministry' ? '주무부처 삭제' : '전담기관 삭제'}
          title={`${pendingOptionDelete.type === 'ministry' ? '주무부처' : '전담기관'}를 삭제하시겠습니까?`}
          description={`"${pendingOptionDelete.label}" 항목을 삭제합니다.`}
          isRemoval
          showField={false}
          value=""
          confirmLabel="확인"
          onChange={() => undefined}
          onClose={() => {
            setPendingOptionDelete(null);
            setOptionEditorError(null);
          }}
          onConfirm={() => void confirmBusinessOptionDelete()}
        />
      ) : null}

      {pendingCourseDelete ? (
        <TagDialog
          titleId="business-course-delete-dialog-title"
          eyebrow="교육과정 삭제"
          title="교육과정을 삭제하시겠습니까?"
          description={`"${pendingCourseDelete.label}" 과정을 삭제합니다.`}
          isRemoval
          showField={false}
          value=""
          confirmLabel="확인"
          onChange={() => undefined}
          onClose={() => setPendingCourseDelete(null)}
          onConfirm={() => void confirmDeleteCourse()}
        />
      ) : null}

      {memoDialogBusinessId ? (
        <TagDialog
          titleId="business-memo-dialog-title"
          eyebrow={memoEditTargetId ? '메모 수정' : '메모 추가'}
          title={memoEditTargetId ? '메모를 수정하시겠습니까?' : '메모를 작성하시겠습니까?'}
          description={memoEditTargetId ? '수정한 메모는 기존 메모를 덮어씁니다.' : '메모를 남기면 툴팁에서 다시 확인할 수 있습니다.'}
          value={memoDraft}
          label="메모"
          placeholder="예: 이번 분기 우선 연락"
          confirmLabel={memoEditTargetId ? '수정' : '저장'}
          onChange={setMemoDraft}
          onClose={closeMemoDialog}
          onConfirm={() => void saveMemo(memoDialogBusinessId)}
        />
      ) : null}

      {courseApplicantTagDialogMemberId && courseApplicantTagDialogMode ? (
        <TagDialog
          titleId="course-applicant-tag-dialog-title"
          eyebrow={courseApplicantTagDialogMode === 'remove' ? '태그 해제' : '태그 추가'}
          title={courseApplicantTagDialogMode === 'remove' ? '태그를 해제하시겠습니까?' : '태그를 설정하시겠습니까?'}
          description={
            courseApplicantTagDialogMode === 'remove'
              ? '태그를 해제하면 점 표시만 회색으로 돌아갑니다.'
              : '메모는 선택 사항입니다. 필요하면 태그와 함께 참고 메모를 남겨두세요.'
          }
          isRemoval={courseApplicantTagDialogMode === 'remove'}
          showField={courseApplicantTagDialogMode === 'add'}
          value={courseApplicantTagMemoDraft}
          label="메모"
          placeholder="예: 이번 분기 우선 연락"
          confirmLabel={courseApplicantTagDialogMode === 'remove' ? '확인' : '저장'}
          onChange={setCourseApplicantTagMemoDraft}
          onClose={closeCourseApplicantTagDialog}
          onConfirm={() => void confirmCourseApplicantTagDialog()}
        />
      ) : null}

      {courseApplicantMemoDialogMemberId ? (
        <TagDialog
          titleId="course-applicant-memo-dialog-title"
          eyebrow={courseApplicantMemoEditTargetId ? '메모 수정' : '메모 추가'}
          title={courseApplicantMemoEditTargetId ? '메모를 수정하시겠습니까?' : '메모를 작성하시겠습니까?'}
          description={courseApplicantMemoEditTargetId ? '수정한 메모는 기존 메모를 덮어씁니다.' : '메모를 남기면 툴팁에서 다시 확인할 수 있습니다.'}
          isRemoval={false}
          showField
          value={courseApplicantMemoDraft}
          label="메모"
          placeholder="예: 이번 분기 우선 연락"
          confirmLabel={courseApplicantMemoEditTargetId ? '수정' : '저장'}
          onChange={setCourseApplicantMemoDraft}
          onClose={closeCourseApplicantMemoDialog}
          onConfirm={() => void saveCourseApplicantMemo(courseApplicantMemoDialogMemberId)}
        />
      ) : null}

      {isCourseDialogOpen && courseDialogBusiness ? (
        <div
          className="business-register-dialog"
          role="presentation"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) {
              closeCourseDialog();
            }
          }}
        >
          <div className="business-register-dialog__panel business-register-dialog__panel--course" role="dialog" aria-modal="true" aria-labelledby="business-course-dialog-title">
            <div className="business-register-dialog__header">
              <div>
                <div className="business-register-dialog__eyebrow">{courseDialogMode === 'edit' ? '교육과정 편집' : '교육과정 등록'}</div>
                <h2 id="business-course-dialog-title" className="business-register-dialog__title">
                  {courseDialogMode === 'edit' ? `${courseDialogBusiness.name} 교육과정을 수정합니다` : `${courseDialogBusiness.name}에 새 교육과정을 등록합니다`}
                </h2>
              </div>
              <button
                type="button"
                className="business-register-dialog__close"
                aria-label={courseDialogMode === 'edit' ? '교육과정 편집 닫기' : '교육과정 등록 닫기'}
                onClick={closeCourseDialog}
              >
                ×
              </button>
            </div>

            <div className="business-register-dialog__body business-register-dialog__body--course">
              <div className="business-register-dialog__field business-register-dialog__field--wide">
                <span className="business-register-dialog__label">사업명</span>
                <input type="text" value={courseDialogBusiness.name} readOnly />
              </div>

              <label className="business-register-dialog__field business-register-dialog__field--wide">
                <span className="business-register-dialog__label">
                  과정명 <span className="business-register-dialog__required">필수</span>
                </span>
                <input
                  type="text"
                  value={courseDraft.name}
                  aria-invalid={Boolean(courseDraftErrors.name)}
                  onChange={(event) => setCourseDraft((current) => ({ ...current, name: event.target.value }))}
                  placeholder="과정명을 입력해 주세요"
                />
                {courseDraftErrors.name ? <div className="business-register-dialog__error">{courseDraftErrors.name}</div> : null}
              </label>

              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">
                  교육 대상 <span className="business-register-dialog__required">필수</span>
                </span>
                <MultiDropdownSelect
                  label="교육 대상"
                  values={courseDraft.targetGroups}
                  placeholder="교육 대상 선택"
                  options={(courseDialogBusiness.targetGroups.length ? courseDialogBusiness.targetGroups : BUSINESS_TARGET_OPTIONS).map((option) => ({
                    label: option,
                    value: option,
                  }))}
                  onChange={(nextValues) => setCourseDraft((current) => ({ ...current, targetGroups: nextValues }))}
                  ariaInvalid={Boolean(courseDraftErrors.targetGroups)}
                />
                {courseDraftErrors.targetGroups ? <div className="business-register-dialog__error">{courseDraftErrors.targetGroups}</div> : null}
              </label>

              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">
                  직무 분야 <span className="business-register-dialog__required">필수</span>
                </span>
                <MultiDropdownSelect
                  label="직무 분야"
                  values={courseDraft.jobFields}
                  placeholder="직무 분야 선택"
                  options={COURSE_JOB_FIELD_OPTIONS.map((option) => ({ label: option, value: option }))}
                  onChange={(nextValues) => setCourseDraft((current) => ({ ...current, jobFields: nextValues }))}
                  ariaInvalid={Boolean(courseDraftErrors.jobFields)}
                />
                {courseDraftErrors.jobFields ? <div className="business-register-dialog__error">{courseDraftErrors.jobFields}</div> : null}
              </label>

              <div className="business-register-dialog__field-row">
                <label className="business-register-dialog__field">
                  <span className="business-register-dialog__label">
                    교육 인원 <span className="business-register-dialog__required">필수</span>
                  </span>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={courseDraft.studentCount}
                    aria-invalid={Boolean(courseDraftErrors.studentCount)}
                    onChange={(event) => {
                      const nextValue = formatCurrency(event.target.value);
                      setCourseDraft((current) => {
                        const nextDraft = {
                          ...current,
                          studentCount: nextValue,
                          goalCount: current.goalMultiplier
                            ? formatCurrency(
                                String(
                                  Math.max(
                                    1,
                                    Math.round((parseIntegerOrNull(nextValue) ?? 0) * (parseDecimalOrNull(current.goalMultiplier) ?? 1)),
                                  ),
                                ),
                              )
                            : current.goalCount,
                        };
                        return nextDraft;
                      });
                    }}
                    placeholder="0"
                  />
                  {courseDraftErrors.studentCount ? <div className="business-register-dialog__error">{courseDraftErrors.studentCount}</div> : null}
                </label>

                <div className="business-course-dialog__goal-block business-register-dialog__field">
                  <span className="business-register-dialog__label">
                    모집 목표 인원 <span className="business-register-dialog__required">필수</span>
                  </span>
                  <div className="business-course-dialog__goal-row">
                    <input
                      type="text"
                      inputMode="numeric"
                      value={courseDraft.goalCount}
                      aria-invalid={Boolean(courseDraftErrors.goalCount)}
                      onChange={(event) =>
                        setCourseDraft((current) => ({
                          ...current,
                          goalCount: formatCurrency(event.target.value),
                          goalMultiplier: '',
                        }))
                      }
                      placeholder="0"
                    />
                    <div className="business-course-dialog__goal-buttons">
                      {[1, 1.5, 2, 3].map((multiplier) => {
                        const isActive = courseDraft.goalMultiplier === String(multiplier);
                        return (
                          <button
                            key={multiplier}
                            type="button"
                            className={`business-course-dialog__goal-button ${isActive ? 'business-course-dialog__goal-button--active' : ''}`}
                            onClick={() => {
                              const studentCount = parseIntegerOrNull(courseDraft.studentCount) ?? 0;
                              const nextGoal = studentCount ? Math.max(1, Math.round(studentCount * multiplier)) : 0;
                              setCourseDraft((current) => ({
                                ...current,
                                goalMultiplier: String(multiplier),
                                goalCount: nextGoal ? formatCurrency(String(nextGoal)) : current.goalCount,
                              }));
                            }}
                          >
                            {multiplier}배
                          </button>
                        );
                      })}
                    </div>
                  </div>
                  {courseDraftErrors.goalCount ? <div className="business-register-dialog__error">{courseDraftErrors.goalCount}</div> : null}
                </div>
              </div>

              {isInsideOutBrand ? (
                <label className="business-register-dialog__field business-register-dialog__field--wide">
                  <span className="business-register-dialog__label">누적 수강생 수</span>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={courseDraft.cumulativeStudentCount}
                    onChange={(event) =>
                      setCourseDraft((current) => ({
                        ...current,
                        cumulativeStudentCount: formatCurrency(event.target.value),
                      }))
                    }
                    placeholder="0"
                  />
                </label>
              ) : null}

              <label className="business-register-dialog__field business-register-dialog__field--wide">
                <span className="business-register-dialog__label">구글 드라이브 링크</span>
                <input
                  type="url"
                  value={courseDraft.googleDriveLink}
                  onChange={(event) => setCourseDraft((current) => ({ ...current, googleDriveLink: event.target.value }))}
                  placeholder="https://drive.google.com/..."
                />
              </label>

              <div className="business-register-dialog__field business-register-dialog__field--wide">
                <span className="business-register-dialog__label">
                  교육비 <span className="business-register-dialog__required">필수</span>
                </span>
                <div className="business-course-dialog__toggle-row">
                  {[
                    { label: '무료', value: 'free' as const },
                    { label: '유료', value: 'paid' as const },
                  ].map((option) => {
                    const isActive = courseDraft.feeMode === option.value;
                    return (
                      <button
                        key={option.value}
                        type="button"
                        className={`business-register-dialog__toggle ${isActive ? 'business-register-dialog__toggle--active' : ''}`}
                        onClick={() =>
                          setCourseDraft((current) => {
                            const nextDraft = {
                              ...current,
                              feeMode: option.value,
                              finalFee: option.value === 'free' ? '0' : current.finalFee,
                            };
                            return updateCourseFeePreview(nextDraft);
                          })
                        }
                      >
                        {option.label}
                      </button>
                    );
                  })}
                </div>
                {courseDraft.feeMode === 'paid' ? (
                  <div className="business-course-dialog__split-fields">
                    <label className="business-register-dialog__field">
                      <span className="business-register-dialog__label">기존 금액</span>
                      <input
                        type="text"
                        inputMode="numeric"
                        value={courseDraft.baseFee}
                        onChange={(event) =>
                          setCourseDraft((current) =>
                            updateCourseFeePreview({
                              ...current,
                              baseFee: formatCurrency(event.target.value),
                            }),
                          )
                        }
                        placeholder="0"
                      />
                      </label>
                    <div className="business-course-dialog__discount-field">
                      <label className="business-register-dialog__field">
                      <span className="business-register-dialog__label">할인율</span>
                        <div className="business-register-dialog__input-affix">
                          <input
                            type="text"
                            inputMode="decimal"
                            value={courseDraft.discountRate}
                            onChange={(event) =>
                              setCourseDraft((current) =>
                                updateCourseFeePreview({
                                  ...current,
                                  discountRate: event.target.value.replace(/[^\d.]/g, ''),
                                }),
                              )
                            }
                            placeholder="0"
                          />
                          <span className="business-register-dialog__input-suffix">%</span>
                        </div>
                      </label>
                      <button
                        type="button"
                        className="business-course-dialog__discount-reset"
                        onClick={() =>
                          setCourseDraft((current) =>
                            updateCourseFeePreview({
                              ...current,
                              discountRate: '0',
                            }),
                          )
                        }
                      >
                        할인 없음
                      </button>
                    </div>
                    <label className="business-register-dialog__field business-register-dialog__field--wide">
                      <span className="business-register-dialog__label">최종 금액</span>
                      <input type="text" value={courseFeePreview} readOnly placeholder="자동 계산" />
                      {courseFeePreview ? (
                        <div className="business-register-dialog__helper">
                          환산 금액 {courseFeePreview} · {courseFeePreviewUnitLabel || courseFeePreview}
                        </div>
                      ) : null}
                    </label>
                  </div>
                ) : (
                  <div className="business-register-dialog__help-text">무료 과정은 최종 금액이 0원으로 저장됩니다.</div>
                )}
                {courseDraftErrors.fee ? <div className="business-register-dialog__error">{courseDraftErrors.fee}</div> : null}
              </div>

              <div className="business-register-dialog__field business-register-dialog__field--wide">
                <span className="business-register-dialog__label">
                  교육과정 홈페이지 공개 여부 <span className="business-register-dialog__required">필수</span>
                </span>
                <div className="business-course-dialog__switch-wrap">
                  <button
                    type="button"
                    className={`business-course-dialog__switch business-course-dialog__switch--inline ${courseDraft.homepagePublic === 'public' ? 'business-course-dialog__switch--active' : ''}`}
                    aria-pressed={courseDraft.homepagePublic === 'public'}
                    onClick={() => setCourseDraft((current) => ({ ...current, homepagePublic: current.homepagePublic === 'public' ? 'private' : 'public' }))}
                  >
                    <span className="business-course-dialog__switch-copy">
                      <span className="business-course-dialog__switch-title">공개 여부</span>
                      <span className="business-course-dialog__switch-state">{courseDraft.homepagePublic === 'public' ? '공개' : '비공개'}</span>
                    </span>
                    <span className="business-course-dialog__switch-track" aria-hidden="true">
                      <span className="business-course-dialog__switch-thumb" />
                    </span>
                  </button>
                </div>
                {courseDraftErrors.publicStatus ? <div className="business-register-dialog__error">{courseDraftErrors.publicStatus}</div> : null}
              </div>

              <div className="business-register-dialog__field business-register-dialog__field--wide">
                <span className="business-register-dialog__label">
                  정식 모집 기간 <span className="business-register-dialog__required">필수</span>
                </span>
                <div className="business-course-dialog__date-grid">
                  <div className="business-course-dialog__datetime-group">
                    <DateField
                      label="정식 모집 시작일"
                      value={getDatePart(courseDraft.registrationStartDate)}
                      onChange={(nextValue) =>
                        setCourseDraft((current) => ({
                          ...current,
                          registrationStartDate: mergeDateAndTime(nextValue, getTimePart(current.registrationStartDate, '00:00')),
                        }))
                      }
                      ariaInvalid={Boolean(courseDraftErrors.registrationPeriod)}
                    />
                    <input
                      type="time"
                      className="business-course-dialog__time-input"
                      value={getTimePart(courseDraft.registrationStartDate, '00:00')}
                      onChange={(event) =>
                        setCourseDraft((current) => ({
                          ...current,
                          registrationStartDate: mergeDateAndTime(getDatePart(current.registrationStartDate), event.target.value),
                        }))
                      }
                      disabled={!getDatePart(courseDraft.registrationStartDate)}
                    />
                  </div>
                  <div className="business-course-dialog__datetime-group">
                    <DateField
                      label="정식 모집 종료일"
                      value={getDatePart(courseDraft.registrationEndDate)}
                      onChange={(nextValue) =>
                        setCourseDraft((current) => ({
                          ...current,
                          registrationEndDate: mergeDateAndTime(nextValue, getTimePart(current.registrationEndDate, '23:59')),
                        }))
                      }
                      ariaInvalid={Boolean(courseDraftErrors.registrationPeriod)}
                    />
                    <input
                      type="time"
                      className="business-course-dialog__time-input"
                      value={getTimePart(courseDraft.registrationEndDate, '23:59')}
                      onChange={(event) =>
                        setCourseDraft((current) => ({
                          ...current,
                          registrationEndDate: mergeDateAndTime(getDatePart(current.registrationEndDate), event.target.value),
                        }))
                      }
                      disabled={!getDatePart(courseDraft.registrationEndDate)}
                    />
                  </div>
                </div>
                {registrationPeriodSummary ? <div className="business-register-dialog__period-summary">{registrationPeriodSummary}</div> : null}
                <div className="business-register-dialog__period-note">
                  1차, 2차 모집을 진행해도 총 모집 기간으로 선택하고 세부 일정은 교육과정 메모에 남겨주세요.
                </div>
                <label className="business-register-dialog__field business-register-dialog__field--wide business-course-dialog__inline-link">
                  <span className="business-register-dialog__label">정식 모집 신청 링크</span>
                  <input
                    type="url"
                    value={courseDraft.registrationLink}
                    onChange={(event) => setCourseDraft((current) => ({ ...current, registrationLink: event.target.value }))}
                    placeholder="https://..."
                  />
                  <div className="business-course-dialog__link-actions">
                    <button type="button" className="business-course-dialog__link-action" onClick={() => window.open('https://catchform.vercel.app/admin', '_blank', 'noopener,noreferrer')}>
                      캐치폼으로 바로가기
                    </button>
                    <button
                      type="button"
                      className="business-course-dialog__link-action"
                      onClick={() => {
                        const targetUrl = courseDraft.registrationLink.trim();
                        if (!targetUrl) return;
                        window.open(targetUrl, '_blank', 'noopener,noreferrer');
                      }}
                      disabled={!courseDraft.registrationLink.trim()}
                    >
                      미리보기
                    </button>
                  </div>
                </label>
                {courseDraftErrors.registrationPeriod ? <div className="business-register-dialog__error">{courseDraftErrors.registrationPeriod}</div> : null}
              </div>

              <div className="business-register-dialog__field business-register-dialog__field--wide">
                <span className="business-register-dialog__label">사전 모집 기간</span>
                <div className="business-course-dialog__switch-wrap">
                  <button
                    type="button"
                    className={`business-course-dialog__switch business-course-dialog__switch--inline ${courseDraft.preregistrationEnabled ? 'business-course-dialog__switch--active' : ''}`}
                    aria-pressed={courseDraft.preregistrationEnabled}
                    onClick={() =>
                      setCourseDraft((current) => ({
                        ...current,
                        preregistrationEnabled: !current.preregistrationEnabled,
                        preregistrationStartDate: current.preregistrationEnabled ? '' : current.preregistrationStartDate,
                        preregistrationEndDate: current.preregistrationEnabled ? '' : current.preregistrationEndDate,
                        preregistrationLink: current.preregistrationEnabled ? '' : current.preregistrationLink,
                      }))
                    }
                    >
                    <span className="business-course-dialog__switch-copy">
                      <span className="business-course-dialog__switch-title">사전 모집</span>
                      <span className="business-course-dialog__switch-state">{courseDraft.preregistrationEnabled ? '사용' : '안 함'}</span>
                    </span>
                    <span className="business-course-dialog__switch-track" aria-hidden="true">
                      <span className="business-course-dialog__switch-thumb" />
                    </span>
                  </button>
                </div>
                {courseDraft.preregistrationEnabled && preregistrationPeriodSummary ? (
                  <div className="business-register-dialog__period-summary">{preregistrationPeriodSummary}</div>
                ) : null}
                {courseDraft.preregistrationEnabled ? (
                  <div className="business-course-dialog__stack">
                    <div className="business-course-dialog__date-grid">
                      <div className="business-course-dialog__datetime-group">
                        <DateField
                          label="사전 모집 시작일"
                          value={getDatePart(courseDraft.preregistrationStartDate)}
                          onChange={(nextValue) =>
                            setCourseDraft((current) => ({
                              ...current,
                              preregistrationStartDate: mergeDateAndTime(nextValue, getTimePart(current.preregistrationStartDate, '00:00')),
                            }))
                          }
                          ariaInvalid={Boolean(courseDraftErrors.preregistrationPeriod)}
                        />
                        <input
                          type="time"
                          className="business-course-dialog__time-input"
                          value={getTimePart(courseDraft.preregistrationStartDate, '00:00')}
                          onChange={(event) =>
                            setCourseDraft((current) => ({
                              ...current,
                              preregistrationStartDate: mergeDateAndTime(getDatePart(current.preregistrationStartDate), event.target.value),
                            }))
                          }
                          disabled={!getDatePart(courseDraft.preregistrationStartDate)}
                        />
                      </div>
                      <div className="business-course-dialog__datetime-group">
                        <DateField
                          label="사전 모집 종료일"
                          value={getDatePart(courseDraft.preregistrationEndDate)}
                          onChange={(nextValue) =>
                            setCourseDraft((current) => ({
                              ...current,
                              preregistrationEndDate: mergeDateAndTime(nextValue, getTimePart(current.preregistrationEndDate, '23:59')),
                            }))
                          }
                          ariaInvalid={Boolean(courseDraftErrors.preregistrationPeriod)}
                        />
                        <input
                          type="time"
                          className="business-course-dialog__time-input"
                          value={getTimePart(courseDraft.preregistrationEndDate, '23:59')}
                          onChange={(event) =>
                            setCourseDraft((current) => ({
                              ...current,
                              preregistrationEndDate: mergeDateAndTime(getDatePart(current.preregistrationEndDate), event.target.value),
                            }))
                          }
                          disabled={!getDatePart(courseDraft.preregistrationEndDate)}
                        />
                      </div>
                    </div>
                    <label className="business-register-dialog__field">
                      <span className="business-register-dialog__label">사전 모집 신청 링크</span>
                      <input
                        type="url"
                        value={courseDraft.preregistrationLink}
                        onChange={(event) => setCourseDraft((current) => ({ ...current, preregistrationLink: event.target.value }))}
                        placeholder="https://..."
                      />
                      <div className="business-course-dialog__link-actions">
                        <button type="button" className="business-course-dialog__link-action" onClick={() => window.open('https://catchform.vercel.app/admin', '_blank', 'noopener,noreferrer')}>
                          캐치폼으로 바로가기
                        </button>
                        <button
                          type="button"
                          className="business-course-dialog__link-action"
                          onClick={() => {
                            const targetUrl = courseDraft.preregistrationLink.trim();
                            if (!targetUrl) return;
                            window.open(targetUrl, '_blank', 'noopener,noreferrer');
                          }}
                          disabled={!courseDraft.preregistrationLink.trim()}
                        >
                          미리보기
                        </button>
                      </div>
                    </label>
                    {courseDraftErrors.preregistrationPeriod ? <div className="business-register-dialog__error">{courseDraftErrors.preregistrationPeriod}</div> : null}
                  </div>
                ) : null}
              </div>

              <div className="business-register-dialog__field business-register-dialog__field--wide">
                <span className="business-register-dialog__label">총 교육기간</span>
                <label className="business-course-dialog__check">
                  <input
                    type="checkbox"
                    checked={courseDraft.totalPeriodFlexible}
                    onChange={(event) =>
                      setCourseDraft((current) => ({
                        ...current,
                        totalPeriodFlexible: event.target.checked,
                        totalStartDate: event.target.checked ? '' : current.totalStartDate,
                        totalEndDate: event.target.checked ? '' : current.totalEndDate,
                      }))
                    }
                  />
                  <span>총 교육일자 미정 또는 상시</span>
                </label>
                <div className="business-course-dialog__date-grid">
                  <DateField
                    label="총 교육 시작일"
                    value={courseDraft.totalStartDate}
                    disabled={courseDraft.totalPeriodFlexible}
                    onChange={(nextValue) =>
                      setCourseDraft((current) => ({
                        ...current,
                        totalStartDate: nextValue,
                      }))
                    }
                    ariaInvalid={Boolean(courseDraftErrors.totalPeriod)}
                  />
                  <DateField
                    label="총 교육 종료일"
                    value={courseDraft.totalEndDate}
                    disabled={courseDraft.totalPeriodFlexible}
                    onChange={(nextValue) =>
                      setCourseDraft((current) => ({
                        ...current,
                        totalEndDate: nextValue,
                      }))
                    }
                    ariaInvalid={Boolean(courseDraftErrors.totalPeriod)}
                  />
                </div>
                {courseDraft.totalPeriodFlexible ? <div className="business-register-dialog__period-summary">총 교육일자는 미정 또는 상시로 설정됩니다.</div> : null}
                {!courseDraft.totalPeriodFlexible && totalPeriodSummary ? <div className="business-register-dialog__period-summary">{totalPeriodSummary}</div> : null}
                {courseDraftErrors.totalPeriod ? <div className="business-register-dialog__error">{courseDraftErrors.totalPeriod}</div> : null}
              </div>

              <label className="business-register-dialog__field business-register-dialog__field--wide">
                <span className="business-register-dialog__label">
                  운영 담당자 <span className="business-register-dialog__required">필수</span>
                </span>
                <MultiDropdownSelect
                  label="운영 담당자"
                  values={courseDraft.managerIds}
                  placeholder="운영 담당자 선택"
                  options={selectedBusinessManagerOptions}
                  getSelectedLabel={(value) => managerLookup.get(value)?.name ?? value}
                  onChange={(nextValues) => setCourseDraft((current) => ({ ...current, managerIds: nextValues }))}
                  ariaInvalid={Boolean(courseDraftErrors.managerIds)}
                />
                {courseDraftErrors.managerIds ? <div className="business-register-dialog__error">{courseDraftErrors.managerIds}</div> : null}
              </label>

              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">참여기업</span>
                <MultiDropdownSelect
                  label="참여기업"
                  values={courseDraft.partnerCompanies}
                  placeholder="기업 선택"
                  options={companyCourseOptions}
                  onChange={(nextValues) => setCourseDraft((current) => ({ ...current, partnerCompanies: nextValues }))}
                />
              </label>

              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">멘토</span>
                <MultiDropdownSelect
                  label="멘토"
                  values={courseDraft.mentorNames}
                  placeholder="멘토 선택"
                  options={mentorCourseOptions}
                  onChange={(nextValues) => setCourseDraft((current) => ({ ...current, mentorNames: nextValues }))}
                />
              </label>

              <label className="business-register-dialog__field">
                <span className="business-register-dialog__label">강사</span>
                <MultiDropdownSelect
                  label="강사"
                  values={courseDraft.instructorNames}
                  placeholder="강사 선택"
                  options={instructorCourseOptions}
                  onChange={(nextValues) => setCourseDraft((current) => ({ ...current, instructorNames: nextValues }))}
                />
              </label>
            </div>

            <div className="business-register-dialog__footer">
              <button type="button" className="business-register-dialog__button business-register-dialog__button--secondary" onClick={closeCourseDialog}>
                취소
              </button>
              <button
                type="button"
                className="business-register-dialog__button business-register-dialog__button--primary"
                onClick={() => void submitCourseDialog()}
                disabled={isCourseSubmitting}
              >
                {isCourseSubmitting ? '저장 중...' : courseDialogMode === 'edit' ? '수정' : '등록'}
              </button>
            </div>
          </div>
        </div>
      ) : null}

      {isMaster && openMenuBusinessId && menuPosition && openMenuBusiness
        ? createPortal(
            <div
              ref={menuPortalRef}
              className="company-card__menu company-card__menu--floating"
              role="menu"
              aria-label={`${openMenuBusiness.name} 메뉴`}
              style={
                {
                  position: 'fixed',
                  left: `${menuPosition.left}px`,
                  top: `${menuPosition.top}px`,
                  width: '192px',
                  maxHeight: `${menuPosition.maxHeight}px`,
                  opacity: 1,
                  transform: 'none',
                  pointerEvents: 'auto',
                } as CSSProperties
              }
            >
              <button
                type="button"
                className="company-card__menu-item"
                role="menuitem"
                onClick={() => {
                  setOpenMenuBusinessId(null);
                  if (openMenuBusiness) {
                    openEditDialog(openMenuBusiness);
                  }
                }}
              >
                사업 정보 편집
              </button>
              <button
                type="button"
                className="company-card__menu-item company-card__menu-item--danger"
                role="menuitem"
                onClick={() => {
                  if (openMenuBusiness) {
                    setDeletingBusinessId(openMenuBusiness.id);
                    setOpenMenuBusinessId(null);
                  }
                }}
              >
                삭제
              </button>
            </div>,
            document.body,
          )
        : null}

      {businessFaqCategoryDialogOpen
        ? createPortal(
            <div className="faq-dialog faq-dialog--category" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && setBusinessFaqCategoryDialogOpen(false)}>
              <div className="faq-dialog__panel" role="dialog" aria-modal="true" aria-label="사업 FAQ 카테고리 추가">
                <div className="faq-dialog__header">
                  <div>
                    <div className="faq-dialog__eyebrow">카테고리 추가</div>
                    <h2 className="faq-dialog__title">{selectedBusiness?.name ?? '사업'} FAQ 카테고리</h2>
                  </div>
                  <button type="button" className="faq-dialog__close" onClick={() => setBusinessFaqCategoryDialogOpen(false)}>
                    ×
                  </button>
                </div>
                <div className="faq-dialog__body">
                  <div className="faq-dialog__category-create-row faq-dialog__category-create-row--input">
                    <label className="faq-dialog__field faq-dialog__field--grow">
                      <span>카테고리명</span>
                      <input
                        value={businessFaqCategoryNameDraft}
                        onChange={(event) => setBusinessFaqCategoryNameDraft(event.target.value)}
                        placeholder="카테고리명을 입력하세요"
                      />
                    </label>
                    <button type="button" className="faq-dialog__inline-button faq-dialog__inline-button--add" onClick={() => void saveBusinessFaqCategory({ keepOpen: true })}>
                      추가
                    </button>
                  </div>
                  {businessFaqCategoryError ? <div className="faq-dialog__error faq-dialog__error--category">{businessFaqCategoryError}</div> : null}
                  <div className="faq-dialog__category-list">
                    {businessFaqCategories.map((category) => (
                      <div
                        key={category.id}
                        className="faq-dialog__category-item"
                        draggable
                        onDragStart={() => setBusinessFaqCategoryDraggingId(category.id)}
                        onDragOver={(event) => event.preventDefault()}
                        onDrop={() => {
                          if (businessFaqCategoryDraggingId) {
                            reorderBusinessFaqCategories(businessFaqCategoryDraggingId, category.id);
                            setBusinessFaqCategoryDraggingId(null);
                          }
                        }}
                        onDragEnd={() => setBusinessFaqCategoryDraggingId(null)}
                      >
                        <div className="faq-dialog__category-item-head">
                          <div className="faq-dialog__category-item-head-copy">
                            <button type="button" className="faq-dialog__category-drag" aria-label="카테고리 순서 이동" draggable onDragStart={() => setBusinessFaqCategoryDraggingId(category.id)}>
                              <img src="/assets/order.svg" alt="" aria-hidden="true" />
                            </button>
                            <strong>
                              {category.sort_order ?? 0}. {category.name}
                            </strong>
                          </div>
                          <button type="button" className="faq-dialog__category-delete" onClick={() => requestDeleteBusinessFaqCategory(category)}>
                            삭제
                          </button>
                        </div>
                        <div className="faq-dialog__category-meta-text">
                          <span>등록일자 {formatDateLabel(category.created_at ?? '') || '-'}</span>
                          <span>등록한 사람 {category.author_name || '-'}</span>
                          <span>업데이트일자 {formatDateLabel(category.updated_at ?? '') || '-'}</span>
                          <span>업데이트한 사람 {category.author_name || '-'}</span>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
                <div className="faq-dialog__actions">
                  <button type="button" className="faq-dialog__secondary" onClick={() => setBusinessFaqCategoryDialogOpen(false)}>
                    취소
                  </button>
                  <button type="button" className="faq-dialog__primary" onClick={() => void saveBusinessFaqCategory()}>
                    저장
                  </button>
                </div>
              </div>
            </div>,
            document.body,
          )
        : null}

      {pendingBusinessFaqCategoryDelete
        ? createPortal(
            <TagDialog
              className="company-tag-dialog--faq-category-delete"
              titleId="business-faq-category-delete-dialog-title"
              eyebrow="카테고리 삭제"
              title="삭제하시겠습니까?"
              description={`"${pendingBusinessFaqCategoryDelete.name}" 카테고리를 삭제합니다.`}
              isRemoval
              showField={false}
              value=""
              confirmLabel="확인"
              onChange={() => undefined}
              onClose={() => setPendingBusinessFaqCategoryDelete(null)}
              onConfirm={() => void confirmDeleteBusinessFaqCategory()}
            />,
            document.body,
          )
        : null}

      {businessFaqDialogState
        ? createPortal(
            <div className="faq-dialog faq-dialog--faq" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && setBusinessFaqDialogState(null)}>
              <div className="faq-dialog__panel faq-dialog__panel--large" role="dialog" aria-modal="true" aria-label="사업 FAQ 추가 및 수정">
                <div className="faq-dialog__header">
                  <div>
                    <div className="faq-dialog__eyebrow">
                      FAQ {businessFaqDialogState.mode === 'edit' ? '수정' : businessFaqDialogState.mode === 'duplicate' ? '복제' : '추가'}
                    </div>
                    <h2 className="faq-dialog__title">{selectedBusiness?.name ?? '사업'} FAQ</h2>
                  </div>
                  <button type="button" className="faq-dialog__close" onClick={() => setBusinessFaqDialogState(null)}>
                    ×
                  </button>
                </div>
                <div className="faq-dialog__body faq-dialog__body--grid">
                  <div className="faq-dialog__left">
                    <label className="faq-dialog__field">
                      <span>카테고리</span>
                      <div className="faq-dialog__category-picker">
                        <select value={businessFaqCategoryDraftId} onChange={(event) => setBusinessFaqCategoryDraftId(event.target.value)}>
                          <option value="">카테고리 선택</option>
                          {businessFaqCategories.map((category) => (
                            <option key={category.id} value={category.id}>
                              {category.sort_order ?? 0}. {category.name}
                            </option>
                          ))}
                        </select>
                        <button type="button" className="faq-dialog__inline-button" onClick={() => void openBusinessFaqCategoryDialog()}>
                          카테고리 추가
                        </button>
                      </div>
                    </label>
                    <label className="faq-dialog__field">
                      <span>질문</span>
                      <input value={businessFaqQuestionDraft} onChange={(event) => setBusinessFaqQuestionDraft(event.target.value)} placeholder="질문을 입력하세요" />
                    </label>
                          <label className="faq-dialog__field">
                            <span>답변</span>
                            <textarea
                              className="faq-dialog__answer-textarea"
                              value={businessFaqAnswerDraft}
                              onChange={(event) => setBusinessFaqAnswerDraft(normalizeFaqAnswerInput(event.target.value))}
                              placeholder="답변을 입력하세요"
                              rows={12}
                            />
                          </label>
                  </div>
                  <div className="faq-dialog__right">
                    <button
                      type="button"
                      className={`business-course-dialog__switch ${!businessFaqIsHiddenDraft ? 'business-course-dialog__switch--active' : ''}`}
                      onClick={() => setBusinessFaqIsHiddenDraft((current) => !current)}
                      aria-pressed={!businessFaqIsHiddenDraft}
                    >
                      <span className="business-course-dialog__switch-copy">
                        <span className="business-course-dialog__switch-title">FAQ 공개</span>
                        <span className="business-course-dialog__switch-state">{businessFaqIsHiddenDraft ? '비공개' : '공개'}</span>
                      </span>
                      <span className="business-course-dialog__switch-track" aria-hidden="true">
                        <span className="business-course-dialog__switch-thumb" />
                      </span>
                    </button>
                    <div className="faq-dialog__helper">질문, 답변, 공개 여부를 설정한 뒤 저장합니다.</div>
                    <div className="faq-dialog__preview">
                      <div className="faq-dialog__preview-title">미리보기</div>
                      <strong>{businessFaqQuestionDraft || '질문이 표시됩니다.'}</strong>
                      <div className="faq-dialog__preview-answer">{businessFaqAnswerDraft || '답변이 표시됩니다.'}</div>
                    </div>
                  </div>
                </div>
                {businessFaqError ? <div className="business-register-dialog__error">{businessFaqError}</div> : null}
                <div className="faq-dialog__actions">
                  <button type="button" className="faq-dialog__secondary" onClick={() => setBusinessFaqDialogState(null)}>
                    취소
                  </button>
                  <button type="button" className="faq-dialog__primary" onClick={() => void saveBusinessFaq()}>
                    저장
                  </button>
                </div>
              </div>
            </div>,
            document.body,
          )
        : null}

      {businessFaqMoreMenuId && businessFaqMoreMenuPosition
        ? createPortal(
            <div
              className="faq-page__more-menu faq-page__more-menu--portal"
              role="menu"
              aria-label="사업 FAQ 더보기 메뉴"
              style={
                {
                  position: 'fixed',
                  left: `${businessFaqMoreMenuPosition.left}px`,
                  top: `${businessFaqMoreMenuPosition.top}px`,
                  width: '168px',
                  maxHeight: `${businessFaqMoreMenuPosition.maxHeight}px`,
                  opacity: 1,
                  transform: 'none',
                  pointerEvents: 'auto',
                } as CSSProperties
              }
              onMouseDown={(event) => event.stopPropagation()}
              onClick={(event) => event.stopPropagation()}
            >
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  const targetId = businessFaqMoreMenuId;
                  setBusinessFaqMoreMenuId(null);
                  setBusinessFaqMoreMenuPosition(null);
                  if (targetId) {
                    openBusinessFaqDialog('edit', targetId);
                  }
                }}
              >
                정보 편집
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  const targetId = businessFaqMoreMenuId;
                  setBusinessFaqMoreMenuId(null);
                  setBusinessFaqMoreMenuPosition(null);
                  if (targetId) {
                    void handleDuplicateBusinessFaq(targetId);
                  }
                }}
              >
                복제
              </button>
              <button
                type="button"
                className="faq-page__more-menu--danger"
                role="menuitem"
                onClick={() => {
                  const targetId = businessFaqMoreMenuId;
                  setBusinessFaqMoreMenuId(null);
                  setBusinessFaqMoreMenuPosition(null);
                  if (targetId) {
                    void handleDeleteBusinessFaq(targetId);
                  }
                }}
              >
                삭제
              </button>
            </div>,
            document.body,
          )
        : null}

      {saveModalMounted ? (
        <div className={`copy-toast save-modal ${saveModalVisible ? 'copy-toast--visible' : 'copy-toast--hidden'}`} role="status" aria-live="polite">
          {saveModalMessage}
        </div>
      ) : null}
    </section>
  );
}

function loadStoredCourses() {
  if (typeof window === 'undefined') return {};

  try {
    const raw = window.sessionStorage.getItem(BUSINESS_COURSE_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, BusinessCardCourse[]>;
    if (!parsed || typeof parsed !== 'object') return {};

    return Object.fromEntries(
      Object.entries(parsed).map(([businessId, items]) => [
        businessId,
        Array.isArray(items)
          ? items.map((item) => normalizeStoredCourseRecord(item, businessId)).filter((item): item is BusinessCardCourse => Boolean(item))
          : [],
      ]),
    );
  } catch {
    return {};
  }
}

const MOCK_BUSINESS_COURSES_BY_ID: Record<string, BusinessCardCourse[]> = {
  'mock-business-1': [
    {
      id: 'mock-course-1-1',
      businessId: 'mock-business-1',
      businessName: '청년 취업역량 강화 과정',
      name: '이력서 집중 클리닉',
      slug: 'resume-clinic',
      detailLink: '',
      thumbnail: '',
      targetGroups: ['청년(구직자)'],
      jobFields: ['기획', '교육'],
      studentCount: 20,
    goalCount: 30,
    goalMultiplier: 1.5,
    cumulativeStudentCount: 128,
      currentRecruitCount: 20,
      todayRecruitIncrease: 5,
      googleDriveLink: '',
      feeMode: 'free',
      baseFee: null,
      discountRate: null,
      finalFee: 0,
      homepagePublic: 'public',
      registrationStartDate: '2026-06-20',
      registrationEndDate: '2026-07-10',
      preregistrationEnabled: false,
      preregistrationStartDate: '',
      preregistrationEndDate: '',
      totalStartDate: '2026-07-15',
      totalEndDate: '2026-08-20',
      totalPeriodFlexible: false,
      registrationLink: '',
      preregistrationLink: '',
      managerIds: ['mock-manager-1', 'mock-manager-2'],
      partnerCompanies: ['에이브릿지', '넥스트워크'],
      mentorNames: ['김민서'],
      instructorNames: ['이도윤'],
      createdAt: '2026-06-28T03:10:00Z',
      updatedAt: '2026-06-30T08:20:00Z',
      recruitmentHistory: [],
      targetGroup: '청년(구직자)',
      period: '7~8월',
      status: '모집중',
    },
    {
      id: 'mock-course-1-2',
      businessId: 'mock-business-1',
      businessName: '청년 취업역량 강화 과정',
      name: '모의면접 실전 훈련',
      slug: 'mock-interview-training',
      detailLink: '',
      thumbnail: '',
      targetGroups: ['청년(구직자)'],
      jobFields: ['운영', '행정'],
      studentCount: 18,
    goalCount: 24,
    goalMultiplier: 1.3,
    cumulativeStudentCount: 96,
      currentRecruitCount: 14,
      todayRecruitIncrease: 0,
      googleDriveLink: '',
      feeMode: 'free',
      baseFee: null,
      discountRate: null,
      finalFee: 0,
      homepagePublic: 'public',
      registrationStartDate: '2026-07-01',
      registrationEndDate: '2026-07-25',
      preregistrationEnabled: false,
      preregistrationStartDate: '',
      preregistrationEndDate: '',
      totalStartDate: '2026-08-01',
      totalEndDate: '2026-09-05',
      totalPeriodFlexible: false,
      registrationLink: '',
      preregistrationLink: '',
      managerIds: ['mock-manager-1', 'mock-manager-2'],
      partnerCompanies: ['브리지컴퍼니'],
      mentorNames: ['박지현'],
      instructorNames: ['정우진'],
      createdAt: '2026-06-29T03:10:00Z',
      updatedAt: '2026-06-30T08:20:00Z',
      recruitmentHistory: [],
      targetGroup: '청년(구직자)',
      period: '8~9월',
      status: '진행중',
    },
  ],
  'mock-business-2': [
    {
      id: 'mock-course-2-1',
      businessId: 'mock-business-2',
      businessName: '재직자 AI 실무전환 과정',
      name: 'AI 업무 자동화 기초',
      slug: 'ai-work-automation-basic',
      detailLink: '',
      thumbnail: '',
      targetGroups: ['재직자'],
      jobFields: ['AI', '데이터'],
      studentCount: 24,
    goalCount: 36,
    goalMultiplier: 1.5,
    cumulativeStudentCount: 214,
      currentRecruitCount: 24,
      todayRecruitIncrease: 3,
      googleDriveLink: '',
      feeMode: 'paid',
      baseFee: 480000,
      discountRate: 25,
      finalFee: 360000,
      homepagePublic: 'private',
      registrationStartDate: '2026-06-05',
      registrationEndDate: '2026-06-25',
      preregistrationEnabled: true,
      preregistrationStartDate: '2026-05-20',
      preregistrationEndDate: '2026-05-31',
      totalStartDate: '2026-06-10',
      totalEndDate: '2026-07-15',
      totalPeriodFlexible: false,
      registrationLink: '',
      preregistrationLink: '',
      managerIds: ['mock-manager-3'],
      partnerCompanies: ['테크벨리'],
      mentorNames: ['김서진'],
      instructorNames: ['오세훈'],
      createdAt: '2026-05-15T04:10:00Z',
      updatedAt: '2026-06-20T07:30:00Z',
      recruitmentHistory: [],
      targetGroup: '재직자',
      period: '6~7월',
      status: '진행중',
    },
    {
      id: 'mock-course-2-2',
      businessId: 'mock-business-2',
      businessName: '재직자 AI 실무전환 과정',
      name: '프롬프트 설계 실무',
      slug: 'prompt-design-practice',
      detailLink: '',
      thumbnail: '',
      targetGroups: ['재직자'],
      jobFields: ['AI', '기획'],
      studentCount: 20,
    goalCount: 30,
    goalMultiplier: 1.5,
    cumulativeStudentCount: 187,
      currentRecruitCount: 20,
      todayRecruitIncrease: 1,
      googleDriveLink: '',
      feeMode: 'paid',
      baseFee: 520000,
      discountRate: 20,
      finalFee: 416000,
      homepagePublic: 'public',
      registrationStartDate: '2026-06-20',
      registrationEndDate: '2026-07-10',
      preregistrationEnabled: false,
      preregistrationStartDate: '',
      preregistrationEndDate: '',
      totalStartDate: '2026-07-20',
      totalEndDate: '2026-08-25',
      totalPeriodFlexible: false,
      registrationLink: '',
      preregistrationLink: '',
      managerIds: ['mock-manager-3'],
      partnerCompanies: ['업그레이드랩'],
      mentorNames: ['이현정'],
      instructorNames: ['최유나'],
      createdAt: '2026-05-18T04:10:00Z',
      updatedAt: '2026-06-20T07:30:00Z',
      recruitmentHistory: [],
      targetGroup: '재직자',
      period: '7~8월',
      status: '모집중',
    },
  ],
  'mock-business-3': [
    {
      id: 'mock-course-3-1',
      businessId: 'mock-business-3',
      businessName: '소상공인 브랜딩 지원 사업',
      name: '브랜드 진단 컨설팅',
      slug: 'brand-diagnosis-consulting',
      detailLink: '',
      thumbnail: '',
      targetGroups: ['소상공인', '기타'],
      jobFields: ['브랜딩', '운영'],
      studentCount: 15,
    goalCount: 20,
    goalMultiplier: 1.3,
    cumulativeStudentCount: 74,
      currentRecruitCount: 11,
      todayRecruitIncrease: 0,
      googleDriveLink: '',
      feeMode: 'free',
      baseFee: null,
      discountRate: null,
      finalFee: 0,
      homepagePublic: 'public',
      registrationStartDate: '2026-03-20',
      registrationEndDate: '2026-04-10',
      preregistrationEnabled: false,
      preregistrationStartDate: '',
      preregistrationEndDate: '',
      totalStartDate: '2026-04-01',
      totalEndDate: '2026-05-05',
      totalPeriodFlexible: false,
      registrationLink: '',
      preregistrationLink: '',
      managerIds: ['mock-manager-4'],
      partnerCompanies: ['로컬플랜'],
      mentorNames: ['강민지'],
      instructorNames: ['한태우'],
      createdAt: '2026-04-09T01:45:00Z',
      updatedAt: '2026-05-18T09:05:00Z',
      recruitmentHistory: [],
      targetGroup: '소상공인',
      period: '4~5월',
      status: '진행중',
    },
    {
      id: 'mock-course-3-2',
      businessId: 'mock-business-3',
      businessName: '소상공인 브랜딩 지원 사업',
      name: 'SNS 홍보 콘텐츠 제작',
      slug: 'sns-promo-content',
      detailLink: '',
      thumbnail: '',
      targetGroups: ['소상공인'],
      jobFields: ['마케팅', '디자인'],
      studentCount: 18,
    goalCount: 24,
    goalMultiplier: 1.3,
    cumulativeStudentCount: 88,
      currentRecruitCount: 18,
      todayRecruitIncrease: 2,
      googleDriveLink: '',
      feeMode: 'free',
      baseFee: null,
      discountRate: null,
      finalFee: 0,
      homepagePublic: 'public',
      registrationStartDate: '2026-04-20',
      registrationEndDate: '2026-05-10',
      preregistrationEnabled: false,
      preregistrationStartDate: '',
      preregistrationEndDate: '',
      totalStartDate: '2026-05-15',
      totalEndDate: '2026-06-18',
      totalPeriodFlexible: false,
      registrationLink: '',
      preregistrationLink: '',
      managerIds: ['mock-manager-4'],
      partnerCompanies: ['로컬플랜', '브랜드허브'],
      mentorNames: ['최유진'],
      instructorNames: ['이상민'],
      createdAt: '2026-04-10T01:45:00Z',
      updatedAt: '2026-05-18T09:05:00Z',
      recruitmentHistory: [],
      targetGroup: '소상공인',
      period: '5~6월',
      status: '모집중',
    },
  ],
};

const MOCK_COURSE_BANNERS: CourseBannerRow[] = [
  {
    id: 'mock-banner-1',
    title: '이력서 클리닉 배너',
    type: 'main_top',
    image_url: '/assets/share.svg',
    mobile_image_url: '/assets/share.svg',
    display_start_at: '2026-06-20 09:00',
    display_end_at: '2026-07-10 23:59',
    is_hidden: false,
    is_always_visible: false,
    author_name: '오민진',
    author_team: '교육마케팅팀',
    updated_at: '2026-07-01T03:00:00Z',
    linked_program_id: 'mock-course-1-1',
    brand: 'SNIPERFACTORY',
  },
  {
    id: 'mock-banner-2',
    title: 'AI 업무 자동화 배너',
    type: 'main_inline',
    image_url: '/assets/share.svg',
    mobile_image_url: '/assets/share.svg',
    display_start_at: '2026-06-05 09:00',
    display_end_at: '2026-06-25 23:59',
    is_hidden: false,
    is_always_visible: false,
    author_name: '오민진',
    author_team: '교육마케팅팀',
    updated_at: '2026-06-20T03:00:00Z',
    linked_program_id: 'mock-course-2-1',
    brand: 'SNIPERFACTORY',
  },
  {
    id: 'mock-banner-3',
    title: '브랜드 진단 컨설팅 배너',
    type: 'login',
    image_url: '/assets/share.svg',
    mobile_image_url: '/assets/share.svg',
    display_start_at: '2026-03-20 09:00',
    display_end_at: '2026-04-10 23:59',
    is_hidden: false,
    is_always_visible: false,
    author_name: '오민진',
    author_team: '교육마케팅팀',
    updated_at: '2026-05-18T03:00:00Z',
    linked_program_id: 'mock-course-3-1',
    brand: 'INSIDEOUT',
  },
];

function getMockBusinessCourses(businessId: string) {
  return MOCK_BUSINESS_COURSES_BY_ID[businessId] ? [...MOCK_BUSINESS_COURSES_BY_ID[businessId]] : [];
}

function stripCourseFaqHtml(value: string) {
  return value
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function normalizeFaqAnswerInput(value: string) {
  return value
    .replace(/\r\n/g, '\n')
    .split('\n')
    .map((line) => line.replace(/^\s*-\s+/, '• '))
    .join('\n');
}

function getCourseFaqSnippet(answer: string) {
  const text = stripCourseFaqHtml(answer);
  return text.length > 72 ? `${text.slice(0, 72)}...` : text || '-';
}

function normalizeCourseFaqItems(items: unknown, fallbackAuthorName?: string | null, fallbackAuthorTeam?: string | null): CourseFaqItemRecord[] {
  if (!Array.isArray(items)) return [];
  return items.map((item, index) => {
    const row = item as Record<string, unknown>;
    return {
      id: String(row.id ?? `course-faq-${Date.now()}-${index}`),
      order: Number(row.order ?? index + 1),
      question: String(row.question ?? ''),
      answer: String(row.answer ?? ''),
      category_id: String(row.category_id ?? ''),
      is_hidden: Boolean(row.is_hidden ?? false),
      updated_at: String(row.updated_at ?? new Date().toISOString()),
      author_name: String(row.author_name ?? fallbackAuthorName ?? ''),
      author_team: String(row.author_team ?? fallbackAuthorTeam ?? ''),
    };
  });
}

function normalizeFaqItemsByCategory(items: CourseFaqItemRecord[], categories: CourseFaqCategoryRecord[]) {
  const categoryOrderById = new Map(
    [...categories]
      .sort((left, right) => (left.sort_order ?? Number.MAX_SAFE_INTEGER) - (right.sort_order ?? Number.MAX_SAFE_INTEGER) || left.name.localeCompare(right.name, 'ko-KR'))
      .map((category, index) => [category.id, index]),
  );
  const groupedItems = new Map<string, CourseFaqItemRecord[]>();
  const categorySequence: string[] = [];

  items.forEach((item) => {
    const key = item.category_id || '__uncategorized__';
    if (!groupedItems.has(key)) {
      groupedItems.set(key, []);
      categorySequence.push(key);
    }
    groupedItems.get(key)?.push(item);
  });

  const orderedCategoryIds = [
    ...categories
      .slice()
      .sort((left, right) => (left.sort_order ?? Number.MAX_SAFE_INTEGER) - (right.sort_order ?? Number.MAX_SAFE_INTEGER) || left.name.localeCompare(right.name, 'ko-KR'))
      .map((category) => category.id),
    ...categorySequence.filter((categoryId) => !categoryOrderById.has(categoryId)),
  ];

  return orderedCategoryIds.flatMap((categoryId) => {
    const rows = groupedItems.get(categoryId);
    if (!rows?.length) return [];

    return rows
      .slice()
      .sort((left, right) => {
        const orderDiff = (left.order ?? 0) - (right.order ?? 0);
        if (orderDiff !== 0) return orderDiff;

        const updatedAtDiff = new Date(left.updated_at ?? 0).getTime() - new Date(right.updated_at ?? 0).getTime();
        if (updatedAtDiff !== 0) return updatedAtDiff;

        return left.question.localeCompare(right.question, 'ko-KR');
      })
      .map((row, index) => ({
        ...row,
        order: index + 1,
      }));
  });
}

function normalizeStoredCourseRecord(value: unknown, businessId: string): BusinessCardCourse | null {
  if (!value || typeof value !== 'object') return null;

  const record = value as Record<string, unknown>;
  const name = typeof record.name === 'string' ? record.name.trim() : '';
  if (!name) return null;

  const targetGroups = normalizeStringArray(record.targetGroups ?? record.targetGroup ? [record.targetGroup] : []);
  const jobFields = normalizeStringArray(record.jobFields);
  const recruitmentHistory = parseRecruitmentHistory(record.recruitmentHistory);
  const stages = normalizeCourseStages(record.stages);

  return {
    id: typeof record.id === 'string' && record.id.trim() ? record.id : `business-course-${Date.now()}`,
    businessId,
    businessName: typeof record.businessName === 'string' ? record.businessName : '',
    name,
    slug: typeof record.slug === 'string' ? record.slug : createProgramSlug(name),
    detailLink: typeof record.detailLink === 'string' ? record.detailLink : '',
    thumbnail: typeof record.thumbnail === 'string' ? record.thumbnail : '',
    targetGroups,
    jobFields,
    studentCount: parseIntegerOrNull(record.studentCount),
    goalCount: parseIntegerOrNull(record.goalCount),
    goalMultiplier: parseDecimalOrNull(record.goalMultiplier),
    cumulativeStudentCount: parseIntegerOrNull(record.cumulativeStudentCount),
    currentRecruitCount:
      recruitmentHistory[0]?.resultingCount ?? parseIntegerOrNull(record.current_recruit_count) ?? parseIntegerOrNull(record.studentCount) ?? 0,
    todayRecruitIncrease: recruitmentHistory[0]?.addCount ?? parseIntegerOrNull(record.todayRecruitIncrease) ?? 0,
    googleDriveLink: typeof record.googleDriveLink === 'string' ? record.googleDriveLink : '',
    feeMode: record.feeMode === 'paid' ? 'paid' : 'free',
    baseFee: parseIntegerOrNull(record.baseFee),
    discountRate: parseDecimalOrNull(record.discountRate),
    finalFee: parseIntegerOrNull(record.finalFee),
    homepagePublic: record.homepagePublic === 'private' ? 'private' : 'public',
    registrationStartDate: typeof record.registrationStartDate === 'string' ? record.registrationStartDate : '',
    registrationEndDate: typeof record.registrationEndDate === 'string' ? record.registrationEndDate : '',
    preregistrationEnabled: Boolean(record.preregistrationEnabled),
    preregistrationStartDate: typeof record.preregistrationStartDate === 'string' ? record.preregistrationStartDate : '',
    preregistrationEndDate: typeof record.preregistrationEndDate === 'string' ? record.preregistrationEndDate : '',
    totalStartDate: typeof record.totalStartDate === 'string' ? record.totalStartDate : '',
    totalEndDate: typeof record.totalEndDate === 'string' ? record.totalEndDate : '',
    totalPeriodFlexible: Boolean(record.totalPeriodFlexible) || (!record.totalStartDate && !record.totalEndDate),
    registrationLink: typeof record.registrationLink === 'string' ? record.registrationLink : '',
    preregistrationLink: typeof record.preregistrationLink === 'string' ? record.preregistrationLink : '',
    managerIds: normalizeStringArray(record.managerIds),
    partnerCompanies: normalizeStringArray(record.partnerCompanies),
    mentorNames: normalizeStringArray(record.mentorNames),
    instructorNames: normalizeStringArray(record.instructorNames),
    stages,
    recruitmentHistory,
    createdAt: typeof record.createdAt === 'string' ? record.createdAt : new Date().toISOString(),
    updatedAt: typeof record.updatedAt === 'string' ? record.updatedAt : new Date().toISOString(),
    recruitmentUpdatedAt: typeof record.recruitmentUpdatedAt === 'string' ? record.recruitmentUpdatedAt : typeof record.updatedAt === 'string' ? record.updatedAt : new Date().toISOString(),
    recruitmentUpdatedBy: typeof record.recruitmentUpdatedBy === 'string' ? record.recruitmentUpdatedBy : '운영자',
    targetGroup: typeof record.targetGroup === 'string' ? record.targetGroup : targetGroups[0] ?? '',
    period:
      typeof record.period === 'string'
        ? record.period
        : Boolean(record.totalPeriodFlexible) || (!record.totalStartDate && !record.totalEndDate)
          ? '미정/상시'
          : formatCoursePeriod(typeof record.totalStartDate === 'string' ? record.totalStartDate : '', typeof record.totalEndDate === 'string' ? record.totalEndDate : ''),
    status:
      typeof record.status === 'string'
        ? record.status
        : getCourseStatusLabel(
            typeof record.registrationStartDate === 'string' ? record.registrationStartDate : '',
            typeof record.registrationEndDate === 'string' ? record.registrationEndDate : '',
          ),
  };
}

function parseIntegerOrNull(value: unknown) {
  if (typeof value === 'number' && Number.isFinite(value)) return Math.trunc(value);
  if (typeof value === 'string') {
    const digits = value.replace(/[^\d]/g, '');
    if (!digits) return null;
    const parsed = Number(digits);
    return Number.isFinite(parsed) ? Math.trunc(parsed) : null;
  }
  return null;
}

function parseDecimalOrNull(value: unknown) {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  if (typeof value === 'string') {
    const normalized = value.replace(/[^\d.]/g, '');
    if (!normalized) return null;
    const parsed = Number(normalized);
    return Number.isFinite(parsed) ? parsed : null;
  }
  return null;
}

function formatCoursePeriod(startDate: string, endDate: string) {
  if (!startDate && !endDate) return '';
  if (!startDate) return `~ ${formatDateLabel(endDate)}`;
  if (!endDate) return `${formatDateLabel(startDate)} ~`;
  return `${formatDateLabel(startDate)} ~ ${formatDateLabel(endDate)}`;
}

function getCourseStatusLabel(startDate: string, endDate: string) {
  const start = parseDateValue(startDate);
  const end = parseDateValue(endDate);
  if (!start || !end) return '모집예정';

  const today = new Date();
  if (today.getTime() < start.getTime()) return '모집예정';
  if (today.getTime() > end.getTime()) return '종료';
  return '모집중';
}

function collectUnique(values: string[]) {
  return Array.from(new Set(values.map((value) => value.trim()).filter(Boolean))).sort((left, right) => left.localeCompare(right, 'ko'));
}

function normalizeBusinessName(value: string) {
  return value.trim().toLowerCase();
}

function collectUniqueOptions(options: BusinessOptionRecord[], type: string) {
  return collectUnique(options.filter((option) => option.type === type).map((option) => option.label));
}

function normalizeStringArray(value: unknown): string[] {
  if (!Array.isArray(value)) return [];
  return value.filter((item): item is string => typeof item === 'string' && item.trim().length > 0);
}

function normalizeBudget(value: BusinessRecord['budget']) {
  if (typeof value === 'number') return value;
  if (typeof value === 'string') {
    const digits = Number(value.replace(/[^\d]/g, ''));
    return Number.isFinite(digits) ? digits : null;
  }
  return null;
}

function matchesBusinessYear(business: Pick<BusinessCardRow, 'startDate' | 'endDate' | 'createdAt'>, year: number) {
  if (business.startDate && business.endDate) {
    const startYear = new Date(business.startDate).getFullYear();
    const endYear = new Date(business.endDate).getFullYear();
    return year >= startYear && year <= endYear;
  }

  if (business.startDate) {
    return new Date(business.startDate).getFullYear() === year;
  }

  if (business.createdAt) {
    return new Date(business.createdAt).getFullYear() === year;
  }

  return false;
}

function formatCurrency(value: string) {
  const digits = value.replace(/[^\d]/g, '');
  if (!digits) return '';
  return Number(digits).toLocaleString('ko-KR');
}

function formatBudgetUnitLabel(value: string) {
  const digits = Number(value.replace(/[^\d]/g, ''));
  if (!digits) return '';

  if (digits < 10_000) {
    return `${digits.toLocaleString('ko-KR')}원`;
  }

  const eok = Math.floor(digits / 100_000_000);
  const remainingAfterEok = digits % 100_000_000;
  const man = Math.floor(remainingAfterEok / 10_000);
  const remainingWon = remainingAfterEok % 10_000;
  const parts = [
    eok ? `${eok.toLocaleString('ko-KR')}억` : '',
    man ? `${man.toLocaleString('ko-KR')}만원` : '',
    remainingWon ? `${remainingWon.toLocaleString('ko-KR')}원` : '',
  ].filter(Boolean);

  return parts.join(' ');
}

function formatPeriod(startDate: string | null, endDate: string | null) {
  if (!startDate && !endDate) return '미지정';
  if (!startDate) return `~ ${formatDateLabel(endDate)}`;
  if (!endDate) return `${formatDateLabel(startDate)} ~`;
  return `${formatDateLabel(startDate)} ~ ${formatDateLabel(endDate)}`;
}

function formatDurationSummary(startDate: string, endDate: string) {
  const start = parseDateValue(startDate);
  const end = parseDateValue(endDate);

  if (!start || !end) return null;
  if (start.getTime() > end.getTime()) return null;

  const normalizedStart = new Date(start.getFullYear(), start.getMonth(), start.getDate());
  const normalizedEnd = new Date(end.getFullYear(), end.getMonth(), end.getDate());

  let years = normalizedEnd.getFullYear() - normalizedStart.getFullYear();
  let months = normalizedEnd.getMonth() - normalizedStart.getMonth();
  let days = normalizedEnd.getDate() - normalizedStart.getDate();

  if (days < 0) {
    months -= 1;
    const previousMonthDays = new Date(normalizedEnd.getFullYear(), normalizedEnd.getMonth(), 0).getDate();
    days += previousMonthDays;
  }

  if (months < 0) {
    years -= 1;
    months += 12;
  }

  const parts: string[] = [];
  if (years > 0) parts.push(`${years}년`);
  if (months > 0) parts.push(`${months}개월`);
  if (days > 0) parts.push(`${days}일`);

  return parts.length ? parts.join(' ') : '0일';
}

function formatDateLabel(value: string | null) {
  if (!value) return '';
  const [datePart, timePart] = value.split('T');
  const formattedDate = (datePart ?? value).replace(/-/g, '.');
  return timePart ? `${formattedDate} ${timePart.slice(0, 5)}` : formattedDate;
}

function createProgramSlug(title: string) {
  return title
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9가-힣\s-]/g, '')
    .replace(/\s+/g, '-')
    .replace(/-+/g, '-');
}

function toTimestampString(value: string) {
  if (!value) return null;
  if (value.includes('T')) {
    const parsed = new Date(value);
    return Number.isNaN(parsed.getTime()) ? null : parsed.toISOString();
  }
  return `${value}T00:00:00.000Z`;
}

function toDateString(value: string) {
  if (!value) return null;
  return value.slice(0, 10);
}

function formatBudgetLabel(value: number | null) {
  if (!value) return '미지정';
  return `${value.toLocaleString('ko-KR')}원`;
}

function parseBusinessMemos(value: unknown, brand: string | null): BusinessMemoRecord[] {
  if (!Array.isArray(value)) return [];

  return value
    .map((item) => {
      if (!item || typeof item !== 'object') return null;

      const record = item as Record<string, unknown>;
      const content = typeof record.content === 'string' ? record.content.trim() : '';
      if (!content) return null;

      return {
        id: typeof record.id === 'string' && record.id.trim() ? record.id : `business-memo-${Date.now()}`,
        brand: typeof record.brand === 'string' ? record.brand : brand,
        content,
        authorId: typeof record.authorId === 'string' ? record.authorId : '',
        authorOrg: typeof record.authorOrg === 'string' ? record.authorOrg : '',
        createdAt: typeof record.createdAt === 'string' ? record.createdAt : new Date().toISOString(),
        authorName: typeof record.authorName === 'string' ? record.authorName : '운영자',
      } satisfies BusinessMemoRecord;
    })
    .filter((item): item is BusinessMemoRecord => Boolean(item))
    .sort((left, right) => new Date(right.createdAt).getTime() - new Date(left.createdAt).getTime());
}

function createBusinessMemoRecord(nextMemo: string, currentUser: BusinessManagementPageProps['currentUser']): BusinessMemoRecord {
  return {
    id:
      typeof crypto !== 'undefined' && 'randomUUID' in crypto
        ? crypto.randomUUID()
        : `business-memo-${Date.now()}`,
    brand: currentUser?.brand ?? null,
    content: nextMemo,
    authorId: currentUser?.id ?? '',
    authorOrg: currentUser?.organization ?? '',
    createdAt: new Date().toISOString(),
    authorName: currentUser?.name ?? '운영자',
  };
}

function formatMemoDateLabel(value: string) {
  if (!value) return '';
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return value;

  const year = String(date.getFullYear()).slice(-2);
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}.${month}.${day}`;
}

function buildBusinessSearchText(business: BusinessCardRow) {
  return [
    business.name,
    business.overview,
    business.ministries.join(' '),
    business.agencies.join(' '),
    business.targetGroups.join(' '),
    business.teamLabel,
    business.managerLabel,
    business.courses
      .map((course) => [course.name, course.targetGroup, course.status, course.period].filter(Boolean).join(' '))
      .join(' '),
  ]
    .join(' ')
    .toLowerCase();
}

function MultiDropdownSelect({
  label,
  values,
  placeholder,
  options,
  onChange,
  ariaInvalid = false,
  getSelectedLabel,
}: {
  label: string;
  values: string[];
  placeholder: string;
  options: Array<{ label: string; value: string }>;
  onChange: (nextValues: string[]) => void;
  ariaInvalid?: boolean;
  getSelectedLabel?: (value: string) => string;
}) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const [isOpen, setIsOpen] = useState(false);
  const [query, setQuery] = useState('');
  const [menuPosition, setMenuPosition] = useState<{ left: number; top: number; width: number; maxHeight: number } | null>(null);

  useEffect(() => {
    if (!isOpen) return;

    const handlePointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      if (rootRef.current?.contains(target) || menuRef.current?.contains(target)) return;
      setIsOpen(false);
    };

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        setIsOpen(false);
      }
    };

    document.addEventListener('pointerdown', handlePointerDown);
    window.addEventListener('keydown', handleKeyDown);

    return () => {
      document.removeEventListener('pointerdown', handlePointerDown);
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [isOpen]);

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
      const menuWidth = Math.min(Math.max(rootRect.width, 220), 420, window.innerWidth - 32);
      const menuHeight = Math.min(Math.max(menuRect.height || 0, 0), 360);

      let left = rootRect.left;
      left = Math.min(left, window.innerWidth - menuWidth - 16);
      left = Math.max(left, 16);

      let top = rootRect.bottom + 6;
      const preferredBottom = top + menuHeight;
      if (preferredBottom > window.innerHeight - 16) {
        const aboveTop = rootRect.top - 6 - menuHeight;
        top = aboveTop >= 16 ? aboveTop : Math.max(16, window.innerHeight - menuHeight - 16);
      }

      const maxHeight = Math.max(120, window.innerHeight - top - 16);
      setMenuPosition({ left, top, width: menuWidth, maxHeight });
    };

    updatePosition();
    window.addEventListener('resize', updatePosition);
    window.addEventListener('scroll', updatePosition, true);

    return () => {
      window.removeEventListener('resize', updatePosition);
      window.removeEventListener('scroll', updatePosition, true);
    };
  }, [isOpen, options.length, values, query]);

  const filteredOptions = options.filter((option) => !query.trim() || option.label.toLowerCase().includes(query.trim().toLowerCase()));
  const getLabel = (value: string) => getSelectedLabel?.(value) ?? value;
  const displayLabel = values.length ? `${getLabel(values[0])}${values.length > 1 ? ` 외 ${values.length - 1}` : ''}` : placeholder;

  const toggleValue = (value: string) => {
    onChange(values.includes(value) ? values.filter((item) => item !== value) : [...values, value]);
  };

  const menu = isOpen
    ? createPortal(
        <div
          ref={menuRef}
          className="filter-dropdown__menu filter-dropdown__menu--insured dropdown-select__menu dropdown-select__menu--floating company-register-dialog__picker-menu"
          role="menu"
          aria-label={`${label} 메뉴`}
          style={
            menuPosition
              ? {
                  position: 'fixed',
                  left: `${menuPosition.left}px`,
                  top: `${menuPosition.top}px`,
                  width: `${menuPosition.width}px`,
                  maxHeight: `${menuPosition.maxHeight}px`,
                  opacity: 1,
                  transform: 'none',
                  pointerEvents: 'auto',
                  zIndex: 'var(--z-overlay-top)',
                }
              : {
                  position: 'fixed',
                  left: '-9999px',
                  top: '-9999px',
                  opacity: 0,
                  pointerEvents: 'none',
                  zIndex: 0,
                }
          }
        >
          <label className="company-register-dialog__picker-search">
            <img src="/assets/search.svg" alt="" aria-hidden="true" className="search-icon" />
            <input value={query} onChange={(event) => setQuery(event.target.value)} placeholder={`${label} 검색`} />
          </label>
          <div className="company-register-dialog__picker-list">
            {filteredOptions.length ? (
              filteredOptions.map((option) => {
                const isSelected = values.includes(option.value);
                return (
                  <button
                    key={option.value}
                    type="button"
                    className={`company-register-dialog__picker-option ${isSelected ? 'is-selected' : ''}`}
                    role="menuitemcheckbox"
                    aria-checked={isSelected}
                    onClick={() => toggleValue(option.value)}
                  >
                    <span className="company-register-dialog__picker-checkbox" aria-hidden="true" />
                    <span>{option.label}</span>
                  </button>
                );
              })
            ) : (
              <div className="company-register-dialog__picker-empty">검색 결과가 없습니다.</div>
            )}
          </div>
        </div>,
        document.body,
      )
    : null;

  return (
    <div ref={rootRef} className={`filter-dropdown company-register-dialog__picker ${isOpen ? 'filter-dropdown--open is-open' : ''}`}>
      <button
        type="button"
        className="company-register-dialog__picker-trigger"
        aria-haspopup="menu"
        aria-expanded={isOpen}
        aria-invalid={ariaInvalid}
        onClick={() => setIsOpen((current) => !current)}
      >
        <span>{displayLabel}</span>
        <img src={isOpen ? '/assets/arrow-up.svg' : '/assets/arrow-down.svg'} alt="" aria-hidden="true" className="toggle-arrow-icon toggle-arrow-icon--asset" />
      </button>
      {menu}
      {values.length ? (
        <div className="company-register-dialog__selected-list">
          {values.map((item) => (
            <button key={item} type="button" className="company-register-dialog__selected-chip" onClick={() => toggleValue(item)}>
              {getLabel(item)}
              <span aria-hidden="true">×</span>
            </button>
          ))}
        </div>
      ) : null}
    </div>
  );
}

function DateField({
  label,
  value,
  onChange,
  ariaInvalid = false,
  disabled = false,
  maxDate = '',
}: {
  label: string;
  value: string;
  onChange: (nextValue: string) => void;
  ariaInvalid?: boolean;
  disabled?: boolean;
  maxDate?: string;
}) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const panelRef = useRef<HTMLDivElement | null>(null);
  const [isOpen, setIsOpen] = useState(false);
  const [viewDate, setViewDate] = useState(() => parseDateValue(value) ?? new Date());

  useEffect(() => {
    if (!value) return;
    const parsed = parseDateValue(value);
    if (parsed) {
      setViewDate(parsed);
    }
  }, [value]);

  useEffect(() => {
    if (!isOpen) return;

    const handlePointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      if (rootRef.current?.contains(target) || panelRef.current?.contains(target)) return;
      setIsOpen(false);
    };

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        setIsOpen(false);
      }
    };

    document.addEventListener('pointerdown', handlePointerDown);
    window.addEventListener('keydown', handleKeyDown);

    return () => {
      document.removeEventListener('pointerdown', handlePointerDown);
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [isOpen]);

  const calendarDays = useMemo(() => buildCalendarDays(viewDate), [viewDate]);
  const selectedDate = parseDateValue(value);
  const maxSelectableDate = maxDate ? parseDateValue(maxDate) : null;

  const panel = isOpen
    ? createPortal(
        <div
          ref={panelRef}
          className="business-date-picker"
          role="dialog"
          aria-modal="false"
          aria-label={`${label} 달력`}
          style={getDatePickerStyle(rootRef.current)}
        >
          <div className="business-date-picker__header">
            <button
              type="button"
              className="business-date-picker__nav"
              aria-label="이전 달"
              onClick={() => setViewDate((current) => new Date(current.getFullYear(), current.getMonth() - 1, 1))}
            >
              <img src="/assets/arrow-left.svg" alt="" aria-hidden="true" className="business-date-picker__nav-icon" />
            </button>
            <strong className="business-date-picker__title">{formatMonthTitle(viewDate)}</strong>
            <button
              type="button"
              className="business-date-picker__nav"
              aria-label="다음 달"
              onClick={() => setViewDate((current) => new Date(current.getFullYear(), current.getMonth() + 1, 1))}
            >
              <img src="/assets/arrow-right.svg" alt="" aria-hidden="true" className="business-date-picker__nav-icon" />
            </button>
          </div>

          <div className="business-date-picker__weekdays" aria-hidden="true">
            {['일', '월', '화', '수', '목', '금', '토'].map((day) => (
              <span key={day}>{day}</span>
            ))}
          </div>

          <div className="business-date-picker__grid">
            {calendarDays.map((day, index) => {
              if (!day) {
                return <span key={`empty-${index}`} className="business-date-picker__day business-date-picker__day--empty" aria-hidden="true" />;
              }

              const isSelected = Boolean(selectedDate && isSameDate(selectedDate, day));
              const isToday = isSameDate(day, new Date());
              const isDisabled = Boolean(maxSelectableDate && day.getTime() > maxSelectableDate.getTime());

              return (
                <button
                  key={day.toISOString()}
                  type="button"
                  className={`business-date-picker__day${isSelected ? ' business-date-picker__day--selected' : ''}${isToday ? ' business-date-picker__day--today' : ''}${isDisabled ? ' business-date-picker__day--disabled' : ''}`}
                  aria-pressed={isSelected}
                  aria-disabled={isDisabled}
                  disabled={isDisabled}
                  onClick={() => {
                    if (isDisabled) return;
                    onChange(formatDateValue(day));
                    setIsOpen(false);
                  }}
                >
                  {day.getDate()}
                </button>
              );
            })}
          </div>

          <div className="business-date-picker__footer">
            <button
              type="button"
              className="business-date-picker__action"
              onClick={() => {
                onChange('');
                setIsOpen(false);
              }}
            >
              초기화
            </button>
            <button
              type="button"
              className="business-date-picker__action business-date-picker__action--primary"
              onClick={() => {
                const today = new Date();
                onChange(formatDateValue(today));
                setViewDate(today);
                setIsOpen(false);
              }}
            >
              오늘
            </button>
          </div>
        </div>,
        document.body,
      )
    : null;

  return (
    <div ref={rootRef} className="business-date-field">
      <button
        type="button"
        className={`business-date-field__trigger${ariaInvalid ? ' business-date-field__trigger--error' : ''}${disabled ? ' business-date-field__trigger--disabled' : ''}`}
        aria-haspopup="dialog"
        aria-expanded={isOpen}
        aria-invalid={ariaInvalid}
        disabled={disabled}
        onClick={() => {
          if (disabled) return;
          if (value) {
            const parsed = parseDateValue(value);
            if (parsed) {
              setViewDate(parsed);
            }
          }
          setIsOpen((current) => !current);
        }}
      >
        <span className={`business-date-field__value${value ? '' : ' business-date-field__value--placeholder'}`}>
          {value ? formatDateLabel(value) : `${label} 선택`}
        </span>
        <CalendarIcon />
      </button>
      {panel}
    </div>
  );
}

function buildCalendarDays(viewDate: Date) {
  const year = viewDate.getFullYear();
  const month = viewDate.getMonth();
  const firstDay = new Date(year, month, 1);
  const firstWeekday = firstDay.getDay();
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const cells: Array<Date | null> = [];

  for (let index = 0; index < firstWeekday; index += 1) {
    cells.push(null);
  }

  for (let day = 1; day <= daysInMonth; day += 1) {
    cells.push(new Date(year, month, day));
  }

  while (cells.length % 7 !== 0) {
    cells.push(null);
  }

  return cells;
}

function parseDateValue(value: string) {
  if (!value) return null;
  const [datePart, timePart] = value.split('T');
  const [year, month, day] = datePart.split('-').map(Number);
  if (!year || !month || !day) return null;
  if (!timePart) {
    return new Date(year, month - 1, day);
  }
  const [hours, minutes] = timePart.split(':').map(Number);
  return new Date(year, month - 1, day, Number.isFinite(hours) ? hours : 0, Number.isFinite(minutes) ? minutes : 0);
}

function getCourseDateRangeError(label: string, startDate: string, endDate: string) {
  if (!startDate || !endDate) return '';

  const start = parseDateValue(startDate);
  const end = parseDateValue(endDate);
  if (!start || !end) return `${label} 날짜를 확인해 주세요.`;
  if (start.getTime() > end.getTime()) {
    return `${label}의 시작일이 종료일보다 늦을 수 없습니다.`;
  }
  return '';
}

function getCourseDateRangeOverlapError(
  leftLabel: string,
  leftStartDate: string,
  leftEndDate: string,
  rightLabel: string,
  rightStartDate: string,
  rightEndDate: string,
) {
  if (!leftStartDate || !leftEndDate || !rightStartDate || !rightEndDate) return '';

  const leftStart = parseDateValue(leftStartDate);
  const leftEnd = parseDateValue(leftEndDate);
  const rightStart = parseDateValue(rightStartDate);
  const rightEnd = parseDateValue(rightEndDate);
  if (!leftStart || !leftEnd || !rightStart || !rightEnd) return '';

  if (leftStart.getTime() <= rightEnd.getTime() && rightStart.getTime() <= leftEnd.getTime()) {
    return `${leftLabel}과 ${rightLabel}이 겹칠 수 없습니다.`;
  }

  return '';
}

function formatDateValue(date: Date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function getDatePart(value: string) {
  return value ? value.slice(0, 10) : '';
}

function getTimePart(value: string, fallback: string) {
  if (!value.includes('T')) return fallback;
  return value.slice(11, 16) || fallback;
}

function mergeDateAndTime(dateValue: string, timeValue: string) {
  if (!dateValue) return '';
  return `${dateValue}T${timeValue}`;
}

function ensureDateTimeValue(value: string, fallbackTime: string) {
  if (!value) return '';
  return value.includes('T') ? value : `${value}T${fallbackTime}`;
}

function formatMonthTitle(date: Date) {
  return `${date.getFullYear()}.${String(date.getMonth() + 1).padStart(2, '0')}`;
}

function isSameDate(left: Date, right: Date) {
  return left.getFullYear() === right.getFullYear() && left.getMonth() === right.getMonth() && left.getDate() === right.getDate();
}

function getDatePickerStyle(root: HTMLDivElement | null): CSSProperties {
  if (!root) {
    return {
      position: 'fixed',
      left: '-9999px',
      top: '-9999px',
      opacity: 0,
      pointerEvents: 'none',
    };
  }

  const rect = root.getBoundingClientRect();
  const width = Math.min(DATE_PICKER_WIDTH, window.innerWidth - DATE_PICKER_EDGE_PADDING * 2);
  let left = rect.left;
  left = Math.min(left, window.innerWidth - width - DATE_PICKER_EDGE_PADDING);
  left = Math.max(left, DATE_PICKER_EDGE_PADDING);

  let top = rect.bottom + DATE_PICKER_GAP;
  const preferredBottom = top + 320;
  if (preferredBottom > window.innerHeight - DATE_PICKER_EDGE_PADDING) {
    const aboveTop = rect.top - DATE_PICKER_GAP - 320;
    top = aboveTop >= DATE_PICKER_EDGE_PADDING ? aboveTop : Math.max(DATE_PICKER_EDGE_PADDING, window.innerHeight - 320 - DATE_PICKER_EDGE_PADDING);
  }

  return {
    position: 'fixed',
    left: `${left}px`,
    top: `${top}px`,
    width: `${width}px`,
    zIndex: 'var(--z-overlay-top)',
  };
}

function CalendarIcon() {
  return (
    <svg className="business-date-field__icon" viewBox="0 0 20 20" fill="none" aria-hidden="true">
      <path d="M5.5 2.75V4.25M14.5 2.75V4.25M3.25 6.25H16.75M4.5 4.25H15.5C16.1904 4.25 16.75 4.80964 16.75 5.5V15.5C16.75 16.1904 16.1904 16.75 15.5 16.75H4.5C3.80964 16.75 3.25 16.1904 3.25 15.5V5.5C3.25 4.80964 3.80964 4.25 4.5 4.25Z" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
    </svg>
  );
}

function ManagedOptionColumn({
  title,
  items,
  placeholder,
  onAdd,
  onRemove,
}: {
  title: string;
  items: string[];
  placeholder: string;
  onAdd: (value: string) => Promise<boolean> | boolean;
  onRemove: (value: string) => Promise<void> | void;
}) {
  const [draft, setDraft] = useState('');
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [isAdding, setIsAdding] = useState(false);

  const submitDraft = async () => {
    const nextValue = draft.trim();
    if (!nextValue || isAdding) return;

    const isDuplicate = items.some((item) => item.trim().toLowerCase() === nextValue.toLowerCase());
    if (isDuplicate) {
      setErrorMessage('이미 등록된 항목입니다.');
      return;
    }

    setIsAdding(true);
    setErrorMessage(null);

    try {
      const created = await onAdd(nextValue);
      if (created) {
        setDraft('');
        setErrorMessage(null);
      }
    } catch {
      setErrorMessage('항목을 추가하지 못했습니다.');
    } finally {
      setIsAdding(false);
    }
  };

  return (
    <section className="business-option-column" aria-label={title}>
      <div className="business-option-column__head">
        <h3 className="business-option-column__title">{title}</h3>
        <span className="business-option-column__count">{items.length}</span>
      </div>

      <div className="business-option-column__composer">
        <input
          type="text"
          value={draft}
          placeholder={placeholder}
          aria-invalid={Boolean(errorMessage)}
          onChange={(event) => {
            setDraft(event.target.value);
            if (errorMessage) {
              setErrorMessage(null);
            }
          }}
          onKeyDown={(event) => {
            if (event.key === 'Enter') {
              event.preventDefault();
              void submitDraft();
            }
          }}
        />
        <button
          type="button"
          className="business-option-column__add"
          onClick={() => {
            void submitDraft();
          }}
          disabled={isAdding}
        >
          {isAdding ? '추가 중...' : '추가'}
        </button>
      </div>

      {errorMessage ? <div className="business-option-column__error">{errorMessage}</div> : null}

      <div className="business-option-column__list">
        {items.length ? (
          items.map((item) => (
            <div key={item} className="business-option-column__item">
              <span className="business-option-column__label">{item}</span>
              <button type="button" className="business-option-column__remove" aria-label={`${item} 삭제`} onClick={() => void onRemove(item)}>
                ×
              </button>
            </div>
          ))
        ) : (
          <div className="business-option-column__empty">등록된 항목이 없습니다.</div>
        )}
      </div>
    </section>
  );
}

function FilterChipSelect({
  label,
  value,
  options,
  onChange,
}: {
  label: string;
  value: string;
  options: Array<{ label: string; value: string }>;
  onChange: (nextValue: string) => void;
}) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const [isOpen, setIsOpen] = useState(false);
  const [alignRight, setAlignRight] = useState(false);
  const selectedOption = options.find((option) => option.value === value);
  const displayValue = selectedOption?.label ?? value;

  useEffect(() => {
    if (!isOpen) return;

    const handlePointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      if (rootRef.current?.contains(target) || menuRef.current?.contains(target)) return;
      setIsOpen(false);
    };

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        setIsOpen(false);
      }
    };

    document.addEventListener('pointerdown', handlePointerDown);
    window.addEventListener('keydown', handleKeyDown);

    return () => {
      document.removeEventListener('pointerdown', handlePointerDown);
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [isOpen]);

  useLayoutEffect(() => {
    if (!isOpen) return;

    const updateAlignment = () => {
      const root = rootRef.current;
      if (!root) return;
      const rect = root.getBoundingClientRect();
      setAlignRight(rect.left + FILTER_MENU_WIDTH > window.innerWidth - FILTER_MENU_EDGE_PADDING);
    };

    updateAlignment();
    window.addEventListener('resize', updateAlignment);
    window.addEventListener('scroll', updateAlignment, true);

    return () => {
      window.removeEventListener('resize', updateAlignment);
      window.removeEventListener('scroll', updateAlignment, true);
    };
  }, [isOpen]);

  const menu = isOpen
    ? createPortal(
        <div
          ref={menuRef}
          className="filter-dropdown__menu filter-dropdown__menu--insured business-page__filter-menu"
          role="menu"
          aria-label={`${label} 메뉴`}
          style={getFilterMenuStyle(rootRef.current, alignRight)}
        >
          {options.map((option) => (
            <button
              key={option.value}
              type="button"
              className={`filter-dropdown__item ${option.value === value ? 'filter-dropdown__item--active' : ''}`}
              role="menuitem"
              onClick={() => {
                onChange(option.value);
                setIsOpen(false);
              }}
            >
              {option.label}
            </button>
          ))}
          <button
            type="button"
            className="filter-dropdown__reset"
            onClick={() => {
              const resetTarget = options.find((option) => option.value === '전체') ?? options[0];
              if (resetTarget) {
                onChange(resetTarget.value);
              }
              setIsOpen(false);
            }}
          >
            초기화
          </button>
        </div>,
        document.body,
      )
    : null;

  return (
    <div ref={rootRef} className={`filter-dropdown ${alignRight ? 'filter-dropdown--align-right' : ''} ${isOpen ? 'filter-dropdown--open' : ''}`}>
      <button type="button" className={`filter-chip ${value !== '전체' ? 'filter-chip--active' : ''}`} aria-haspopup="menu" aria-expanded={isOpen} onClick={() => setIsOpen((current) => !current)}>
        <span className="filter-chip__label">{label}</span>
        <span className="business-page__filter-divider" aria-hidden="true" />
        <span className="filter-chip__label business-page__filter-value">{displayValue}</span>
        <img
          src={isOpen ? '/assets/arrow-up.svg' : '/assets/arrow-down.svg'}
          alt=""
          aria-hidden="true"
          className="toggle-arrow-icon toggle-arrow-icon--asset"
        />
      </button>
      {menu}
    </div>
  );
}

function FilterMultiChipSelect({
  label,
  values,
  options,
  onChange,
}: {
  label: string;
  values: string[];
  options: Array<{ label: string; value: string }>;
  onChange: (nextValues: string[]) => void;
}) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const [isOpen, setIsOpen] = useState(false);
  const [alignRight, setAlignRight] = useState(false);
  const selectedCount = values.length;
  const getLabel = (value: string) => options.find((option) => option.value === value)?.label ?? value;
  const selectedLabel = selectedCount ? `${getLabel(values[0])}${selectedCount > 1 ? ` 외 ${selectedCount - 1}` : ''}` : '전체';

  useEffect(() => {
    if (!isOpen) return;

    const handlePointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      if (rootRef.current?.contains(target) || menuRef.current?.contains(target)) return;
      setIsOpen(false);
    };

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        setIsOpen(false);
      }
    };

    document.addEventListener('pointerdown', handlePointerDown);
    window.addEventListener('keydown', handleKeyDown);

    return () => {
      document.removeEventListener('pointerdown', handlePointerDown);
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [isOpen]);

  useLayoutEffect(() => {
    if (!isOpen) return;

    const updateAlignment = () => {
      const root = rootRef.current;
      if (!root) return;
      const rect = root.getBoundingClientRect();
      setAlignRight(rect.left + FILTER_MENU_WIDTH > window.innerWidth - FILTER_MENU_EDGE_PADDING);
    };

    updateAlignment();
    window.addEventListener('resize', updateAlignment);
    window.addEventListener('scroll', updateAlignment, true);

    return () => {
      window.removeEventListener('resize', updateAlignment);
      window.removeEventListener('scroll', updateAlignment, true);
    };
  }, [isOpen]);

  const toggleValue = (nextValue: string) => {
    onChange(values.includes(nextValue) ? values.filter((value) => value !== nextValue) : [...values, nextValue]);
  };

  const clearAll = () => onChange([]);

  const menu = isOpen
    ? createPortal(
        <div
          ref={menuRef}
          className="filter-dropdown__menu filter-dropdown__menu--insured filter-dropdown__menu--multi business-page__filter-menu"
          role="menu"
          aria-label={`${label} 메뉴`}
          style={{ ...getFilterMenuStyle(rootRef.current, alignRight), zIndex: 'var(--z-overlay-top)' }}
        >
          <div className="filter-dropdown__stack">
            <div className="filter-dropdown__multi-list" role="group" aria-label={`${label} 목록`}>
              {options.length ? (
                options.map((option) => {
                  const isSelected = values.includes(option.value);
                  return (
                    <button
                      key={option.value}
                      type="button"
                      className={`filter-dropdown__checkbox-item ${isSelected ? 'filter-dropdown__checkbox-item--active' : ''}`}
                      role="menuitemcheckbox"
                      aria-checked={isSelected}
                      onClick={() => toggleValue(option.value)}
                    >
                      <span className="filter-dropdown__checkbox-box" aria-hidden="true" />
                      <span className="filter-dropdown__checkbox-label">{option.label}</span>
                    </button>
                  );
                })
              ) : (
                <div className="filter-dropdown__empty">선택할 수 있는 항목이 없습니다.</div>
              )}
            </div>
          </div>
          <div className="filter-dropdown__multi-actions">
            <button type="button" className="filter-dropdown__reset" onClick={clearAll}>
              전체 해제
            </button>
          </div>
        </div>,
        document.body,
      )
    : null;

  return (
    <div ref={rootRef} className={`filter-dropdown filter-dropdown--multi ${alignRight ? 'filter-dropdown--align-right' : ''} ${isOpen ? 'filter-dropdown--open' : ''}`}>
      <button type="button" className={`filter-chip ${selectedCount ? 'filter-chip--active' : ''}`} aria-haspopup="menu" aria-expanded={isOpen} onClick={() => setIsOpen((current) => !current)}>
        <span className="filter-chip__label">{label}</span>
        <span className="business-page__filter-divider" aria-hidden="true" />
        <span className="filter-chip__label business-page__filter-value">{selectedLabel}</span>
        <img src={isOpen ? '/assets/arrow-up.svg' : '/assets/arrow-down.svg'} alt="" aria-hidden="true" className="toggle-arrow-icon toggle-arrow-icon--asset" />
      </button>
      {menu}
    </div>
  );
}

function getFilterMenuStyle(root: HTMLDivElement | null, alignRight: boolean): CSSProperties {
  if (!root) {
    return {
      position: 'fixed',
      left: '-9999px',
      top: '-9999px',
      opacity: 0,
      pointerEvents: 'none',
    };
  }

  const rect = root.getBoundingClientRect();
  const width = Math.min(FILTER_MENU_WIDTH, window.innerWidth - FILTER_MENU_EDGE_PADDING * 2);
  const left = alignRight
    ? Math.max(FILTER_MENU_EDGE_PADDING, rect.right - width)
    : Math.min(Math.max(FILTER_MENU_EDGE_PADDING, rect.left), window.innerWidth - width - FILTER_MENU_EDGE_PADDING);
  const top = Math.min(rect.bottom + FILTER_MENU_GAP, window.innerHeight - FILTER_MENU_EDGE_PADDING - 280);

  return {
    position: 'fixed',
    left: `${left}px`,
    top: `${top}px`,
    width: `${width}px`,
    maxHeight: `${Math.max(160, window.innerHeight - top - FILTER_MENU_EDGE_PADDING)}px`,
    opacity: 1,
    transform: 'none',
    pointerEvents: 'auto',
    zIndex: 'var(--z-overlay-top)',
  };
}

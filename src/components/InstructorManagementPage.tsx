import { createPortal } from 'react-dom';
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';

import { BusinessCourseMultiSelectDropdown } from './BusinessCourseMultiSelectDropdown';
import { DropdownSelect } from './DropdownSelect';
import { PaginationControls } from './PaginationControls';
import { TagToggleAction } from './TagToggleAction';
import { useInfiniteScroll } from '../hooks/useInfiniteScroll';
import { KOREAN_REGION_OPTIONS } from '../data/koreanRegions';

export type InstructorResumeFile = {
  id: string;
  name: string;
  url: string;
};

export type InstructorRow = {
  id: string;
  name: string;
  birthDate: string;
  phone: string;
  email: string;
  organization: string;
  companyId?: string | null;
  companyName?: string | null;
  userId?: string | null;
  status?: string;
  nscEnrolled: boolean;
  lectureRegions: string[];
  lectureFields: string[];
  lectureTargets?: string[];
  resumeUrl: string;
  resumeFiles: InstructorResumeFile[];
  ncsField?: string;
  finalEducation?: string;
  educations?: {
    id: string;
    schoolName: string;
    department: string;
    major: string;
    degree: string;
    period: string;
  }[];
  careers?: {
    id: string;
    period: string;
    workplace: string;
    roleName: string;
  }[];
  certificateFiles?: InstructorResumeFile[];
  participationItems?: string[];
  participationDetails?: {
    id: string;
    programId: string;
    programName: string;
    role: string;
  }[];
  hasNoOrganization?: boolean;
  memoCount?: number;
  memoText?: string;
  memoDate?: string;
  memoAuthor?: string;
  tagValue?: string | null;
  isInstructor?: boolean;
  isMentor?: boolean;
};

type InstructorCourseGroup = {
  id: string;
  label: string;
  programs: {
    id: string;
    label: string;
    businessId: string;
    businessLabel: string;
  }[];
};

const lectureFieldFilterOptions = [
  'UX/UI',
  '서비스 기획',
  '프로젝트 코칭',
  '데이터 분석',
  'AI 활용',
  '마케팅',
  '콘텐츠 전략',
  '운영',
  '커리어 코칭',
  '프론트엔드',
  '백엔드',
  '디자인',
  'PM/PO',
  'HR/인사',
  '기타',
];

const normalizeText = (value: string) => value.trim().toLowerCase();
const normalizeRegionLabel = (value: string) => value.replace(/특별시|광역시|특별자치시|도/g, '').replace(/\s+/g, '');

const regionProvinceLookup = new Map(
  KOREAN_REGION_OPTIONS.flatMap((province) => [
    [normalizeText(province.province), province.province] as const,
    ...province.districts.map((district) => [normalizeText(district.name), province.province] as const),
  ]),
);

const regionFilterGroups = KOREAN_REGION_OPTIONS.map<InstructorCourseGroup>((province) => ({
  id: province.province,
  label: province.province,
  programs: province.districts.map((district) => ({
    id: `${province.province}-${district.name}`,
    label: district.name,
    businessId: province.province,
    businessLabel: province.province,
  })),
}));

function SimpleMultiSelectDropdown({
  label,
  placeholder,
  options,
  selectedOptions,
  onToggleOption,
  onReset,
}: {
  label: string;
  placeholder: string;
  options: string[];
  selectedOptions: string[];
  onToggleOption: (value: string) => void;
  onReset: () => void;
}) {
  const rootRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const [isOpen, setIsOpen] = useState(false);
  const [query, setQuery] = useState('');
  const [menuPosition, setMenuPosition] = useState<{ left: number; top: number; maxHeight: number } | null>(null);

  useEffect(() => {
    if (!isOpen) return;

    const handlePointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      if (rootRef.current?.contains(target) || menuRef.current?.contains(target)) return;
      setIsOpen(false);
    };

    const handleEscape = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setIsOpen(false);
    };

    document.addEventListener('pointerdown', handlePointerDown);
    window.addEventListener('keydown', handleEscape);
    return () => {
      document.removeEventListener('pointerdown', handlePointerDown);
      window.removeEventListener('keydown', handleEscape);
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
      const width = Math.min(Math.max(menuRect.width || 380, 380), window.innerWidth - 32);
      const height = Math.min(Math.max(menuRect.height || 0, 0), 380);

      let left = rootRect.left;
      left = Math.min(left, window.innerWidth - width - 16);
      left = Math.max(left, 16);

      let top = rootRect.bottom + 8;
      if (top + height > window.innerHeight - 16) {
        top = Math.max(16, rootRect.top - 8 - height);
      }

      setMenuPosition({ left, top, maxHeight: Math.max(120, window.innerHeight - top - 16) });
    };

    updatePosition();
    window.addEventListener('resize', updatePosition);
    window.addEventListener('scroll', updatePosition, true);
    return () => {
      window.removeEventListener('resize', updatePosition);
      window.removeEventListener('scroll', updatePosition, true);
    };
  }, [isOpen, selectedOptions.length]);

  const filteredOptions = options.filter((option) => !query.trim() || option.toLowerCase().includes(query.trim().toLowerCase()));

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
            <input value={query} onChange={(event) => setQuery(event.target.value)} placeholder={`${label} 검색`} />
          </label>

          <div className="company-register-dialog__picker-list">
            {filteredOptions.length ? (
              filteredOptions.map((option) => {
                const isSelected = selectedOptions.includes(option);
                return (
                  <label key={option} className={`industry-dropdown__checkbox-item ${isSelected ? 'industry-dropdown__checkbox-item--active' : ''}`}>
                    <input type="checkbox" checked={isSelected} onChange={() => onToggleOption(option)} />
                    <span className="industry-dropdown__checkbox-box" aria-hidden="true" />
                    <span className="industry-dropdown__checkbox-label">{option}</span>
                  </label>
                );
              })
            ) : (
              <div className="company-register-dialog__picker-empty">검색 결과가 없습니다.</div>
            )}
          </div>

          <div className="business-course-picker__actions">
            <button
              type="button"
              className="filter-dropdown__reset"
              onClick={() => {
                onReset();
                setQuery('');
              }}
            >
              초기화
            </button>
            <button type="button" className="filter-dropdown__apply" onClick={() => setIsOpen(false)}>
              적용
            </button>
          </div>
        </div>,
        document.body,
      )
    : null;

  return (
    <div ref={rootRef} className={`filter-dropdown filter-dropdown--multi ${isOpen ? 'filter-dropdown--open' : ''}`}>
      <button
        type="button"
        className={`filter-chip ${selectedOptions.length ? 'filter-chip--active' : ''}`}
        aria-haspopup="menu"
        aria-expanded={isOpen}
        onClick={() => setIsOpen((current) => !current)}
      >
        <span className="filter-chip__label">{selectedOptions.length ? `${placeholder} (${selectedOptions.length})` : placeholder}</span>
        <span className="toggle-arrow-icon" aria-hidden="true" />
      </button>
      {menu}
    </div>
  );
}

export function InstructorManagementPage({
  instructors,
  mentors,
  companyOptions,
  participationGroups,
  taggedInstructorIds,
  instructorMemoCountsById,
  activeInstructorId,
  onOpenInstructorTag,
  onOpenInstructorMemo,
  onOpenInstructorDetail,
  onOpenInstructorEdit,
  onDeleteInstructor,
  onOpenDirectRegister,
  onOpenExcelRegister,
}: {
  instructors: InstructorRow[];
  mentors: InstructorRow[];
  companyOptions: string[];
  participationGroups: InstructorCourseGroup[];
  taggedInstructorIds: Record<string, boolean>;
  instructorMemoCountsById: Record<string, number>;
  activeInstructorId?: string | null;
  onOpenInstructorTag: (id: string) => void;
  onOpenInstructorMemo: (id: string) => void;
  onOpenInstructorDetail: (id: string) => void;
  onOpenInstructorEdit: (row: InstructorRow) => void;
  onDeleteInstructor: (row: InstructorRow, rosterRole: '강사' | '멘토') => void;
  onOpenDirectRegister: (role: '강사' | '멘토') => void;
  onOpenExcelRegister: (role: '강사' | '멘토') => void;
}) {
  const [activeRosterTab, setActiveRosterTab] = useState<'강사' | '멘토'>('강사');
  const [isRegisterMenuOpen, setIsRegisterMenuOpen] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedParticipationCourses, setSelectedParticipationCourses] = useState<string[]>([]);
  const [selectedCompanyFilters, setSelectedCompanyFilters] = useState<string[]>([]);
  const [showTaggedOnly, setShowTaggedOnly] = useState(false);
  const [selectedStatusFilter, setSelectedStatusFilter] = useState<'전체' | '가입완료' | '미가입'>('전체');
  const [selectedNscFilter, setSelectedNscFilter] = useState<'전체' | '가입' | '미가입'>('전체');
  const [selectedRegionFilters, setSelectedRegionFilters] = useState<string[]>([]);
  const [selectedFieldFilters, setSelectedFieldFilters] = useState<string[]>([]);
  const [participationSearchQuery, setParticipationSearchQuery] = useState('');
  const [regionSearchQuery, setRegionSearchQuery] = useState('');
  const [isParticipationFilterOpen, setIsParticipationFilterOpen] = useState(false);
  const [isRegionFilterOpen, setIsRegionFilterOpen] = useState(false);
  const [selectedParticipationGroupId, setSelectedParticipationGroupId] = useState<string | null>(participationGroups[0]?.id ?? null);
  const [selectedRegionGroupId, setSelectedRegionGroupId] = useState<string | null>(regionFilterGroups[0]?.id ?? null);
  const [selectedInstructorIds, setSelectedInstructorIds] = useState<string[]>([]);
  const [openActionMenu, setOpenActionMenu] = useState<{ id: string; top: number; left: number } | null>(null);
  const [pendingDeleteInstructor, setPendingDeleteInstructor] = useState<{ row: InstructorRow; rosterRole: '강사' | '멘토' } | null>(null);
  const registerMenuRef = useRef<HTMLDivElement | null>(null);
  const actionMenuRef = useRef<HTMLDivElement | null>(null);
  const rosterRows = activeRosterTab === '강사' ? instructors : mentors;
  const getParticipationTitles = (row: InstructorRow) =>
    row.participationDetails?.length ? row.participationDetails.map((item) => item.programName).filter(Boolean) : row.participationItems ?? [];

  const exportRowsToExcel = (rows: InstructorRow[]) => {
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.json_to_sheet(
      rows.map((row) => ({
        이름: row.name,
        생년월일: row.birthDate,
        연락처: row.phone,
        이메일: row.email,
        가입여부: row.status || '미가입',
        소속: row.organization || '소속 없음',
        'NSC 가입여부': row.nscEnrolled ? `가입${row.ncsField ? ` / ${row.ncsField}` : ''}` : '미가입',
        강의지역: row.lectureRegions.join(', '),
        강의분야: row.lectureFields.join(', '),
        '강의 대상': row.lectureTargets?.join(', ') || '',
        '참여 교육과정': getParticipationTitles(row).join(', '),
        '이력서 링크': row.resumeUrl,
        '경력사항': row.careers?.map((career) => [career.roleName, career.workplace, career.period].filter(Boolean).join(' / ')).join('\n') || '',
        태그: row.tagValue ? 'marked' : '',
        메모: row.memoText || '',
      })),
    );
    XLSX.utils.book_append_sheet(workbook, sheet, activeRosterTab);
    const fileName = `${activeRosterTab}_${rows.length}명.xlsx`;
    XLSX.writeFile(workbook, fileName);
  };

  const fieldOptions = useMemo(
    () => Array.from(new Set([...lectureFieldFilterOptions, ...rosterRows.flatMap((row) => row.lectureFields).filter(Boolean)])),
    [rosterRows],
  );
  const participationDropdownGroups = useMemo(
    () =>
      participationGroups.map((group) => ({
        id: group.id,
        label: group.label,
        courses: group.programs.map((program) => program.label),
      })),
    [participationGroups],
  );
  const visibleInstructors = useMemo(() => {
    const normalizedQuery = searchQuery.trim().toLowerCase();

    return rosterRows.filter((instructor) => {
      const companyLabel = (instructor.companyName || instructor.organization || '').trim();
      const matchesSearch =
        !normalizedQuery ||
        [
          instructor.name,
          instructor.phone,
          instructor.email,
          companyLabel,
          instructor.status ?? '',
          instructor.birthDate,
          instructor.ncsField ?? '',
        ]
          .join(' ')
          .toLowerCase()
          .includes(normalizedQuery);

      const matchesParticipation =
        selectedParticipationCourses.length === 0 ||
        selectedParticipationCourses.some((course) => getParticipationTitles(instructor).includes(course));

      const matchesTag = !showTaggedOnly || Boolean(taggedInstructorIds[instructor.id]);
      const matchesNsc =
        selectedNscFilter === '전체' || (selectedNscFilter === '가입' ? instructor.nscEnrolled : !instructor.nscEnrolled);
      const matchesStatus = selectedStatusFilter === '전체' || (instructor.status ?? '미가입') === selectedStatusFilter;
      const matchesCompany =
        selectedCompanyFilters.length === 0 ||
        selectedCompanyFilters.some((company) => {
          if (company === '소속 없음') {
            return !companyLabel || companyLabel === '소속 없음';
          }
          return companyLabel === company;
        });
      const matchesRegion =
        selectedRegionFilters.length === 0 ||
        selectedRegionFilters.some((region) => {
          const normalizedRegion = normalizeRegionLabel(region);
          return instructor.lectureRegions.some((rowRegion) => {
            const normalizedRowRegion = normalizeRegionLabel(rowRegion);
            return normalizedRowRegion === normalizedRegion || normalizedRowRegion.includes(normalizedRegion) || normalizedRegion.includes(normalizedRowRegion);
          });
        });
      const matchesField =
        selectedFieldFilters.length === 0 || selectedFieldFilters.some((field) => instructor.lectureFields.includes(field));

      return matchesSearch && matchesParticipation && matchesTag && matchesNsc && matchesStatus && matchesCompany && matchesRegion && matchesField;
    });
  }, [
    rosterRows,
    searchQuery,
    selectedFieldFilters,
    selectedParticipationCourses,
    selectedRegionFilters,
    selectedCompanyFilters,
    selectedStatusFilter,
    selectedNscFilter,
    showTaggedOnly,
    taggedInstructorIds,
  ]);
  const {
    visibleItems: visibleInstructorRows,
    pageSize: instructorPageSize,
    setPageSize: setInstructorPageSize,
    currentPage: instructorCurrentPage,
    pageCount: instructorPageCount,
    startIndex: instructorStartIndex,
    endIndex: instructorEndIndex,
    hasPreviousPage: hasPreviousInstructorPage,
    hasNextPage: hasNextInstructorPage,
    goToPreviousPage: goToPreviousInstructorPage,
    goToNextPage: goToNextInstructorPage,
  } = useInfiniteScroll(visibleInstructors, {
    initialCount: 20,
    step: 20,
    resetKey: `${activeRosterTab}|${searchQuery}|${selectedParticipationCourses.join(',')}|${selectedCompanyFilters.join(',')}|${selectedStatusFilter}|${selectedNscFilter}|${showTaggedOnly}|${selectedRegionFilters.join(',')}|${selectedFieldFilters.join(',')}|${visibleInstructors
      .map((instructor) => instructor.id)
      .join(',')}`,
  });

  useEffect(() => {
    if (!isRegisterMenuOpen) return;

    const handlePointerDown = (event: PointerEvent) => {
      if (!registerMenuRef.current?.contains(event.target as Node)) {
        setIsRegisterMenuOpen(false);
      }
    };

    document.addEventListener('pointerdown', handlePointerDown);
    return () => document.removeEventListener('pointerdown', handlePointerDown);
  }, [isRegisterMenuOpen]);

  useEffect(() => {
    if (!openActionMenu) return;

    const handlePointerDown = (event: PointerEvent) => {
      if (actionMenuRef.current?.contains(event.target as Node)) return;
      setOpenActionMenu(null);
    };

    const handleEscape = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setOpenActionMenu(null);
    };

    document.addEventListener('pointerdown', handlePointerDown);
    window.addEventListener('keydown', handleEscape);
    return () => {
      document.removeEventListener('pointerdown', handlePointerDown);
      window.removeEventListener('keydown', handleEscape);
    };
  }, [openActionMenu]);

  useEffect(() => {
    if (selectedParticipationGroupId && participationGroups.some((group) => group.id === selectedParticipationGroupId)) return;
    setSelectedParticipationGroupId(participationGroups[0]?.id ?? null);
  }, [participationGroups, selectedParticipationGroupId]);

  useEffect(() => {
    if (selectedRegionGroupId && regionFilterGroups.some((group) => group.id === selectedRegionGroupId)) return;
    setSelectedRegionGroupId(regionFilterGroups[0]?.id ?? null);
  }, [selectedRegionGroupId]);

  useEffect(() => {
    setSelectedInstructorIds((current) => current.filter((id) => visibleInstructors.some((row) => row.id === id)));
  }, [visibleInstructors]);

  const isAllVisibleSelected = visibleInstructorRows.length > 0 && visibleInstructorRows.every((row) => selectedInstructorIds.includes(row.id));
  const isSomeVisibleSelected = visibleInstructorRows.some((row) => selectedInstructorIds.includes(row.id)) && !isAllVisibleSelected;
  const selectedRows = rosterRows.filter((row) => selectedInstructorIds.includes(row.id));
  const exportTargetRows = selectedRows.length ? selectedRows : visibleInstructors;

  return (
    <section className="instructor-page" aria-label="강사/멘토 관리">
        <div className="instructor-page__hero">
        <div className="instructor-page__hero-copy">
          <h1 className="instructor-page__title">강사/멘토 관리</h1>
          <p className="instructor-page__description">
            강사와 멘토의 기본 정보, 강의 가능 지역과 분야, NSC 가입 여부, 이력서 링크 및 파일을 한 화면에서 관리할 수 있습니다.
          </p>
        </div>
        <div className="instructor-page__summary">
          <div className="instructor-page__summary-card">
            <strong>{instructors.length}</strong>
            <span>등록 강사</span>
          </div>
          <div className="instructor-page__summary-card">
            <strong>{mentors.length}</strong>
            <span>등록 멘토</span>
          </div>
        </div>
      </div>

      <div className="instructor-page__tabs" role="tablist" aria-label="강사와 멘토 목록 전환">
        {(['강사', '멘토'] as const).map((tab) => (
          <button
            key={tab}
            type="button"
            role="tab"
            aria-selected={activeRosterTab === tab}
            className={`instructor-page__tab ${activeRosterTab === tab ? 'instructor-page__tab--active' : ''}`}
            onClick={() => {
              setActiveRosterTab(tab);
              setSearchQuery('');
              setSelectedParticipationCourses([]);
              setSelectedCompanyFilters([]);
              setShowTaggedOnly(false);
              setSelectedStatusFilter('전체');
              setSelectedNscFilter('전체');
              setSelectedRegionFilters([]);
              setSelectedFieldFilters([]);
              setParticipationSearchQuery('');
              setRegionSearchQuery('');
              setIsParticipationFilterOpen(false);
              setIsRegionFilterOpen(false);
              setIsRegisterMenuOpen(false);
            }}
          >
            {tab}
          </button>
        ))}
      </div>

      <div className="instructor-board">
        <div className="instructor-board__head">
          <div>
            <div className="instructor-board__title">{activeRosterTab} 표 테이블</div>
            <div className="instructor-board__subtitle">{activeRosterTab} 정보를 열 단위로 빠르게 확인하고 필요한 조건으로 바로 필터링할 수 있습니다.</div>
          </div>
          <div className="instructor-board__head-actions">
            <button type="button" className="instructor-board__excel-download" onClick={() => exportRowsToExcel(exportTargetRows)}>
              {selectedRows.length ? `선택 회원 엑셀로 다운로드(${selectedRows.length})` : '엑셀로 전체 다운로드'}
            </button>
            <div className={`instructor-board__register-menu ${isRegisterMenuOpen ? 'is-open' : ''}`} ref={registerMenuRef}>
            <button
              type="button"
              className="instructor-board__register-trigger"
              aria-haspopup="menu"
              aria-expanded={isRegisterMenuOpen}
              onClick={() => setIsRegisterMenuOpen((current) => !current)}
            >
              <span>{activeRosterTab} 추가</span>
              <span className="toggle-arrow-icon" aria-hidden="true" />
            </button>
            {isRegisterMenuOpen ? (
              <div className="instructor-board__register-dropdown" role="menu" aria-label={`${activeRosterTab} 등록 메뉴`}>
                <button
                  type="button"
                  className="instructor-board__register-option"
                  role="menuitem"
                  onClick={() => {
                    setIsRegisterMenuOpen(false);
                    onOpenDirectRegister(activeRosterTab);
                  }}
                >
                  직접 입력
                </button>
                <button
                  type="button"
                  className="instructor-board__register-option"
                  role="menuitem"
                  onClick={() => {
                    setIsRegisterMenuOpen(false);
                    onOpenExcelRegister(activeRosterTab);
                  }}
                >
                  엑셀로 일괄 등록
                </button>
              </div>
            ) : null}
            </div>
          </div>
        </div>

        <section className="results-toolbar instructor-board__filters" aria-label={`${activeRosterTab} 목록 필터`}>
          <div className="results-toolbar__left instructor-board__filters-left">
            <strong className="results-toolbar__count">전체 {visibleInstructors.length}명</strong>
            <div className="results-toolbar__selects instructor-board__filters-selects">
              <label className="instructor-board__search-chip">
                <img src="/assets/search.svg" alt="" aria-hidden="true" className="instructor-board__search-icon" />
                <input
                  value={searchQuery}
                  onChange={(event) => setSearchQuery(event.target.value)}
                  placeholder={`${activeRosterTab}명, 연락처, 이메일, 소속 검색`}
                />
              </label>

              <BusinessCourseMultiSelectDropdown
                filterKey="instructor-participation"
                label="참여 교육과정"
                value={selectedParticipationCourses.length ? `참여 교육과정 (${selectedParticipationCourses.length})` : '참여 교육과정'}
                groups={participationDropdownGroups}
                isOpen={isParticipationFilterOpen}
                searchQuery={participationSearchQuery}
                selectedOptions={selectedParticipationCourses}
                activeGroupId={selectedParticipationGroupId}
                onToggle={() => {
                  setIsParticipationFilterOpen((current) => !current);
                  setIsRegionFilterOpen(false);
                }}
                onSearchQueryChange={setParticipationSearchQuery}
                onActiveGroupChange={setSelectedParticipationGroupId}
                onToggleOption={(course) =>
                  setSelectedParticipationCourses((current) => (current.includes(course) ? current.filter((item) => item !== course) : [...current, course]))
                }
                onReset={() => {
                  setSelectedParticipationCourses([]);
                }}
                onClose={() => setIsParticipationFilterOpen(false)}
              />

              <SimpleMultiSelectDropdown
                label="소속(회사)"
                placeholder="소속(회사)"
                options={['소속 없음', ...companyOptions]}
                selectedOptions={selectedCompanyFilters}
                onToggleOption={(value) =>
                  setSelectedCompanyFilters((current) => (current.includes(value) ? current.filter((item) => item !== value) : [...current, value]))
                }
                onReset={() => setSelectedCompanyFilters([])}
              />

              <DropdownSelect
                label="가입여부"
                value={selectedStatusFilter}
                placeholder="가입여부"
                options={[
                  { label: '전체', value: '전체' },
                  { label: '가입완료', value: '가입완료' },
                  { label: '미가입', value: '미가입' },
                ]}
                onChange={(nextValue) => setSelectedStatusFilter(nextValue as typeof selectedStatusFilter)}
              />

              <DropdownSelect
                label="NSC 가입여부"
                value={selectedNscFilter}
                placeholder="NSC 가입여부"
                options={[
                  { label: '전체', value: '전체' },
                  { label: '가입', value: '가입' },
                  { label: '미가입', value: '미가입' },
                ]}
                onChange={(nextValue) => setSelectedNscFilter(nextValue as typeof selectedNscFilter)}
              />

              <SimpleMultiSelectDropdown
                label="강의지역"
                placeholder="강의지역"
                options={regionFilterGroups.map((group) => group.label)}
                selectedOptions={selectedRegionFilters}
                onToggleOption={(region) =>
                  setSelectedRegionFilters((current) => (current.includes(region) ? current.filter((item) => item !== region) : [...current, region]))
                }
                onReset={() => setSelectedRegionFilters([])}
              />

              <SimpleMultiSelectDropdown
                label="강의 분야"
                placeholder="강의 분야"
                options={fieldOptions}
                selectedOptions={selectedFieldFilters}
                onToggleOption={(value) =>
                  setSelectedFieldFilters((current) => (current.includes(value) ? current.filter((item) => item !== value) : [...current, value]))
                }
                onReset={() => setSelectedFieldFilters([])}
              />
            </div>
          </div>

          <div className="results-toolbar__right">
            <label className="results-toolbar__tag-filter instructor-board__tag-filter" aria-label="태그 필터">
              <input type="checkbox" checked={showTaggedOnly} onChange={() => setShowTaggedOnly((current) => !current)} />
              <span className="results-toolbar__tag-filter-box" aria-hidden="true" />
              <span className="results-toolbar__dot" aria-hidden="true" />
              <span>태그만 보기</span>
            </label>
          </div>
        </section>

        <PaginationControls
          totalCount={visibleInstructors.length}
          pageSize={instructorPageSize}
          currentPage={instructorCurrentPage}
          pageCount={instructorPageCount}
          startIndex={instructorStartIndex}
          endIndex={instructorEndIndex}
          hasPreviousPage={hasPreviousInstructorPage}
          hasNextPage={hasNextInstructorPage}
          onPageSizeChange={setInstructorPageSize}
          onPreviousPage={goToPreviousInstructorPage}
          onNextPage={goToNextInstructorPage}
          label="강사/멘토 페이지네이션"
          className="instructor-board__pagination"
        />
        <div className="instructor-board__scroll">
          <table className="instructor-board__table">
            <colgroup>
              <col className="instructor-board__col instructor-board__col--checkbox" />
              <col className="instructor-board__col instructor-board__col--name" />
              <col className="instructor-board__col instructor-board__col--birth" />
              <col className="instructor-board__col instructor-board__col--phone" />
              <col className="instructor-board__col instructor-board__col--email" />
              <col className="instructor-board__col instructor-board__col--status" />
              <col className="instructor-board__col instructor-board__col--organization" />
              <col className="instructor-board__col instructor-board__col--nsc" />
              <col className="instructor-board__col instructor-board__col--regions" />
              <col className="instructor-board__col instructor-board__col--fields" />
              <col className="instructor-board__col instructor-board__col--resume" />
              <col className="instructor-board__col instructor-board__col--career" />
              <col className="instructor-board__col instructor-board__col--participation" />
              <col className="instructor-board__col instructor-board__col--tag" />
              <col className="instructor-board__col instructor-board__col--actions" />
            </colgroup>
            <thead>
              <tr>
                <th scope="col">
                  <label className="instructor-board__checkbox">
                    <input
                      type="checkbox"
                      checked={isAllVisibleSelected}
                      ref={(node) => {
                        if (node) node.indeterminate = isSomeVisibleSelected;
                      }}
                      onChange={() => {
                        setSelectedInstructorIds((current) => {
                          if (isAllVisibleSelected) {
                            return current.filter((id) => !visibleInstructorRows.some((row) => row.id === id));
                          }
                          return Array.from(new Set([...current, ...visibleInstructorRows.map((row) => row.id)]));
                        });
                      }}
                    />
                    <span className="instructor-board__checkbox-box" aria-hidden="true" />
                  </label>
                </th>
                <th scope="col">{activeRosterTab}명</th>
                <th scope="col">생년월일</th>
                <th scope="col">연락처</th>
                <th scope="col">이메일</th>
                <th scope="col">가입여부</th>
                <th scope="col">소속(회사)</th>
                <th scope="col">NSC 가입여부</th>
                <th scope="col">강의 지역</th>
                <th scope="col">강의 분야</th>
                <th scope="col">참여 교육과정</th>
                <th scope="col">이력서 링크 및 파일</th>
                <th scope="col">경력사항</th>
                <th scope="col">태그 / 메모</th>
                <th scope="col">더보기</th>
              </tr>
            </thead>
            <tbody>
              {visibleInstructorRows.map((instructor) => {
                const isTagged = Boolean(taggedInstructorIds[instructor.id]);
                const memoCount = instructorMemoCountsById[instructor.id] ?? 0;
                const isSelected = selectedInstructorIds.includes(instructor.id);

                return (
                  <tr
                    key={instructor.id}
                    className={`instructor-board__row ${activeInstructorId === instructor.id ? 'is-active' : ''}`}
                    onClick={(event) => {
                      const target = event.target as HTMLElement;
                      if (target.closest('button, a, input, label')) return;
                      onOpenInstructorDetail(instructor.id);
                    }}
                  >
                    <td>
                      <label className="instructor-board__checkbox instructor-board__checkbox--row" onClick={(event) => event.stopPropagation()}>
                        <input
                          type="checkbox"
                          checked={isSelected}
                          onChange={() =>
                            setSelectedInstructorIds((current) =>
                              current.includes(instructor.id) ? current.filter((id) => id !== instructor.id) : [...current, instructor.id],
                            )
                          }
                        />
                        <span className="instructor-board__checkbox-box" aria-hidden="true" />
                      </label>
                    </td>
                    <td>
                      <div className="instructor-board__name-cell">
                        <div className="instructor-board__name">{instructor.name}</div>
                      </div>
                    </td>
                    <td>{instructor.birthDate}</td>
                    <td>{instructor.phone}</td>
                    <td>
                      <a className="instructor-board__link" href={`mailto:${instructor.email}`}>
                        {instructor.email}
                      </a>
                    </td>
                    <td>
                      <span className={`instructor-board__status-chip ${instructor.status === '가입완료' ? 'instructor-board__status-chip--active' : ''}`}>
                        {instructor.status || '미가입'}
                      </span>
                    </td>
                    <td>{instructor.organization}</td>
                    <td>
                      <span className={`instructor-board__status-chip ${instructor.nscEnrolled ? 'instructor-board__status-chip--active' : ''}`}>
                        {instructor.nscEnrolled ? '가입' : '미가입'}
                      </span>
                      {instructor.nscEnrolled && instructor.ncsField ? (
                        <div className="instructor-board__status-subtext">{instructor.ncsField}</div>
                      ) : null}
                    </td>
                    <td>
                      <div className="instructor-board__chip-row">
                        {instructor.lectureRegions.map((region) => (
                          <span key={region} className="instructor-board__chip">
                            {region}
                          </span>
                        ))}
                      </div>
                    </td>
                    <td>
                      <div className="instructor-board__chip-row">
                        {instructor.lectureFields.map((field) => (
                          <span key={field} className="instructor-board__chip instructor-board__chip--primary">
                            {field}
                          </span>
                        ))}
                      </div>
                    </td>
                    <td>
                      <div className="instructor-board__chip-row">
                        {getParticipationTitles(instructor).length ? (
                          getParticipationTitles(instructor).map((course) => (
                            <span key={course} className="instructor-board__chip instructor-board__chip--accent">
                              {course}
                            </span>
                          ))
                        ) : (
                          <span className="instructor-board__muted">등록된 교육과정 없음</span>
                        )}
                      </div>
                    </td>
                    <td>
                      <div className="instructor-board__resume">
                        <a className="instructor-board__link instructor-board__link--resume" href={instructor.resumeUrl} target="_blank" rel="noreferrer">
                          이력서 링크 열기
                        </a>
                        <div className="instructor-board__file-list">
                          {instructor.resumeFiles.map((file) => (
                            <a
                              key={file.id}
                              className="instructor-board__file-pill"
                              href={file.url}
                              target="_blank"
                              rel="noreferrer"
                            >
                              {file.name}
                            </a>
                          ))}
                        </div>
                      </div>
                    </td>
                    <td>
                      <div className="instructor-board__career-list">
                        {instructor.careers?.length ? (
                          instructor.careers.map((career) => (
                            <div key={career.id} className="instructor-board__career-item">
                              <strong>{career.roleName || '경력명 미입력'}</strong>
                              <span>{career.workplace || '근무처 미입력'}</span>
                              <span>{career.period || '기간 미입력'}</span>
                            </div>
                          ))
                        ) : (
                          <span className="instructor-board__muted">등록된 경력 없음</span>
                        )}
                      </div>
                    </td>
                    <td>
                      <div className="company-card__meta-right instructor-board__tag-cell">
                        <TagToggleAction
                          isTagged={isTagged}
                          dotMode="decorative"
                          dotClassName="company-card__reply-tag-dot"
                          dotActiveClassName="company-card__reply-tag-dot--active"
                          markClassName="company-card__tag-dot-mark"
                          labelClassName="company-card__tag-action"
                          labelActiveClassName="company-card__tag-action--active"
                          ariaLabel={`${instructor.name} 태그 ${isTagged ? '해제' : '추가'}`}
                          onClick={() => onOpenInstructorTag(instructor.id)}
                        />
                        <div className="company-detail__contact-message-wrap">
                          <button
                            type="button"
                            className="company-detail__contact-message-meta"
                            aria-label={`${instructor.name} 메모 ${memoCount}개 보기`}
                            onClick={() => onOpenInstructorMemo(instructor.id)}
                          >
                            <img src="/assets/chat.svg" alt="" aria-hidden="true" className="company-detail__contact-message-icon" />
                            <span className="company-detail__contact-message-count">{memoCount}</span>
                          </button>
                        </div>
                      </div>
                    </td>
                    <td>
                      <button
                        type="button"
                        className="company-detail__contact-more"
                        aria-label={`${instructor.name} 더보기`}
                        onClick={(event) => {
                          event.stopPropagation();
                          const rect = (event.currentTarget as HTMLButtonElement).getBoundingClientRect();
                          setOpenActionMenu({
                            id: instructor.id,
                            left: Math.max(16, Math.min(rect.right - 176, window.innerWidth - 192)),
                            top: Math.min(rect.bottom + 8, window.innerHeight - 220),
                          });
                        }}
                      >
                        <img src="/assets/dots.svg" alt="" aria-hidden="true" className="company-detail__contact-more-icon" />
                      </button>
                    </td>
                  </tr>
                );
              })}
              {visibleInstructors.length === 0 ? (
                <tr>
                  <td colSpan={14}>
                    <div className="instructor-board__empty">필터 조건에 맞는 {activeRosterTab === '강사' ? '강사' : '멘토'}가 없습니다.</div>
                  </td>
                </tr>
              ) : null}
            </tbody>
          </table>
        </div>

        {openActionMenu
          ? createPortal(
              <div
                ref={actionMenuRef}
                className="company-detail__contact-more-menu"
                style={{ position: 'fixed', left: `${openActionMenu.left}px`, top: `${openActionMenu.top}px`, zIndex: 1200 }}
                role="menu"
              >
                {(() => {
                  const row = visibleInstructorRows.find((item) => item.id === openActionMenu.id);
                  if (!row) return null;

                  return (
                    <>
                      <button
                        type="button"
                        className="company-detail__contact-more-menu-item"
                        onClick={() => {
                          setOpenActionMenu(null);
                          onOpenInstructorEdit(row);
                        }}
                      >
                        정보 편집
                      </button>
                      <button
                        type="button"
                        className="company-detail__contact-more-menu-item company-detail__contact-more-menu-item--danger"
                        onClick={() => {
                          setOpenActionMenu(null);
                          setPendingDeleteInstructor({ row, rosterRole: activeRosterTab });
                        }}
                      >
                        삭제
                      </button>
                    </>
                  );
                })()}
              </div>,
              document.body,
            )
          : null}
      </div>

      {pendingDeleteInstructor ? (
        <div
          className="company-delete-dialog"
          role="presentation"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) {
              setPendingDeleteInstructor(null);
            }
          }}
        >
          <div className="company-delete-dialog__panel" role="dialog" aria-modal="true" aria-label="강사/멘토 삭제 확인">
            <div className="company-delete-dialog__content">
              <strong className="company-delete-dialog__title">삭제하시겠습니까?</strong>
              <p className="company-delete-dialog__description">
                선택한 {pendingDeleteInstructor.rosterRole === '강사' ? '강사' : '멘토'}를 삭제하시겠습니까? 삭제한 내용은 되돌릴 수 없습니다.
              </p>
            </div>
            <div className="company-delete-dialog__actions">
              <button type="button" className="company-delete-dialog__button company-delete-dialog__button--secondary" onClick={() => setPendingDeleteInstructor(null)}>
                취소
              </button>
              <button
                type="button"
                className="company-delete-dialog__button company-delete-dialog__button--danger"
                onClick={() => {
                  const target = pendingDeleteInstructor;
                  if (!target) return;
                  setPendingDeleteInstructor(null);
                  onDeleteInstructor(target.row, target.rosterRole);
                }}
              >
                삭제하기
              </button>
            </div>
          </div>
        </div>
      ) : null}
    </section>
  );
}

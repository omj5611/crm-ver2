import { useEffect, useMemo, useState } from 'react';
import { loadBusinessManagementData, loadProgramsByBrand, type BusinessManagerRecord, type BusinessRecord, type ProgramRecord } from '../services/businessManagement';

type CalendarEventTone = 'blue' | 'green' | 'amber' | 'violet';

type CalendarEvent = {
  id: string;
  programId: string;
  businessId: string | null;
  businessName: string;
  title: string;
  startDate: Date;
  endDate: Date;
  team: string;
  status: '모집중' | '교육 진행중';
  kindLabel: '모집 기간' | '교육 기간';
  assignedToMe: boolean;
  tone: CalendarEventTone;
};

type CalendarEventRow = CalendarEvent & {
  day: number;
  endDay: number;
};

type BusinessGroup = {
  id: string;
  label: string;
  children: Array<{ id: string; label: string }>;
};

type CurriculumCalendarPageProps = {
  brand: string;
  currentUser?: {
    id?: string | null;
    name?: string | null;
    organization?: string | null;
  } | null;
};

const WEEKDAYS = ['일', '월', '화', '수', '목', '금', '토'];
const FALLBACK_TEAM_OPTIONS = ['교육운영팀', '사업운영팀', '마케팅팀', '전략기획팀'];
const FALLBACK_TONES: CalendarEventTone[] = ['blue', 'green', 'amber', 'violet'];

const toneLabel: Record<CalendarEventTone, string> = {
  blue: 'calendar-pill--blue',
  green: 'calendar-pill--green',
  amber: 'calendar-pill--amber',
  violet: 'calendar-pill--violet',
};

const toneAccent: Record<CalendarEventTone, string> = {
  blue: 'calendar-card__event--blue',
  green: 'calendar-card__event--green',
  amber: 'calendar-card__event--amber',
  violet: 'calendar-card__event--violet',
};

const getMonthGrid = (date: Date) => {
  const firstDay = new Date(date.getFullYear(), date.getMonth(), 1);
  const startIndex = firstDay.getDay();
  const daysInMonth = new Date(date.getFullYear(), date.getMonth() + 1, 0).getDate();
  const cells = Array.from({ length: Math.ceil((startIndex + daysInMonth) / 7) * 7 }, (_, index) => {
    const day = index - startIndex + 1;
    return day >= 1 && day <= daysInMonth ? day : null;
  });

  return cells;
};

const chunkIntoWeeks = (cells: Array<number | null>) => {
  const weeks: Array<Array<number | null>> = [];
  for (let index = 0; index < cells.length; index += 7) {
    weeks.push(cells.slice(index, index + 7));
  }
  return weeks;
};

const monthLabel = (date: Date) =>
  new Intl.DateTimeFormat('ko-KR', {
    month: 'long',
    year: 'numeric',
    timeZone: 'Asia/Seoul',
  }).format(date);

const formatDayLabel = (date: Date) =>
  new Intl.DateTimeFormat('ko-KR', {
    month: 'long',
    day: 'numeric',
    weekday: 'long',
    timeZone: 'Asia/Seoul',
  }).format(date);

const normalizeText = (value: unknown) => String(value ?? '').trim().toLowerCase();

const toDate = (value: string | null | undefined) => {
  if (!value) return null;
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? null : date;
};

const formatShortDate = (value: Date) =>
  new Intl.DateTimeFormat('ko-KR', {
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    timeZone: 'Asia/Seoul',
  }).format(value);

const getDisplayRangeForMonth = (startDate: Date, endDate: Date, monthDate: Date) => {
  const monthStart = new Date(monthDate.getFullYear(), monthDate.getMonth(), 1, 0, 0, 0, 0);
  const monthEnd = new Date(monthDate.getFullYear(), monthDate.getMonth() + 1, 0, 23, 59, 59, 999);
  const visibleStart = startDate > monthStart ? startDate : monthStart;
  const visibleEnd = endDate < monthEnd ? endDate : monthEnd;

  if (visibleStart > visibleEnd) return null;

  return {
    day: visibleStart.getDate(),
    endDay: visibleEnd.getDate(),
  };
};

const getEventSegmentsForWeek = (event: CalendarEventRow, weekStartDay: number, weekEndDay: number) => {
  const segmentStart = Math.max(event.day, weekStartDay);
  const segmentEnd = Math.min(event.endDay, weekEndDay);
  if (segmentStart > segmentEnd) return null;
  return {
    left: segmentStart - weekStartDay + 1,
    width: segmentEnd - segmentStart + 1,
    startDay: segmentStart,
    endDay: segmentEnd,
  };
};

const getTone = (seed: string, index: number): CalendarEventTone => {
  const hash = seed.split('').reduce((acc, character) => acc + character.charCodeAt(0), 0) + index;
  return FALLBACK_TONES[Math.abs(hash) % FALLBACK_TONES.length];
};

const buildBusinessGroups = (businesses: BusinessRecord[], programs: ProgramRecord[]) => {
  const programsByBusinessId = programs.reduce<Record<string, ProgramRecord[]>>((accumulator, program) => {
    if (!program.business_id) return accumulator;
    accumulator[program.business_id] = [...(accumulator[program.business_id] ?? []), program];
    return accumulator;
  }, {});

  const groups = businesses
    .map((business) => {
      const businessPrograms = programsByBusinessId[business.id] ?? [];
      return {
        id: business.id,
        label: business.name,
        children: businessPrograms.map((program) => ({
          id: program.id,
          label: program.title?.trim() || '미지정 교육과정',
        })),
      };
    });

  const unlinkedPrograms = programs.filter((program) => !program.business_id);

  if (unlinkedPrograms.length) {
    groups.push({
      id: '__unlinked__',
      label: '미지정 사업',
      children: unlinkedPrograms.map((program) => ({
        id: program.id,
        label: program.title?.trim() || '미지정 교육과정',
      })),
    });
  }

  return groups;
};

const buildTeamOptions = (businesses: BusinessRecord[], managers: BusinessManagerRecord[]) => {
  const managerById = new Map(managers.map((manager) => [manager.id, manager]));
  const teams = businesses
    .flatMap((business) =>
      (business.manager_ids ?? [])
        .map((managerId) => managerById.get(managerId)?.organization?.trim())
        .filter((value): value is string => Boolean(value)),
    )
    .filter(Boolean);

  return Array.from(new Set(teams)).length ? Array.from(new Set(teams)) : FALLBACK_TEAM_OPTIONS;
};

const buildCalendarEvents = (programs: ProgramRecord[], businesses: BusinessRecord[], managers: BusinessManagerRecord[], currentUserId?: string | null) => {
  const businessById = new Map(businesses.map((business) => [business.id, business]));
  const managerById = new Map(managers.map((manager) => [manager.id, manager]));

  return programs.flatMap((program, index) => {
    const business = program.business_id ? businessById.get(program.business_id) ?? null : null;
    const businessName = business?.name?.trim() || '미지정 사업';
    const teamNames =
      business?.manager_ids?.map((managerId) => managerById.get(managerId)?.organization?.trim()).filter((value): value is string => Boolean(value)) ?? [];
    const team = teamNames.length ? Array.from(new Set(teamNames)).join(' · ') : '담당팀 미지정';
    const assignedToMe = Boolean(currentUserId && program.manager_ids?.includes(currentUserId));
    const tone = getTone(program.business_id ?? program.id, index);

    const recruitDates = [toDate(program.pre_recruit_start_date), toDate(program.recruit_start_date), toDate(program.pre_recruit_end_date), toDate(program.recruit_end_date)].filter(
      (value): value is Date => Boolean(value),
    );
    const recruitStart = recruitDates.length ? new Date(Math.min(...recruitDates.map((date) => date.getTime()))) : null;
    const recruitEnd = recruitDates.length ? new Date(Math.max(...recruitDates.map((date) => date.getTime()))) : null;

    const educationStart = toDate(program.start_date);
    const educationEnd = toDate(program.end_date);

    const events: CalendarEvent[] = [];

    if (recruitStart && recruitEnd) {
      events.push({
        id: `${program.id}-recruit`,
        programId: program.id,
        businessId: program.business_id ?? null,
        businessName,
        title: program.title?.trim() || '미지정 교육과정',
        startDate: recruitStart,
        endDate: recruitEnd,
        team,
        status: '모집중',
        kindLabel: '모집 기간',
        assignedToMe,
        tone,
      });
    }

    if (educationStart && educationEnd) {
      events.push({
        id: `${program.id}-education`,
        programId: program.id,
        businessId: program.business_id ?? null,
        businessName,
        title: program.title?.trim() || '미지정 교육과정',
        startDate: educationStart,
        endDate: educationEnd,
        team,
        status: '교육 진행중',
        kindLabel: '교육 기간',
        assignedToMe,
        tone,
      });
    }

    return events;
  });
};

export function CurriculumCalendarPage({ brand, currentUser }: CurriculumCalendarPageProps) {
  const today = useMemo(() => new Date(), []);
  const [activeMonth, setActiveMonth] = useState(() => new Date(today.getFullYear(), today.getMonth(), 1));
  const [focusedDay, setFocusedDay] = useState(today.getDate());
  const [searchQuery, setSearchQuery] = useState('');
  const [showRecruitingOnly, setShowRecruitingOnly] = useState(false);
  const [selectedTeams, setSelectedTeams] = useState<string[]>([]);
  const [selectedBusinessIds, setSelectedBusinessIds] = useState<string[]>([]);
  const [selectedProgramIds, setSelectedProgramIds] = useState<string[]>([]);
  const [openBusinessIds, setOpenBusinessIds] = useState<string[]>([]);
  const [businesses, setBusinesses] = useState<BusinessRecord[]>([]);
  const [programs, setPrograms] = useState<ProgramRecord[]>([]);
  const [managers, setManagers] = useState<BusinessManagerRecord[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

  const normalizedBrand = String(brand ?? '').toUpperCase();

  useEffect(() => {
    let cancelled = false;

    const run = async () => {
      setLoading(true);
      setError(null);

      try {
        const [businessResult, programResult] = await Promise.all([loadBusinessManagementData(), loadProgramsByBrand(normalizedBrand)]);
        if (cancelled) return;

        const filteredBusinesses = (businessResult.businesses ?? []).filter((business) => String(business.brand ?? '').toUpperCase() === normalizedBrand);
        const filteredPrograms = (programResult ?? []).filter((program) => String(program.brand ?? '').toUpperCase() === normalizedBrand);
        setBusinesses(filteredBusinesses);
        setManagers(businessResult.managers ?? []);
        setPrograms(filteredPrograms);
        setOpenBusinessIds([
          ...filteredBusinesses.map((business) => business.id),
          ...(filteredPrograms.some((program) => !program.business_id) ? ['__unlinked__'] : []),
        ]);
      } catch (loadError) {
        if (cancelled) return;
        setBusinesses([]);
        setManagers([]);
        setPrograms([]);
        setError(loadError instanceof Error ? loadError.message : '교육과정 데이터를 불러오지 못했습니다.');
      } finally {
        if (!cancelled) {
          setLoading(false);
        }
      }
    };

    void run();

    return () => {
      cancelled = true;
    };
  }, [normalizedBrand]);

  useEffect(() => {
    setFocusedDay((currentDay) => {
      const daysInMonth = new Date(activeMonth.getFullYear(), activeMonth.getMonth() + 1, 0).getDate();
      return Math.min(currentDay, daysInMonth);
    });
  }, [activeMonth]);

  const gridDays = useMemo(() => getMonthGrid(activeMonth), [activeMonth]);
  const weeks = useMemo(() => chunkIntoWeeks(gridDays), [gridDays]);
  const daysInMonth = useMemo(() => new Date(activeMonth.getFullYear(), activeMonth.getMonth() + 1, 0).getDate(), [activeMonth]);
  const businessGroups = useMemo(() => buildBusinessGroups(businesses, programs), [businesses, programs]);
  const teamOptions = useMemo(() => buildTeamOptions(businesses, managers), [businesses, managers]);

  const visibleEvents = useMemo(() => {
    const baseEvents = buildCalendarEvents(programs, businesses, managers, currentUser?.id ?? null);
    return baseEvents
      .map<CalendarEventRow | null>((event) => {
        const range = getDisplayRangeForMonth(event.startDate, event.endDate, activeMonth);
        if (!range) return null;
        return {
          ...event,
          day: range.day,
          endDay: range.endDay,
        };
      })
      .filter((event): event is CalendarEventRow => Boolean(event))
      .filter((event) => {
        const normalizedQuery = normalizeText(searchQuery);
        const matchesSearch =
          !normalizedQuery ||
          [event.title, event.businessName, event.team, event.status, event.kindLabel, event.assignedToMe ? '내 담당' : '', formatShortDate(event.startDate), formatShortDate(event.endDate)]
            .join(' ')
            .toLowerCase()
            .includes(normalizedQuery);
        const matchesRecruiting = showRecruitingOnly ? event.kindLabel === '모집 기간' : true;
        const matchesTeam = !selectedTeams.length || selectedTeams.includes(event.team);
        const businessFilterKey = event.businessId ?? '__unlinked__';
        const matchesBusiness =
          (!selectedBusinessIds.length && !selectedProgramIds.length) ||
          selectedBusinessIds.includes(businessFilterKey) ||
          selectedProgramIds.includes(event.programId);

        return matchesSearch && matchesRecruiting && matchesTeam && matchesBusiness;
      })
      .sort((left, right) => {
        if (left.day !== right.day) return left.day - right.day;
        if (left.programId !== right.programId) return left.programId.localeCompare(right.programId);
        return left.kindLabel.localeCompare(right.kindLabel);
      });
  }, [activeMonth, businesses, currentUser?.id, managers, programs, searchQuery, selectedBusinessIds, selectedProgramIds, selectedTeams, showRecruitingOnly]);

  const selectedDate = new Date(activeMonth.getFullYear(), activeMonth.getMonth(), focusedDay);
  const selectedDayEvents = visibleEvents.filter((event) => selectedDate >= event.startDate && selectedDate <= event.endDate);
  const totalTracks = businessGroups.length;
  const eventCount = visibleEvents.length;
  const upcomingCount = visibleEvents.filter((event) => event.startDate >= selectedDate).length;
  const currentMonthLabel = monthLabel(activeMonth);

  const shiftMonth = (delta: number) => {
    setActiveMonth((current) => new Date(current.getFullYear(), current.getMonth() + delta, 1));
  };

  const toggleBusiness = (businessId: string) => {
    setSelectedBusinessIds((current) => (current.includes(businessId) ? current.filter((item) => item !== businessId) : [...current, businessId]));
  };

  const toggleProgram = (programId: string) => {
    setSelectedProgramIds((current) => (current.includes(programId) ? current.filter((item) => item !== programId) : [...current, programId]));
  };

  const toggleTeam = (team: string) => {
    setSelectedTeams((current) => (current.includes(team) ? current.filter((item) => item !== team) : [...current, team]));
  };

  const toggleBusinessOpen = (businessId: string) => {
    setOpenBusinessIds((current) => (current.includes(businessId) ? current.filter((item) => item !== businessId) : [...current, businessId]));
  };

  return (
    <section className="calendar-shell" aria-label="교육과정 캘린더">
      <div className="calendar-hero">
        <div className="calendar-hero__copy">
          <div className="calendar-hero__eyebrow">교육과정 관리</div>
          <h1>교육과정 캘린더</h1>
          <p>달력과 필터를 한 화면에 배치해서, 실제 프로그램의 모집과 교육 일정을 빠르게 파악할 수 있습니다.</p>
        </div>

        <div className="calendar-hero__meta">
          <div className="calendar-stat">
            <span>표시 중인 일정</span>
            <strong>{eventCount}개</strong>
          </div>
          <div className="calendar-stat">
            <span>사업 필터</span>
            <strong>{totalTracks}종</strong>
          </div>
          <div className="calendar-stat">
            <span>남은 일정</span>
            <strong>{upcomingCount}개</strong>
          </div>
        </div>
      </div>

      <section className="calendar-filters-panel" aria-label="캘린더 필터">
        <label className="calendar-search-chip" aria-label="교육과정 검색">
          <img src="/assets/search.svg" alt="" aria-hidden="true" className="calendar-search-chip__icon" />
          <input
            type="search"
            value={searchQuery}
            onChange={(event) => setSearchQuery(event.target.value)}
            placeholder="교육과정명, 사업명, 담당팀 검색"
          />
        </label>

        <button
          type="button"
          className={`calendar-switch ${showRecruitingOnly ? 'calendar-switch--active' : ''}`}
          aria-pressed={showRecruitingOnly}
          onClick={() => setShowRecruitingOnly((current) => !current)}
        >
          <span className="calendar-switch__copy">
            <strong>모집현황</strong>
            <small>{showRecruitingOnly ? '모집중만 보기' : '전체 보기'}</small>
          </span>
          <span className="calendar-switch__track" aria-hidden="true">
            <span className="calendar-switch__thumb" />
          </span>
        </button>

        <div className="calendar-filter-group">
          <div className="calendar-filter-group__title">담당팀</div>
          <div className="calendar-filter-chip-row">
            <button
              type="button"
              className={`calendar-filter-chip ${selectedTeams.length === 0 ? 'calendar-filter-chip--active' : ''}`}
              onClick={() => setSelectedTeams([])}
            >
              전체
            </button>
            {teamOptions.map((team) => {
              const isActive = selectedTeams.includes(team);
              return (
                <button
                  key={team}
                  type="button"
                  className={`calendar-filter-chip ${isActive ? 'calendar-filter-chip--active' : ''}`}
                  onClick={() => toggleTeam(team)}
                >
                  {team}
                </button>
              );
            })}
          </div>
        </div>

        <div className="calendar-filter-group">
          <div className="calendar-filter-group__title">사업별</div>
          <div className="calendar-filter-tree">
            {businessGroups.map((group) => {
              const hasChildren = Boolean(group.children.length);
              const open = openBusinessIds.includes(group.id);
              const checked = selectedBusinessIds.includes(group.id);

              return (
                <div key={group.id} className="calendar-filter-tree__group">
                  <div className={`calendar-filter-tree__row ${checked ? 'calendar-filter-tree__row--active' : ''}`}>
                    <label className="calendar-check calendar-check--compact">
                      <input type="checkbox" checked={checked} onChange={() => toggleBusiness(group.id)} />
                      <span>{group.label}</span>
                    </label>
                    {hasChildren ? (
                      <button type="button" className="calendar-filter-tree__toggle" onClick={() => toggleBusinessOpen(group.id)} aria-label={`${group.label} 펼치기`}>
                        {open ? '−' : '+'}
                      </button>
                    ) : null}
                  </div>

                  {hasChildren && open ? (
                    <div className="calendar-filter-tree__children">
                      {group.children.map((child) => {
                        const childChecked = selectedProgramIds.includes(child.id);
                        return (
                          <label key={child.id} className="calendar-check calendar-check--nested">
                            <input type="checkbox" checked={childChecked} onChange={() => toggleProgram(child.id)} />
                            <span>{child.label}</span>
                          </label>
                        );
                      })}
                    </div>
                  ) : null}
                </div>
              );
            })}
          </div>
        </div>

        <button
          type="button"
          className="calendar-reset"
          onClick={() => {
            setSearchQuery('');
            setShowRecruitingOnly(false);
            setSelectedTeams([]);
            setSelectedBusinessIds([]);
            setSelectedProgramIds([]);
            setOpenBusinessIds(businessGroups.map((group) => group.id));
          }}
        >
          필터 초기화
        </button>
      </section>

      <div className="calendar-grid">
        <section className="calendar-board" aria-label="월간 일정">
          <div className="calendar-board__header">
            <div>
              <div className="calendar-board__eyebrow">이번 달</div>
              <h2>{currentMonthLabel}</h2>
            </div>
            <div className="calendar-board__legend">
              <span className="calendar-pill calendar-pill--blue">모집 기간</span>
              <span className="calendar-pill calendar-pill--green">교육 기간</span>
            </div>
          </div>

          <div className="calendar-panel__nav calendar-panel__nav--inline" aria-label="월 이동">
            <button type="button" aria-label="이전 달 보기" onClick={() => shiftMonth(-1)}>
              <img src="/assets/arrow-left.svg" alt="" aria-hidden="true" className="calendar-panel__nav-icon" />
            </button>
            <button type="button" aria-label="다음 달 보기" onClick={() => shiftMonth(1)}>
              <img src="/assets/arrow-right.svg" alt="" aria-hidden="true" className="calendar-panel__nav-icon" />
            </button>
          </div>

          <div className="calendar-month-grid" role="grid" aria-label="월간 일정 그리드">
            <div className="calendar-month-grid__weekdays" aria-hidden="true">
              {WEEKDAYS.map((weekday) => (
                <span key={weekday}>{weekday}</span>
              ))}
            </div>

            <div className="calendar-month-grid__weeks">
              {weeks.map((week, weekIndex) => {
                const weekStartDay = week.find((day) => day !== null) ?? 1;
                const weekEndDay = [...week].reverse().find((day) => day !== null) ?? weekStartDay;
                const weekEvents = visibleEvents
                  .map((event) => {
                    const segment = getEventSegmentsForWeek(event, weekStartDay, weekEndDay);
                    return segment ? { event, segment } : null;
                  })
                  .filter((item): item is { event: CalendarEventRow; segment: { left: number; width: number; startDay: number; endDay: number } } => Boolean(item));

                return (
                  <div key={`week-${weekIndex}`} className="calendar-month-grid__week" role="row">
                    <div className="calendar-month-grid__cells">
                      {week.map((day, index) => {
                        const isToday = day === today.getDate() && activeMonth.getFullYear() === today.getFullYear() && activeMonth.getMonth() === today.getMonth();
                        const isSelected = day === focusedDay;
                        const hasEvent = day ? visibleEvents.some((event) => day >= event.day && day <= event.endDay) : false;

                        return (
                          <button
                            key={`${day ?? 'empty'}-${weekIndex}-${index}`}
                            type="button"
                            className={`calendar-month-grid__cell ${day ? '' : 'calendar-month-grid__cell--empty'} ${isToday ? 'calendar-month-grid__cell--today' : ''} ${
                              isSelected ? 'calendar-month-grid__cell--selected' : ''
                            }`}
                            onClick={() => day && setFocusedDay(day)}
                            disabled={!day}
                            aria-label={day ? `${day}일` : '빈 칸'}
                          >
                            <span className="calendar-month-grid__day-number">{day ?? ''}</span>
                            {hasEvent ? <span className="calendar-month-grid__dot" aria-hidden="true" /> : null}
                          </button>
                        );
                      })}
                    </div>

                    <div className="calendar-month-grid__bars">
                      {weekEvents.map(({ event, segment }, index) => (
                        <button
                          key={`${event.id}-${weekIndex}-${segment.startDay}-${segment.endDay}-${index}`}
                          type="button"
                          className={`calendar-month-grid__bar ${toneAccent[event.tone]}`}
                          style={{
                            gridColumn: `${segment.left} / span ${segment.width}`,
                          }}
                          onClick={() => setFocusedDay(segment.startDay)}
                          aria-label={`${event.title} ${segment.startDay}일부터 ${segment.endDay}일`}
                        >
                          <span className={`calendar-pill ${toneLabel[event.tone]}`}>{event.businessName}</span>
                          <strong>{event.title}</strong>
                          <small>
                            {event.kindLabel} · {event.status}
                          </small>
                        </button>
                      ))}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        </section>

        <aside className="calendar-focus" aria-label="선택된 날짜 상세">
          <div className="calendar-focus__header">
            <div className="calendar-board__eyebrow">선택된 날짜</div>
            <h2>{focusedDay}일 일정</h2>
          </div>

          <div className="calendar-focus__empty">
            {loading ? (
              <>
                <strong>교육과정 데이터를 불러오는 중입니다.</strong>
                <p>실제 programs 테이블과 businesses 테이블을 조회하고 있어요.</p>
              </>
            ) : error ? (
              <>
                <strong>데이터를 불러오지 못했습니다.</strong>
                <p>{error}</p>
              </>
            ) : selectedDayEvents.length ? (
              selectedDayEvents.map((event) => (
                <div className="calendar-focus__item" key={event.id}>
                  <div className="calendar-focus__item-badges">
                    <span className={`calendar-pill ${toneLabel[event.tone]}`}>{event.businessName}</span>
                    <span className={`calendar-card__status ${event.status === '모집중' ? 'calendar-card__status--recruiting' : 'calendar-card__status--ongoing'}`}>
                      {event.status}
                    </span>
                  </div>
                  <strong>{event.title}</strong>
                  <p>
                    {formatDayLabel(event.startDate)} ~ {formatDayLabel(event.endDate)} · {event.kindLabel} · {event.team}
                  </p>
                  {event.assignedToMe ? <span className="calendar-pill calendar-pill--green">내 담당</span> : null}
                </div>
              ))
            ) : (
              <>
                <strong>{focusedDay}일에는 등록된 일정이 없습니다.</strong>
                <p>필터를 바꾸거나 다른 날짜를 눌러보면 실제 교육과정 일정을 바로 확인할 수 있어요.</p>
              </>
            )}
          </div>

          <div className="calendar-focus__summary">
            <div className="calendar-focus__summary-item">
              <span>모집현황</span>
              <strong>{showRecruitingOnly ? '모집중만 보기' : '전체 보기'}</strong>
            </div>
            <div className="calendar-focus__summary-item">
              <span>선택된 사업</span>
              <strong>{selectedBusinessIds.length + selectedProgramIds.length}개</strong>
            </div>
            <div className="calendar-focus__summary-item">
              <span>담당팀</span>
              <strong>{selectedTeams.length ? `${selectedTeams.length}개` : '전체'}</strong>
            </div>
          </div>
        </aside>
      </div>
    </section>
  );
}

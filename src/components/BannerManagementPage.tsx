import { useEffect, useMemo, useState } from 'react';

import { getSupabaseClient, isSupabaseConfigured } from '../lib/supabase';

type CurrentUserLike = {
  name?: string | null;
  organization?: string | null;
};

type BannerSettingRecord = {
  id: string;
  brand: string;
  type: string;
  pc_width: number | null;
  pc_height: number | null;
  mo_width: number | null;
  mo_height: number | null;
  created_at: string | null;
  updated_at: string | null;
  pc_max_width: number | null;
  mo_max_width: number | null;
};

type BannerRecord = {
  id: string;
  created_at: string | null;
  title: string | null;
  subtitle: string | null;
  image_url: string | null;
  mobile_image_url: string | null;
  link: string | null;
  brand: string;
  title_mobile: string | null;
  is_draft: boolean;
  is_hidden: boolean;
  type: string;
  display_start_at: string | null;
  display_end_at: string | null;
  view_count: number;
  updated_at: string | null;
  author_name: string | null;
  author_team: string | null;
  bottom_text: string | null;
  image_only: boolean;
  is_always_visible: boolean;
  content: Record<string, unknown> | null;
  is_archived: boolean;
  linked_program_id: string | null;
};

type ProgramRecord = {
  id: string;
  title: string | null;
  business_id: string | null;
  is_archived?: boolean | null;
};

type BannerSettingDraft = BannerSettingRecord;
type BannerListFilter = 'all' | 'visible';

type BannerCourseGroup = {
  id: string;
  label: string;
  programs: Array<{
    id: string;
    label: string;
  }>;
};

type BannerContentDraft = {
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

type BannerRegisterDraft = {
  linkedProgramId: string;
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
  pcContent: BannerContentDraft;
  moContent: BannerContentDraft;
  activeContentTab: 'pc' | 'mo';
};

type BannerMoreMenuState = {
  id: string;
  x?: number;
  y?: number;
} | null;

type BannerManagementPageProps = {
  workspace: '스팩' | '인사';
  currentUser: CurrentUserLike | null;
};

const MOCK_SETTINGS: BannerSettingRecord[] = [
  {
    id: 'banner-setting-1',
    brand: 'SNIPERFACTORY',
    type: 'main_top',
    pc_width: 1440,
    pc_height: 360,
    mo_width: 720,
    mo_height: 420,
    created_at: '2026-07-01T00:00:00.000Z',
    updated_at: '2026-07-01T00:00:00.000Z',
    pc_max_width: 1440,
    mo_max_width: 720,
  },
  {
    id: 'banner-setting-2',
    brand: 'SNIPERFACTORY',
    type: 'sub_top',
    pc_width: 1200,
    pc_height: 240,
    mo_width: 720,
    mo_height: 280,
    created_at: '2026-07-01T00:00:00.000Z',
    updated_at: '2026-07-01T00:00:00.000Z',
    pc_max_width: 1200,
    mo_max_width: 720,
  },
  {
    id: 'banner-setting-3',
    brand: 'INSIDEOUT',
    type: 'main_top',
    pc_width: 1440,
    pc_height: 360,
    mo_width: 720,
    mo_height: 420,
    created_at: '2026-07-01T00:00:00.000Z',
    updated_at: '2026-07-01T00:00:00.000Z',
    pc_max_width: 1440,
    mo_max_width: 720,
  },
];

const MOCK_BANNERS: BannerRecord[] = [
  {
    id: 'banner-1',
    created_at: '2026-07-03T03:00:00.000Z',
    title: '경영 · 사무 인턴형 프로그램 2기 모집중!',
    subtitle: '지금 신청하고 커리어를 시작하세요',
    image_url: '/assets/share.svg',
    mobile_image_url: '/assets/share.svg',
    link: 'https://example.com',
    brand: 'SNIPERFACTORY',
    title_mobile: '경영 · 사무 인턴십 사전모집중!',
    is_draft: false,
    is_hidden: false,
    type: 'main_top',
    display_start_at: '2026-07-01 09:00',
    display_end_at: '2026-07-31 23:59',
    view_count: 1432,
    updated_at: '2026-07-03T03:00:00.000Z',
    author_name: '오민진',
    author_team: '교육마케팅팀',
    bottom_text: '지금 바로 신청 가능한 배너입니다.',
    image_only: false,
    is_always_visible: false,
    content: {
      bgColor: '#030712',
      btnText: '지금 신청하러 가기',
      topText: '문과 친구들 지금 이거 놓치면 안돼',
      titleText: '경영 · 사무 인턴형 프로그램 2기 모집중!',
      btnBgColor: '#ffffff',
      btnEnabled: true,
      btnTextColor: '#12a1ff',
      topTextAlign: 'left',
      topTextColor: '#ffffff',
      topTextMobile: '문과 친구들 지금 이거 놓치면 안돼!',
      titleTextAlign: 'left',
      titleTextColor: '#ffffff',
      bottomTextAlign: 'left',
      bottomTextColor: '#ffffff',
      titleTextMobile: '경영 · 사무 인턴십 사전모집중!',
      topTextAlignMobile: 'left',
      topTextColorMobile: '#ffffff',
      titleTextAlignMobile: 'left',
      titleTextColorMobile: '#ffffff',
      bottomTextAlignMobile: 'left',
      bottomTextColorMobile: '#ffffff',
    },
    is_archived: false,
    linked_program_id: 'program-1',
  },
  {
    id: 'banner-2',
    created_at: '2026-07-02T03:00:00.000Z',
    title: 'UXUI 인턴형 프로그램 안내',
    subtitle: '배너 예시입니다',
    image_url: '/assets/share.svg',
    mobile_image_url: '/assets/share.svg',
    link: 'https://example.com/banner-2',
    brand: 'INSIDEOUT',
    title_mobile: 'UXUI 인턴형 프로그램',
    is_draft: true,
    is_hidden: false,
    type: 'main_top',
    display_start_at: null,
    display_end_at: null,
    view_count: 104,
    updated_at: '2026-07-02T03:00:00.000Z',
    author_name: '오민진',
    author_team: '교육마케팅팀',
    bottom_text: null,
    image_only: true,
    is_always_visible: true,
    content: null,
    is_archived: false,
    linked_program_id: null,
  },
];

const formatDateText = (value?: string | null) => {
  if (!value) return '-';
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return value;
  return date.toLocaleString('ko-KR', {
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
  });
};

const getBrandValue = (workspace: '스팩' | '인사') => (workspace === '인사' ? 'INSIDEOUT' : 'SNIPERFACTORY');

const formatSize = (width: number | null, height: number | null, maxWidth: number | null) =>
  [width ? `${width}px` : '-', height ? `${height}px` : '-', maxWidth ? `최대 ${maxWidth}px` : ''].filter(Boolean).join(' / ');

const BANNER_TYPE_LABELS: Record<string, string> = {
  main_inline: '메인페이지 중간 배너',
  band_top: '상단 띠배너',
  hrd: '중소기업 인재키움 상단 배너',
  main_top: '메인페이지 상단 배너',
  main_bottom: '메인페이지 하단 배너',
  login: '로그인 화면 홍보 배너',
};

const BANNER_TYPE_OPTIONS = Object.entries(BANNER_TYPE_LABELS).map(([value, label]) => ({ value, label }));

const getBannerTypeLabel = (value: string | null | undefined) => {
  if (!value) return '-';
  return BANNER_TYPE_LABELS[value] ?? value;
};

const createDefaultBannerContentDraft = (): BannerContentDraft => ({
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

const createDefaultBannerRegisterDraft = (): BannerRegisterDraft => ({
  linkedProgramId: '',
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
  pcContent: createDefaultBannerContentDraft(),
  moContent: createDefaultBannerContentDraft(),
  activeContentTab: 'pc',
});

const createUuid = () => (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function' ? crypto.randomUUID() : `${Date.now()}-${Math.random().toString(36).slice(2, 10)}`);

const mergeDateAndTime = (date: string, time: string) => (date ? `${date}T${time || '00:00'}` : '');

const formatReadableDateRange = (startDate: string, startTime: string, endDate: string, endTime: string) => {
  if (!startDate && !endDate) return '-';
  return `${startDate || '-'} ${startTime || '00:00'} ~ ${endDate || '-'} ${endTime || '23:59'}`;
};

const parseBannerDateTime = (value: string | null | undefined) => {
  if (!value) return null;
  const normalized = value.includes('T') ? value : value.replace(' ', 'T');
  const parsed = new Date(normalized);
  return Number.isNaN(parsed.getTime()) ? null : parsed;
};

const isExpiredBanner = (banner: Pick<BannerRecord, 'display_end_at' | 'is_always_visible'>) => {
  if (banner.is_always_visible) return false;
  const endAt = parseBannerDateTime(banner.display_end_at);
  if (!endAt) return false;
  return endAt.getTime() < Date.now();
};

export function BannerManagementPage({ workspace, currentUser }: BannerManagementPageProps) {
  const brand = getBrandValue(workspace);
  const [settings, setSettings] = useState<BannerSettingRecord[]>(MOCK_SETTINGS.filter((item) => item.brand === brand));
  const [banners, setBanners] = useState<BannerRecord[]>(MOCK_BANNERS.filter((item) => item.brand === brand));
  const [programs, setPrograms] = useState<ProgramRecord[]>([]);
  const [bannerCourseGroups, setBannerCourseGroups] = useState<BannerCourseGroup[]>([]);
  const [isLoading, setIsLoading] = useState(true);
  const [isSettingsDialogOpen, setIsSettingsDialogOpen] = useState(false);
  const [settingDrafts, setSettingDrafts] = useState<BannerSettingDraft[]>([]);
  const [settingsSaveError, setSettingsSaveError] = useState<string | null>(null);
  const [isSavingSettings, setIsSavingSettings] = useState(false);
  const [isBannerRegisterDialogOpen, setIsBannerRegisterDialogOpen] = useState(false);
  const [editingBannerId, setEditingBannerId] = useState<string | null>(null);
  const [bannerRegisterDraft, setBannerRegisterDraft] = useState<BannerRegisterDraft>(createDefaultBannerRegisterDraft());
  const [bannerRegisterError, setBannerRegisterError] = useState<string | null>(null);
  const [isSavingBanner, setIsSavingBanner] = useState(false);
  const [bannerRegisterBusinessId, setBannerRegisterBusinessId] = useState<string | null>(null);
  const [bannerRegisterCourseQuery, setBannerRegisterCourseQuery] = useState('');
  const [selectedBannerType, setSelectedBannerType] = useState<string>('all');
  const [selectedBannerListFilter, setSelectedBannerListFilter] = useState<BannerListFilter>('all');
  const [selectedBannerIds, setSelectedBannerIds] = useState<string[]>([]);
  const [bannerMoreMenu, setBannerMoreMenu] = useState<BannerMoreMenuState>(null);
  const [activeSettingId, setActiveSettingId] = useState<string | null>(null);
  const [bannerActionError, setBannerActionError] = useState<string | null>(null);
  const visibleBanners = banners.filter((banner) => !banner.is_hidden && !banner.is_draft);
  const draftBanners = banners.filter((banner) => banner.is_draft);
  const bannerTypeOptions = useMemo(
    () =>
      Array.from(new Set([...settings.map((setting) => setting.type), ...banners.map((banner) => banner.type)])).sort((left, right) =>
        getBannerTypeLabel(left).localeCompare(getBannerTypeLabel(right), 'ko-KR'),
      ),
    [banners, settings],
  );
  const bannerTypeCounts = useMemo(() => {
    const counts = new Map<string, { total: number; visible: number }>();
    for (const banner of banners) {
      const entry = counts.get(banner.type) ?? { total: 0, visible: 0 };
      entry.total += 1;
      if (!banner.is_hidden && !banner.is_draft) entry.visible += 1;
      counts.set(banner.type, entry);
    }
    return counts;
  }, [banners]);
  const filteredBanners = useMemo(
    () =>
      banners
        .filter((banner) => selectedBannerType === 'all' || banner.type === selectedBannerType)
        .filter((banner) => (selectedBannerListFilter === 'visible' ? !banner.is_hidden && !banner.is_draft : true))
        .sort((left, right) => new Date(right.created_at ?? '').getTime() - new Date(left.created_at ?? '').getTime()),
    [banners, selectedBannerListFilter, selectedBannerType],
  );

  useEffect(() => {
    let cancelled = false;

    const run = async () => {
      setIsLoading(true);
      try {
        if (!isSupabaseConfigured) {
          setSettings(MOCK_SETTINGS.filter((item) => item.brand === brand));
          setBanners(MOCK_BANNERS.filter((item) => item.brand === brand));
          setPrograms([
            { id: 'program-1', title: '경영 · 사무 인턴형 프로그램 2기', business_id: 'fallback-sf-1', is_archived: false },
            { id: 'program-2', title: 'UXUI 인턴형 프로그램 9기', business_id: 'fallback-sf-1', is_archived: false },
          ]);
          setBannerCourseGroups([
            {
              id: 'fallback-sf-1',
              label: '스팩 사업 A',
              programs: [
                { id: 'program-1', label: '경영 · 사무 인턴형 프로그램 2기' },
                { id: 'program-2', label: 'UXUI 인턴형 프로그램 9기' },
              ],
            },
          ]);
          return;
        }

        const client = getSupabaseClient();
        const [
          { data: settingData, error: settingError },
          { data: bannerData, error: bannerError },
          { data: programData, error: programError },
          { data: businessData, error: businessError },
        ] = await Promise.all([
          client.from('banner_settings').select('id,brand,type,pc_width,pc_height,mo_width,mo_height,created_at,updated_at,pc_max_width,mo_max_width').eq('brand', brand).order('created_at', { ascending: true }),
          client
            .from('banners')
            .select(
              'id,created_at,title,subtitle,image_url,mobile_image_url,link,brand,title_mobile,is_draft,is_hidden,type,display_start_at,display_end_at,view_count,updated_at,author_name,author_team,bottom_text,image_only,is_always_visible,content,is_archived,linked_program_id',
            )
            .eq('brand', brand)
            .eq('is_archived', false)
            .order('created_at', { ascending: false }),
          client.from('programs').select('id,title,business_id,is_archived').eq('brand', brand).order('created_at', { ascending: false }),
          client.from('businesses').select('id,name,brand,created_at').eq('brand', brand).order('created_at', { ascending: false }),
        ]);

        if (cancelled) return;
        if (settingError) throw settingError;
        if (bannerError) throw bannerError;
        if (programError) throw programError;
        if (businessError) throw businessError;

        setSettings((settingData as BannerSettingRecord[] | null) ?? []);
        setBanners((bannerData as BannerRecord[] | null) ?? []);
        setPrograms((programData as ProgramRecord[] | null) ?? []);
        const businesses = (businessData as Array<{ id: string; name: string | null }> | null) ?? [];
        const nextGroups = businesses.map<BannerCourseGroup>((business) => ({
          id: business.id,
          label: business.name?.trim() || '미지정 사업',
          programs: ((programData as ProgramRecord[] | null) ?? [])
            .filter((program) => program.business_id === business.id && program.is_archived !== true)
            .map((program) => ({ id: program.id, label: program.title?.trim() || '제목 없음' })),
        }));
        setBannerCourseGroups(nextGroups);
      } catch {
        if (!cancelled) {
          setSettings(MOCK_SETTINGS.filter((item) => item.brand === brand));
          setBanners(MOCK_BANNERS.filter((item) => item.brand === brand));
          setPrograms([
            { id: 'program-1', title: '경영 · 사무 인턴형 프로그램 2기', business_id: 'fallback-sf-1', is_archived: false },
            { id: 'program-2', title: 'UXUI 인턴형 프로그램 9기', business_id: 'fallback-sf-1', is_archived: false },
          ]);
          setBannerCourseGroups([
            {
              id: 'fallback-sf-1',
              label: '스팩 사업 A',
              programs: [
                { id: 'program-1', label: '경영 · 사무 인턴형 프로그램 2기' },
                { id: 'program-2', label: 'UXUI 인턴형 프로그램 9기' },
              ],
            },
          ]);
        }
      } finally {
        if (!cancelled) setIsLoading(false);
      }
    };

    void run();
    return () => {
      cancelled = true;
    };
  }, [brand]);

  const programTitleById = useMemo(
    () => new Map(programs.map((program) => [program.id, program.title ?? '-'])),
    [programs],
  );

  const programById = useMemo(() => new Map(programs.map((program) => [program.id, program])), [programs]);
  const selectedBannerRegisterBusiness = useMemo(
    () => bannerCourseGroups.find((group) => group.id === bannerRegisterBusinessId) ?? bannerCourseGroups[0] ?? null,
    [bannerCourseGroups, bannerRegisterBusinessId],
  );
  const bannerRegisterCourseOptions = useMemo(() => {
    const normalizedQuery = bannerRegisterCourseQuery.trim().toLowerCase();
    if (!selectedBannerRegisterBusiness) return [];

    return selectedBannerRegisterBusiness.programs.filter((program) => !normalizedQuery || program.label.toLowerCase().includes(normalizedQuery));
  }, [bannerRegisterCourseQuery, selectedBannerRegisterBusiness]);
  const selectedBannerRegisterProgram = bannerRegisterDraft.linkedProgramId ? programById.get(bannerRegisterDraft.linkedProgramId) ?? null : null;
  const bannerRegisterActiveContent = bannerRegisterDraft.activeContentTab === 'pc' ? bannerRegisterDraft.pcContent : bannerRegisterDraft.moContent;
  const editingBanner = editingBannerId ? banners.find((banner) => banner.id === editingBannerId) ?? null : null;

  const openSettingsDialog = () => {
    const nextDrafts = settings.map((setting) => ({ ...setting }));
    setSettingDrafts(nextDrafts);
    setActiveSettingId(nextDrafts[0]?.id ?? null);
    setSettingsSaveError(null);
    setIsSettingsDialogOpen(true);
  };

  const closeBannerMoreMenu = () => setBannerMoreMenu(null);

  const toggleBannerSelection = (bannerId: string) => {
    setSelectedBannerIds((current) => (current.includes(bannerId) ? current.filter((id) => id !== bannerId) : [...current, bannerId]));
  };

  const toggleAllVisibleBannerSelection = (checked: boolean) => {
    setSelectedBannerIds(checked ? filteredBanners.map((banner) => banner.id) : []);
  };

  const duplicateBanner = async (bannerId: string) => {
    const source = banners.find((item) => item.id === bannerId);
    if (!source) return;

    const duplicate: BannerRecord = {
      ...source,
      id: typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function' ? crypto.randomUUID() : `banner-${Date.now()}`,
      title: source.title ? `${source.title} 복제본` : '복제된 배너',
      is_draft: true,
      view_count: 0,
      updated_at: new Date().toISOString(),
      created_at: new Date().toISOString(),
    };

    if (isSupabaseConfigured) {
      const client = getSupabaseClient();
      const { error } = await client.from('banners').insert(duplicate);
      if (error) throw error;
    }

    setBanners((current) => [duplicate, ...current]);
    setBannerMoreMenu(null);
  };

  const deleteBanner = async (bannerId: string) => {
    if (isSupabaseConfigured) {
      const client = getSupabaseClient();
      const { error } = await client.from('banners').delete().eq('id', bannerId);
      if (error) throw error;
    }
    setBanners((current) => current.filter((item) => item.id !== bannerId));
    setSelectedBannerIds((current) => current.filter((id) => id !== bannerId));
    setBannerMoreMenu(null);
  };

  const toggleBannerVisibility = async (bannerId: string) => {
    const target = banners.find((item) => item.id === bannerId);
    if (!target) return;
    const nextHidden = !target.is_hidden;
    if (!nextHidden && isExpiredBanner(target)) {
      setBannerActionError('노출 기간이 끝난 배너입니다.');
      return;
    }
    setBannerActionError(null);
    if (isSupabaseConfigured) {
      const client = getSupabaseClient();
      const { error } = await client
        .from('banners')
        .upsert(
          {
            ...target,
            is_hidden: nextHidden,
            updated_at: new Date().toISOString(),
          },
          { onConflict: 'id' },
        );
      if (error) throw error;
    }
    setBanners((current) => current.map((item) => (item.id === bannerId ? { ...item, is_hidden: nextHidden, updated_at: new Date().toISOString() } : item)));
  };

  const openBannerRegisterDialog = () => {
    const nextDraft = createDefaultBannerRegisterDraft();
    setBannerRegisterDraft(nextDraft);
    setEditingBannerId(null);
    setBannerRegisterBusinessId(bannerCourseGroups[0]?.id ?? null);
    setBannerRegisterCourseQuery('');
    setBannerRegisterError(null);
    setIsBannerRegisterDialogOpen(true);
  };

  const openBannerEditDialog = (bannerId: string) => {
    const target = banners.find((banner) => banner.id === bannerId);
    if (!target) return;

    const content = target.content ?? {};
    const pcContent = {
      ...createDefaultBannerContentDraft(),
      ...(typeof content.pc === 'object' && content.pc ? (content.pc as Partial<BannerContentDraft>) : {}),
    };
    const moContent = {
      ...createDefaultBannerContentDraft(),
      ...(typeof content.mo === 'object' && content.mo ? (content.mo as Partial<BannerContentDraft>) : {}),
    };
    const displayTargets = typeof content.displayTargets === 'object' && content.displayTargets ? (content.displayTargets as { pc?: boolean; mo?: boolean }) : {};
    const nextDraft: BannerRegisterDraft = {
      linkedProgramId: target.linked_program_id ?? String(content.linkedProgramId ?? ''),
      title: target.title ?? '',
      type: target.type,
      isHidden: target.is_hidden,
      isAlwaysVisible: target.is_always_visible,
      displayStartDate: target.display_start_at ? target.display_start_at.slice(0, 10) : '',
      displayStartTime: target.display_start_at ? target.display_start_at.slice(11, 16) : '00:00',
      displayEndDate: target.display_end_at ? target.display_end_at.slice(0, 10) : '',
      displayEndTime: target.display_end_at ? target.display_end_at.slice(11, 16) : '23:59',
      pcEnabled: displayTargets.pc ?? true,
      moEnabled: displayTargets.mo ?? true,
      link: target.link ?? '',
      pcImage: target.image_url ?? '',
      moImage: target.mobile_image_url ?? '',
      imageOnly: target.image_only,
      pcContent,
      moContent,
      activeContentTab: 'pc',
    };

    setBannerRegisterDraft(nextDraft);
    setEditingBannerId(target.id);
    setBannerRegisterBusinessId(
      bannerCourseGroups.find((group) => group.programs.some((program) => program.id === nextDraft.linkedProgramId))?.id ?? bannerCourseGroups[0]?.id ?? null,
    );
    setBannerRegisterCourseQuery('');
    setBannerRegisterError(null);
    setIsBannerRegisterDialogOpen(true);
    setBannerMoreMenu(null);
  };

  const updateBannerRegisterDraft = <K extends keyof BannerRegisterDraft>(key: K, value: BannerRegisterDraft[K]) => {
    setBannerRegisterDraft((current) => ({ ...current, [key]: value }));
  };

  const updateBannerContentDraft = (tab: 'pc' | 'mo', key: keyof BannerContentDraft, value: BannerContentDraft[keyof BannerContentDraft]) => {
    setBannerRegisterDraft((current) => {
      const draftKey = tab === 'pc' ? 'pcContent' : 'moContent';
      return {
        ...current,
        [draftKey]: {
          ...current[draftKey],
          [key]: value,
        },
      };
    });
  };

  const setBannerRegisterImage = async (tab: 'pc' | 'mo', file: File | null) => {
    if (!file) {
      updateBannerRegisterDraft(tab === 'pc' ? 'pcImage' : 'moImage', '');
      return;
    }

    const reader = new FileReader();
    reader.onload = () => {
      updateBannerRegisterDraft(tab === 'pc' ? 'pcImage' : 'moImage', String(reader.result ?? ''));
    };
    reader.readAsDataURL(file);
  };

  const selectBannerRegisterBusiness = (businessId: string) => {
    setBannerRegisterBusinessId(businessId);
    const selectedBusiness = bannerCourseGroups.find((group) => group.id === businessId) ?? null;
    const currentSelectedProgram = selectedBusiness?.programs.find((program) => program.id === bannerRegisterDraft.linkedProgramId) ?? null;
    if (!currentSelectedProgram) {
      updateBannerRegisterDraft('linkedProgramId', '');
    }
  };

  const handleSaveBanner = async () => {
    setBannerRegisterError(null);
    setBannerActionError(null);
    setIsSavingBanner(true);

    try {
      if (!bannerRegisterDraft.title.trim()) {
        throw new Error('배너 제목을 입력해 주세요.');
      }
      if (!bannerRegisterDraft.linkedProgramId) {
        throw new Error('연결 교육과정을 선택해 주세요.');
      }
      if (!bannerRegisterDraft.type.trim()) {
        throw new Error('배너 위치를 선택해 주세요.');
      }
      if (!bannerRegisterDraft.isAlwaysVisible && (!bannerRegisterDraft.displayStartDate || !bannerRegisterDraft.displayEndDate)) {
        throw new Error('노출 기간을 선택해 주세요.');
      }
      if (!bannerRegisterDraft.pcEnabled && !bannerRegisterDraft.moEnabled) {
        throw new Error('노출환경은 PC 또는 MO 중 하나 이상 선택해 주세요.');
      }

      const selectedProgram = programs.find((program) => program.id === bannerRegisterDraft.linkedProgramId) ?? null;
      const activeContent = bannerRegisterDraft.activeContentTab === 'pc' ? bannerRegisterDraft.pcContent : bannerRegisterDraft.moContent;
      const now = new Date().toISOString();
      const bannerId = editingBannerId ?? createUuid();
      const nextBanner: BannerRecord = {
        id: bannerId,
        created_at: editingBanner?.created_at ?? now,
        title: bannerRegisterDraft.title.trim(),
        subtitle: null,
        image_url: bannerRegisterDraft.pcImage || null,
        mobile_image_url: bannerRegisterDraft.moImage || null,
        link: bannerRegisterDraft.link.trim() || null,
        brand,
        title_mobile: bannerRegisterDraft.title.trim(),
        is_draft: false,
        is_hidden: bannerRegisterDraft.isHidden,
        type: bannerRegisterDraft.type,
        display_start_at: bannerRegisterDraft.isAlwaysVisible
          ? null
          : mergeDateAndTime(bannerRegisterDraft.displayStartDate, bannerRegisterDraft.displayStartTime),
        display_end_at: bannerRegisterDraft.isAlwaysVisible
          ? null
          : mergeDateAndTime(bannerRegisterDraft.displayEndDate, bannerRegisterDraft.displayEndTime),
        view_count: editingBanner?.view_count ?? 0,
        updated_at: now,
        author_name: currentUser?.name ?? null,
        author_team: currentUser?.organization ?? null,
        bottom_text: activeContent.bottomText.trim() || null,
        image_only: bannerRegisterDraft.imageOnly,
        is_always_visible: bannerRegisterDraft.isAlwaysVisible,
        content: {
          displayTargets: { pc: bannerRegisterDraft.pcEnabled, mo: bannerRegisterDraft.moEnabled },
          linkedProgramId: bannerRegisterDraft.linkedProgramId,
          linkedProgramTitle: selectedProgram?.title ?? null,
          pc: bannerRegisterDraft.pcContent,
          mo: bannerRegisterDraft.moContent,
        },
        is_archived: false,
        linked_program_id: bannerRegisterDraft.linkedProgramId,
      };

      if (!nextBanner.is_hidden && isExpiredBanner(nextBanner)) {
        throw new Error('노출 기간이 끝난 배너입니다.');
      }

      if (isSupabaseConfigured) {
        const client = getSupabaseClient();
        const mutation = client.from('banners').upsert(nextBanner, { onConflict: 'id' });
        const { error } = await mutation;
        if (error) throw error;
      }

      setBanners((current) => (editingBannerId ? current.map((item) => (item.id === editingBannerId ? nextBanner : item)) : [nextBanner, ...current]));
      setIsBannerRegisterDialogOpen(false);
      setEditingBannerId(null);
    } catch (error) {
      setBannerRegisterError(error instanceof Error ? error.message : '배너를 등록하지 못했습니다.');
    } finally {
      setIsSavingBanner(false);
    }
  };

  const updateSettingDraft = (settingId: string, key: keyof BannerSettingDraft, value: string) => {
    setSettingDrafts((current) =>
      current.map((setting) => {
        if (setting.id !== settingId) return setting;
        if (key === 'type') {
          return { ...setting, type: value };
        }
        const numericValue = value.trim() === '' ? null : Number(value);
        return { ...setting, [key]: Number.isNaN(numericValue as number) ? null : numericValue } as BannerSettingDraft;
      }),
    );
  };

  const handleSaveSettings = async () => {
    setIsSavingSettings(true);
    setSettingsSaveError(null);
    try {
      if (isSupabaseConfigured) {
        const client = getSupabaseClient();
        await Promise.all(
          settingDrafts.map((setting) =>
            client
              .from('banner_settings')
              .upsert({
                id: setting.id,
                brand: setting.brand,
                type: setting.type,
                pc_width: setting.pc_width,
                pc_height: setting.pc_height,
                mo_width: setting.mo_width,
                mo_height: setting.mo_height,
                pc_max_width: setting.pc_max_width,
                mo_max_width: setting.mo_max_width,
                updated_at: new Date().toISOString(),
              }),
          ),
        );
      }
      setSettings(settingDrafts);
      setIsSettingsDialogOpen(false);
    } catch (error) {
      setSettingsSaveError(error instanceof Error ? error.message : '배너 위치 설정을 저장하지 못했습니다.');
    } finally {
      setIsSavingSettings(false);
    }
  };

  const activeSettingDraft = settingDrafts.find((setting) => setting.id === activeSettingId) ?? settingDrafts[0] ?? null;

  return (
    <section className="banner-page">
      <div className="banner-page__header">
        <div>
          <h1 className="banner-page__title">배너</h1>
          <p className="banner-page__subtitle">배너 위치와 배너 목록을 브랜드별로 확인합니다.</p>
        </div>
        <div className="banner-page__header-actions">
          <div className="banner-page__meta">{brand}</div>
          <button type="button" className="banner-page__button" onClick={openBannerRegisterDialog}>
            배너 등록
          </button>
        </div>
      </div>

      <div className="banner-page__summary" aria-label="배너 현황">
        <div className="banner-page__summary-item">
          <span className="banner-page__summary-label">배너 위치</span>
          <strong className="banner-page__summary-value">{settings.length}개</strong>
        </div>
        <div className="banner-page__summary-item">
          <span className="banner-page__summary-label">배너 전체</span>
          <strong className="banner-page__summary-value">{banners.length}개</strong>
        </div>
        <div className="banner-page__summary-item">
          <span className="banner-page__summary-label">공개 중</span>
          <strong className="banner-page__summary-value">{visibleBanners.length}개</strong>
        </div>
        <div className="banner-page__summary-item">
          <span className="banner-page__summary-label">임시저장</span>
          <strong className="banner-page__summary-value">{draftBanners.length}개</strong>
        </div>
      </div>
      {bannerActionError ? <div className="banner-page__notice banner-page__notice--error">{bannerActionError}</div> : null}

      <div className="banner-page__section">
        <div className="banner-page__section-head">
          <h2 className="banner-page__section-title">배너 위치 설정</h2>
          <div className="banner-page__section-actions">
            <span className="banner-page__section-count">{settings.length}개</span>
            <button type="button" className="banner-page__button" onClick={openSettingsDialog}>
              배너 위치 설정
            </button>
          </div>
        </div>
        <div className="banner-page__table-wrap">
          <table className="banner-page__table">
            <thead>
              <tr>
                <th>위치명</th>
                <th>PC 크기</th>
                <th>모바일 크기</th>
                <th>등록일자</th>
                <th>업데이트 일자</th>
              </tr>
            </thead>
            <tbody>
              {isLoading ? (
                <tr>
                  <td colSpan={5}>
                    <div className="banner-page__empty">불러오는 중입니다.</div>
                  </td>
                </tr>
              ) : settings.length ? (
                settings.map((setting) => (
                  <tr key={setting.id}>
                    <td>
                      <span className="banner-page__type-chip">{getBannerTypeLabel(setting.type)}</span>
                    </td>
                    <td>{formatSize(setting.pc_width, setting.pc_height, setting.pc_max_width)}</td>
                    <td>{formatSize(setting.mo_width, setting.mo_height, setting.mo_max_width)}</td>
                    <td>{formatDateText(setting.created_at)}</td>
                    <td>{formatDateText(setting.updated_at)}</td>
                  </tr>
                ))
              ) : (
                <tr>
                  <td colSpan={5}>
                    <div className="banner-page__empty">표시할 배너 위치 설정이 없습니다.</div>
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>

      <div className="banner-page__section">
        <div className="banner-page__section-head">
          <h2 className="banner-page__section-title">배너 목록</h2>
          <span className="banner-page__section-count">{filteredBanners.length}개</span>
        </div>
        <div className="banner-page__chip-row" aria-label="배너 필터">
          <button
            type="button"
            className={`banner-page__chip ${selectedBannerType === 'all' ? 'banner-page__chip--active' : ''}`}
            onClick={() => setSelectedBannerType('all')}
          >
            전체 <span>{banners.length}</span>
          </button>
          <button
            type="button"
            className={`banner-page__chip ${selectedBannerListFilter === 'visible' ? 'banner-page__chip--active' : ''}`}
            onClick={() => setSelectedBannerListFilter('visible')}
          >
            현재 노출 <span>{visibleBanners.length}</span>
          </button>
          <button
            type="button"
            className={`banner-page__chip ${selectedBannerListFilter === 'all' && selectedBannerType === 'all' ? 'banner-page__chip--active' : ''}`}
            onClick={() => {
              setSelectedBannerType('all');
              setSelectedBannerListFilter('all');
            }}
          >
            초기화
          </button>
          {bannerTypeOptions.map((type) => {
            const count = bannerTypeCounts.get(type);
            return (
              <button
                key={type}
                type="button"
                className={`banner-page__chip ${selectedBannerType === type ? 'banner-page__chip--active' : ''}`}
                onClick={() => setSelectedBannerType(type)}
              >
                {getBannerTypeLabel(type)} <span>{count?.visible ?? 0}/{count?.total ?? 0}</span>
              </button>
            );
          })}
        </div>
        <div className="banner-page__table-wrap">
          <table className="banner-page__table banner-page__table--banner">
            <thead>
              <tr>
                <th className="banner-page__th--check">
                  <input
                    type="checkbox"
                    checked={filteredBanners.length > 0 && selectedBannerIds.length === filteredBanners.length}
                    onChange={(event) => toggleAllVisibleBannerSelection(event.target.checked)}
                    aria-label="배너 전체 선택"
                  />
                </th>
                <th>배너 순서</th>
                <th>배너 제목</th>
                <th>배너 이미지</th>
                <th>노출 기간</th>
                <th>공개 여부</th>
                <th>작성자</th>
                <th>업데이트 일자</th>
                <th>더보기</th>
              </tr>
            </thead>
            <tbody>
              {filteredBanners.length ? (
                filteredBanners.map((banner, index) => (
                  <tr key={banner.id}>
                    <td className="banner-page__td--check">
                      <input
                        type="checkbox"
                        checked={selectedBannerIds.includes(banner.id)}
                        onChange={() => toggleBannerSelection(banner.id)}
                        aria-label={`${banner.title || '배너'} 선택`}
                      />
                    </td>
                    <td>{index + 1}</td>
                    <td>
                      <div className="banner-page__title-cell">
                        <strong>{banner.title || '-'}</strong>
                        <span>{getBannerTypeLabel(banner.type)}</span>
                      </div>
                    </td>
                    <td>
                      <div className="banner-page__image-cell">
                        <div className="banner-page__image-preview">
                          <span className="banner-page__image-preview-label">PC</span>
                          <div className="banner-page__image-preview-box">
                            {banner.image_url ? (
                              <img src={banner.image_url} alt={banner.title || '배너 PC 이미지'} />
                            ) : (
                              <span className="banner-page__image-preview-empty">이미지 없음</span>
                            )}
                          </div>
                        </div>
                        <div className="banner-page__image-preview">
                          <span className="banner-page__image-preview-label">MO</span>
                          <div className="banner-page__image-preview-box banner-page__image-preview-box--mobile">
                            {banner.mobile_image_url ? (
                              <img src={banner.mobile_image_url} alt={banner.title_mobile || banner.title || '배너 모바일 이미지'} />
                            ) : (
                              <span className="banner-page__image-preview-empty">이미지 없음</span>
                            )}
                          </div>
                        </div>
                      </div>
                    </td>
                    <td>{banner.is_always_visible ? '상시 노출' : `${banner.display_start_at ?? '-'} ~ ${banner.display_end_at ?? '-'}`}</td>
                    <td>
                      <div className="banner-page__visibility-cell">
                        <span className={`banner-page__visibility-label ${banner.is_hidden ? 'banner-page__visibility-label--muted' : 'banner-page__visibility-label--active'}`}>
                          {banner.is_hidden ? '숨김' : '공개'}
                        </span>
                        <button
                          type="button"
                          className={`banner-page__switch ${banner.is_hidden ? 'banner-page__switch--off' : 'banner-page__switch--on'}`}
                          onClick={() => void toggleBannerVisibility(banner.id)}
                          aria-pressed={!banner.is_hidden}
                          aria-label={`${banner.title || '배너'} 공개 여부`}
                        >
                          <span className="banner-page__switch-thumb" />
                        </button>
                      </div>
                    </td>
                    <td>
                      <div className="banner-page__writer">
                        <strong>{banner.author_name || '-'}</strong>
                        <span>{banner.author_team || '-'}</span>
                      </div>
                    </td>
                    <td>{formatDateText(banner.updated_at ?? banner.created_at)}</td>
                    <td>
              <div className="banner-page__menu-wrap">
                        <button
                          type="button"
                          className="banner-page__more-button"
                          onClick={(event) => {
                            const rect = (event.currentTarget as HTMLButtonElement).getBoundingClientRect();
                            setBannerMoreMenu(
                              bannerMoreMenu?.id === banner.id ? null : { id: banner.id, x: rect.right, y: rect.bottom + 8 },
                            );
                          }}
                          aria-label="더보기"
                        >
                          ⋯
                        </button>
                        {bannerMoreMenu?.id === banner.id ? (
                          <div className="banner-page__more-menu" style={{ left: `${bannerMoreMenu.x ?? 0}px`, top: `${bannerMoreMenu.y ?? 0}px` }}>
                            <button type="button" className="banner-page__more-menu-item" onClick={() => openBannerEditDialog(banner.id)}>
                              내용 수정
                            </button>
                            <button type="button" className="banner-page__more-menu-item" onClick={() => void duplicateBanner(banner.id)}>
                              복제
                            </button>
                            <button type="button" className="banner-page__more-menu-item banner-page__more-menu-item--danger" onClick={() => void deleteBanner(banner.id)}>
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
                  <td colSpan={9}>
                    <div className="banner-page__empty">표시할 배너가 없습니다.</div>
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>

      </div>

      {isSettingsDialogOpen ? (
        <div className="banner-page__dialog" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && setIsSettingsDialogOpen(false)}>
          <div className="banner-page__dialog-panel" role="dialog" aria-modal="true" aria-label="배너 위치 설정">
            <div className="banner-page__dialog-head">
              <div>
                <h3 className="banner-page__dialog-title">배너 위치 설정</h3>
                <p className="banner-page__dialog-subtitle">위치명과 PC / 모바일 크기 값을 수정할 수 있습니다.</p>
              </div>
              <button type="button" className="banner-page__icon-button" onClick={() => setIsSettingsDialogOpen(false)} aria-label="닫기">
                ×
              </button>
            </div>

            <div className="banner-page__dialog-shell">
              <aside className="banner-page__dialog-sidebar" aria-label="배너 위치 목록">
                {settingDrafts.map((setting) => (
                  <button
                    key={setting.id}
                    type="button"
                    className={`banner-page__dialog-sidebar-item ${activeSettingId === setting.id ? 'banner-page__dialog-sidebar-item--active' : ''}`}
                    onClick={() => setActiveSettingId(setting.id)}
                  >
                    {getBannerTypeLabel(setting.type)}
                  </button>
                ))}
              </aside>

              <div className="banner-page__dialog-body">
                {activeSettingDraft ? (
                  <>
                    <div className="banner-page__dialog-section-title">사이즈 설정</div>

                    <section className="banner-page__dialog-card">
                      <div className="banner-page__dialog-card-head">
                        <h4 className="banner-page__dialog-card-title">PC</h4>
                        <label className="banner-page__dialog-check">
                          <input
                            type="checkbox"
                            checked={
                              activeSettingDraft.pc_width !== null &&
                              activeSettingDraft.pc_height !== null &&
                              activeSettingDraft.pc_max_width !== null &&
                              activeSettingDraft.pc_width === activeSettingDraft.pc_max_width
                            }
                            onChange={(event) => {
                              const checked = event.target.checked;
                              updateSettingDraft(activeSettingDraft.id, 'pc_width', checked ? String(activeSettingDraft.pc_max_width ?? '') : String(activeSettingDraft.pc_width ?? ''));
                            }}
                          />
                          <span>전체 너비 사용</span>
                        </label>
                      </div>

                      <div className="banner-page__dialog-grid">
                        <div className="banner-page__dialog-field">
                          <label className="banner-page__dialog-label" htmlFor={`banner-pc-width-${activeSettingDraft.id}`}>
                            가로 (px)
                          </label>
                          <input
                            id={`banner-pc-width-${activeSettingDraft.id}`}
                            className="banner-page__dialog-control"
                            type="number"
                            placeholder="예: 1920"
                            value={activeSettingDraft.pc_width ?? ''}
                            onChange={(event) => updateSettingDraft(activeSettingDraft.id, 'pc_width', event.target.value)}
                          />
                        </div>
                        <div className="banner-page__dialog-x">×</div>
                        <div className="banner-page__dialog-field">
                          <label className="banner-page__dialog-label" htmlFor={`banner-pc-height-${activeSettingDraft.id}`}>
                            세로 (px)
                          </label>
                          <input
                            id={`banner-pc-height-${activeSettingDraft.id}`}
                            className="banner-page__dialog-control"
                            type="number"
                            placeholder="예: 400"
                            value={activeSettingDraft.pc_height ?? ''}
                            onChange={(event) => updateSettingDraft(activeSettingDraft.id, 'pc_height', event.target.value)}
                          />
                        </div>
                      </div>

                      <div className="banner-page__dialog-field banner-page__dialog-field--wide">
                        <label className="banner-page__dialog-label" htmlFor={`banner-pc-max-width-${activeSettingDraft.id}`}>
                          최대 너비 (px)
                        </label>
                        <input
                          id={`banner-pc-max-width-${activeSettingDraft.id}`}
                          className="banner-page__dialog-control"
                          type="number"
                          placeholder="예: 1440"
                          value={activeSettingDraft.pc_max_width ?? ''}
                          onChange={(event) => updateSettingDraft(activeSettingDraft.id, 'pc_max_width', event.target.value)}
                        />
                      </div>
                    </section>

                    <section className="banner-page__dialog-card">
                      <div className="banner-page__dialog-card-head">
                        <h4 className="banner-page__dialog-card-title">MO</h4>
                        <label className="banner-page__dialog-check">
                          <input
                            type="checkbox"
                            checked={
                              activeSettingDraft.mo_width !== null &&
                              activeSettingDraft.mo_height !== null &&
                              activeSettingDraft.mo_max_width !== null &&
                              activeSettingDraft.mo_width === activeSettingDraft.mo_max_width
                            }
                            onChange={(event) => {
                              const checked = event.target.checked;
                              updateSettingDraft(activeSettingDraft.id, 'mo_width', checked ? String(activeSettingDraft.mo_max_width ?? '') : String(activeSettingDraft.mo_width ?? ''));
                            }}
                          />
                          <span>전체 너비 사용</span>
                        </label>
                      </div>

                      <div className="banner-page__dialog-grid">
                        <div className="banner-page__dialog-field">
                          <label className="banner-page__dialog-label" htmlFor={`banner-mo-width-${activeSettingDraft.id}`}>
                            가로 (px)
                          </label>
                          <input
                            id={`banner-mo-width-${activeSettingDraft.id}`}
                            className="banner-page__dialog-control"
                            type="number"
                            placeholder="예: 375"
                            value={activeSettingDraft.mo_width ?? ''}
                            onChange={(event) => updateSettingDraft(activeSettingDraft.id, 'mo_width', event.target.value)}
                          />
                        </div>
                        <div className="banner-page__dialog-x">×</div>
                        <div className="banner-page__dialog-field">
                          <label className="banner-page__dialog-label" htmlFor={`banner-mo-height-${activeSettingDraft.id}`}>
                            세로 (px)
                          </label>
                          <input
                            id={`banner-mo-height-${activeSettingDraft.id}`}
                            className="banner-page__dialog-control"
                            type="number"
                            placeholder="예: 200"
                            value={activeSettingDraft.mo_height ?? ''}
                            onChange={(event) => updateSettingDraft(activeSettingDraft.id, 'mo_height', event.target.value)}
                          />
                        </div>
                      </div>

                      <div className="banner-page__dialog-field banner-page__dialog-field--wide">
                        <label className="banner-page__dialog-label" htmlFor={`banner-mo-max-width-${activeSettingDraft.id}`}>
                          최대 너비 (px)
                        </label>
                        <input
                          id={`banner-mo-max-width-${activeSettingDraft.id}`}
                          className="banner-page__dialog-control"
                          type="number"
                          placeholder="예: 375"
                          value={activeSettingDraft.mo_max_width ?? ''}
                          onChange={(event) => updateSettingDraft(activeSettingDraft.id, 'mo_max_width', event.target.value)}
                        />
                      </div>
                    </section>
                  </>
                ) : (
                  <div className="banner-page__empty">설정할 배너 위치가 없습니다.</div>
                )}
              </div>
            </div>

            {settingsSaveError ? <div className="banner-page__dialog-error">{settingsSaveError}</div> : null}

            <div className="banner-page__dialog-actions">
              <button type="button" className="banner-page__button banner-page__button--secondary" onClick={() => setIsSettingsDialogOpen(false)}>
                취소
              </button>
              <button type="button" className="banner-page__button" onClick={() => void handleSaveSettings()} disabled={isSavingSettings}>
                {isSavingSettings ? '저장 중' : '저장'}
              </button>
            </div>
          </div>
        </div>
      ) : null}

      {isBannerRegisterDialogOpen ? (
        <div className="banner-page__dialog" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && setIsBannerRegisterDialogOpen(false)}>
          <div className="banner-page__dialog-panel banner-page__dialog-panel--register" role="dialog" aria-modal="true" aria-label="배너 등록">
            <div className="banner-page__dialog-head">
              <div>
                <h3 className="banner-page__dialog-title">{editingBannerId ? '배너 수정' : '배너 등록'}</h3>
                <p className="banner-page__dialog-subtitle">기본 정보, 이미지, 배너 내용과 PC / MO 미리보기를 한 화면에서 설정합니다.</p>
              </div>
              <button type="button" className="banner-page__icon-button" onClick={() => setIsBannerRegisterDialogOpen(false)} aria-label="닫기">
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
                      <div className="banner-page__dialog-field banner-page__dialog-field--wide">
                        <label className="banner-page__dialog-label">연결 교육과정</label>
                        <div className="banner-register-dialog__course-picker">
                          <div className="banner-register-dialog__course-column">
                            <div className="banner-register-dialog__course-column-title">사업</div>
                            <div className="banner-register-dialog__course-list">
                              {bannerCourseGroups.length ? (
                                bannerCourseGroups.map((business) => (
                                  <button
                                    key={business.id}
                                    type="button"
                                    className={`banner-register-dialog__course-item ${selectedBannerRegisterBusiness?.id === business.id ? 'banner-register-dialog__course-item--active' : ''}`}
                                    onClick={() => selectBannerRegisterBusiness(business.id)}
                                  >
                                    <span>{business.label}</span>
                                    <strong>{business.programs.length}개</strong>
                                  </button>
                                ))
                              ) : (
                                <div className="banner-register-dialog__empty">표시할 사업이 없습니다.</div>
                              )}
                            </div>
                          </div>

                          <div className="banner-register-dialog__course-column banner-register-dialog__course-column--right">
                            <div className="banner-register-dialog__course-column-head">
                              <div className="banner-register-dialog__course-column-title">교육과정</div>
                              <input
                                className="banner-page__dialog-control banner-register-dialog__search"
                                type="search"
                                placeholder="교육과정 검색"
                                value={bannerRegisterCourseQuery}
                                onChange={(event) => setBannerRegisterCourseQuery(event.target.value)}
                              />
                            </div>
                            <div className="banner-register-dialog__course-list banner-register-dialog__course-list--programs">
                              {bannerRegisterCourseOptions.length ? (
                                bannerRegisterCourseOptions.map((program) => (
                                  <button
                                    key={program.id}
                                    type="button"
                                    className={`banner-register-dialog__program-item ${bannerRegisterDraft.linkedProgramId === program.id ? 'banner-register-dialog__program-item--active' : ''}`}
                                    onClick={() => updateBannerRegisterDraft('linkedProgramId', program.id)}
                                  >
                                    <span>{program.label}</span>
                                    <strong>{program.id === selectedBannerRegisterProgram?.id ? '선택됨' : '선택'}</strong>
                                  </button>
                                ))
                              ) : (
                                <div className="banner-register-dialog__empty">등록된 교육과정이 없습니다.</div>
                              )}
                            </div>
                          </div>
                        </div>
                      </div>

                      <label className="banner-page__dialog-field">
                        <span className="banner-page__dialog-label">배너 제목</span>
                        <input
                          className="banner-page__dialog-control"
                          type="text"
                          placeholder="배너 제목 입력"
                          value={bannerRegisterDraft.title}
                          onChange={(event) => updateBannerRegisterDraft('title', event.target.value)}
                        />
                      </label>

                      <label className="banner-page__dialog-field">
                        <span className="banner-page__dialog-label">배너 위치</span>
                        <select className="banner-page__dialog-control" value={bannerRegisterDraft.type} onChange={(event) => updateBannerRegisterDraft('type', event.target.value)}>
                          {BANNER_TYPE_OPTIONS.map((option) => (
                            <option key={option.value} value={option.value}>
                              {option.label}
                            </option>
                          ))}
                        </select>
                      </label>

                      <div className="banner-register-dialog__switch-row">
                        <button
                          type="button"
                          className={`banner-page__switch ${bannerRegisterDraft.isHidden ? 'banner-page__switch--off' : 'banner-page__switch--on'}`}
                          onClick={() => updateBannerRegisterDraft('isHidden', !bannerRegisterDraft.isHidden)}
                          aria-pressed={!bannerRegisterDraft.isHidden}
                        >
                          <span className="banner-page__switch-thumb" />
                        </button>
                        <div className="banner-register-dialog__switch-copy">
                          <strong>{bannerRegisterDraft.isHidden ? '숨김' : '공개'}</strong>
                          <span>배너 공개 여부</span>
                        </div>
                      </div>

                      <div className="banner-register-dialog__switch-row">
                        <button
                          type="button"
                          className={`banner-page__switch ${bannerRegisterDraft.isAlwaysVisible ? 'banner-page__switch--on' : 'banner-page__switch--off'}`}
                          onClick={() => updateBannerRegisterDraft('isAlwaysVisible', !bannerRegisterDraft.isAlwaysVisible)}
                          aria-pressed={bannerRegisterDraft.isAlwaysVisible}
                        >
                          <span className="banner-page__switch-thumb" />
                        </button>
                        <div className="banner-register-dialog__switch-copy">
                          <strong>{bannerRegisterDraft.isAlwaysVisible ? '상시 노출' : '기간 노출'}</strong>
                          <span>노출 기간을 지정합니다.</span>
                        </div>
                      </div>

                      <div className="banner-register-dialog__date-grid">
                        <label className="banner-page__dialog-field">
                          <span className="banner-page__dialog-label">노출 시작일</span>
                          <input
                            className="banner-page__dialog-control"
                            type="date"
                            value={bannerRegisterDraft.displayStartDate}
                            disabled={bannerRegisterDraft.isAlwaysVisible}
                            onChange={(event) => updateBannerRegisterDraft('displayStartDate', event.target.value)}
                          />
                        </label>
                        <label className="banner-page__dialog-field">
                          <span className="banner-page__dialog-label">노출 시작 시간</span>
                          <input
                            className="banner-page__dialog-control"
                            type="time"
                            value={bannerRegisterDraft.displayStartTime}
                            disabled={bannerRegisterDraft.isAlwaysVisible}
                            onChange={(event) => updateBannerRegisterDraft('displayStartTime', event.target.value)}
                          />
                        </label>
                        <label className="banner-page__dialog-field">
                          <span className="banner-page__dialog-label">노출 종료일</span>
                          <input
                            className="banner-page__dialog-control"
                            type="date"
                            value={bannerRegisterDraft.displayEndDate}
                            disabled={bannerRegisterDraft.isAlwaysVisible}
                            onChange={(event) => updateBannerRegisterDraft('displayEndDate', event.target.value)}
                          />
                        </label>
                        <label className="banner-page__dialog-field">
                          <span className="banner-page__dialog-label">노출 종료 시간</span>
                          <input
                            className="banner-page__dialog-control"
                            type="time"
                            value={bannerRegisterDraft.displayEndTime}
                            disabled={bannerRegisterDraft.isAlwaysVisible}
                            onChange={(event) => updateBannerRegisterDraft('displayEndTime', event.target.value)}
                          />
                        </label>
                      </div>

                      <div className="banner-register-dialog__environment">
                        <div className="banner-page__dialog-label">노출환경</div>
                        <div className="banner-register-dialog__environment-row">
                          <button
                            type="button"
                            className={`banner-page__switch ${bannerRegisterDraft.pcEnabled ? 'banner-page__switch--on' : 'banner-page__switch--off'}`}
                            onClick={() => updateBannerRegisterDraft('pcEnabled', !bannerRegisterDraft.pcEnabled)}
                            aria-pressed={bannerRegisterDraft.pcEnabled}
                          >
                            <span className="banner-page__switch-thumb" />
                          </button>
                          <span>PC</span>
                          <button
                            type="button"
                            className={`banner-page__switch ${bannerRegisterDraft.moEnabled ? 'banner-page__switch--on' : 'banner-page__switch--off'}`}
                            onClick={() => updateBannerRegisterDraft('moEnabled', !bannerRegisterDraft.moEnabled)}
                            aria-pressed={bannerRegisterDraft.moEnabled}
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
                          value={bannerRegisterDraft.link}
                          onChange={(event) => updateBannerRegisterDraft('link', event.target.value)}
                        />
                      </label>
                      <label className="banner-page__dialog-field">
                        <span className="banner-page__dialog-label">배경 색</span>
                        <input
                          className="banner-page__dialog-control"
                          type="color"
                          value={bannerRegisterActiveContent.bgColor}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'bgColor', event.target.value)}
                        />
                      </label>

                      <div className="banner-register-dialog__upload-card">
                        <div className="banner-register-dialog__upload-head">
                          <div>
                            <div className="banner-register-dialog__upload-title">PC 이미지 업로드</div>
                            <div className="banner-register-dialog__upload-subtitle">배너 이미지 미리보기와 함께 등록합니다.</div>
                          </div>
                          <button type="button" className="banner-page__button banner-page__button--secondary" onClick={() => updateBannerRegisterDraft('pcImage', '')} disabled={!bannerRegisterDraft.pcImage}>
                            삭제
                          </button>
                        </div>
                        <label className="banner-register-dialog__upload-zone">
                          {bannerRegisterDraft.pcImage ? <img src={bannerRegisterDraft.pcImage} alt="PC 미리보기" /> : <span>PC 이미지를 선택하세요</span>}
                          <input type="file" accept="image/*" onChange={(event) => void setBannerRegisterImage('pc', event.target.files?.[0] ?? null)} />
                        </label>
                      </div>

                      <div className="banner-register-dialog__upload-card">
                        <div className="banner-register-dialog__upload-head">
                          <div>
                            <div className="banner-register-dialog__upload-title">MO 이미지 업로드</div>
                            <div className="banner-register-dialog__upload-subtitle">모바일 배너 이미지 미리보기와 함께 등록합니다.</div>
                          </div>
                          <button type="button" className="banner-page__button banner-page__button--secondary" onClick={() => updateBannerRegisterDraft('moImage', '')} disabled={!bannerRegisterDraft.moImage}>
                            삭제
                          </button>
                        </div>
                        <label className="banner-register-dialog__upload-zone banner-register-dialog__upload-zone--mobile">
                          {bannerRegisterDraft.moImage ? <img src={bannerRegisterDraft.moImage} alt="MO 미리보기" /> : <span>MO 이미지를 선택하세요</span>}
                          <input type="file" accept="image/*" onChange={(event) => void setBannerRegisterImage('mo', event.target.files?.[0] ?? null)} />
                        </label>
                      </div>

                      <div className="banner-register-dialog__switch-row">
                        <button
                          type="button"
                          className={`banner-page__switch ${bannerRegisterDraft.imageOnly ? 'banner-page__switch--on' : 'banner-page__switch--off'}`}
                          onClick={() => updateBannerRegisterDraft('imageOnly', !bannerRegisterDraft.imageOnly)}
                          aria-pressed={bannerRegisterDraft.imageOnly}
                        >
                          <span className="banner-page__switch-thumb" />
                        </button>
                        <div className="banner-register-dialog__switch-copy">
                          <strong>{bannerRegisterDraft.imageOnly ? '이미지만 사용' : '텍스트 포함'}</strong>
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
                          className={`banner-register-dialog__tab ${bannerRegisterDraft.activeContentTab === 'pc' ? 'banner-register-dialog__tab--active' : ''}`}
                          onClick={() => updateBannerRegisterDraft('activeContentTab', 'pc')}
                        >
                          PC
                        </button>
                        <button
                          type="button"
                          className={`banner-register-dialog__tab ${bannerRegisterDraft.activeContentTab === 'mo' ? 'banner-register-dialog__tab--active' : ''}`}
                          onClick={() => updateBannerRegisterDraft('activeContentTab', 'mo')}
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
                          value={bannerRegisterActiveContent.topText}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'topText', event.target.value)}
                        />
                      </label>
                      <label className="banner-page__dialog-field">
                        <span className="banner-page__dialog-label">텍스트 색</span>
                        <input
                          className="banner-page__dialog-control"
                          type="color"
                          value={bannerRegisterActiveContent.topTextColor}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'topTextColor', event.target.value)}
                        />
                      </label>
                      <label className="banner-page__dialog-field">
                        <span className="banner-page__dialog-label">텍스트 정렬</span>
                        <select
                          className="banner-page__dialog-control"
                          value={bannerRegisterActiveContent.topTextAlign}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'topTextAlign', event.target.value as BannerContentDraft['topTextAlign'])}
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
                          value={bannerRegisterActiveContent.titleText}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'titleText', event.target.value)}
                        />
                      </label>
                      <label className="banner-page__dialog-field">
                        <span className="banner-page__dialog-label">텍스트 색</span>
                        <input
                          className="banner-page__dialog-control"
                          type="color"
                          value={bannerRegisterActiveContent.titleTextColor}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'titleTextColor', event.target.value)}
                        />
                      </label>
                      <label className="banner-page__dialog-field">
                        <span className="banner-page__dialog-label">텍스트 정렬</span>
                        <select
                          className="banner-page__dialog-control"
                          value={bannerRegisterActiveContent.titleTextAlign}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'titleTextAlign', event.target.value as BannerContentDraft['titleTextAlign'])}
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
                          value={bannerRegisterActiveContent.bottomText}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'bottomText', event.target.value)}
                        />
                      </label>
                      <label className="banner-page__dialog-field">
                        <span className="banner-page__dialog-label">텍스트 색</span>
                        <input
                          className="banner-page__dialog-control"
                          type="color"
                          value={bannerRegisterActiveContent.bottomTextColor}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'bottomTextColor', event.target.value)}
                        />
                      </label>
                      <label className="banner-page__dialog-field">
                        <span className="banner-page__dialog-label">텍스트 정렬</span>
                        <select
                          className="banner-page__dialog-control"
                          value={bannerRegisterActiveContent.bottomTextAlign}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'bottomTextAlign', event.target.value as BannerContentDraft['bottomTextAlign'])}
                        >
                          <option value="left">왼쪽</option>
                          <option value="center">가운데</option>
                          <option value="right">오른쪽</option>
                        </select>
                      </label>

                      <div className="banner-register-dialog__switch-row banner-register-dialog__switch-row--wide">
                        <button
                          type="button"
                          className={`banner-page__switch ${bannerRegisterActiveContent.buttonEnabled ? 'banner-page__switch--on' : 'banner-page__switch--off'}`}
                          onClick={() => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'buttonEnabled', !bannerRegisterActiveContent.buttonEnabled)}
                          aria-pressed={bannerRegisterActiveContent.buttonEnabled}
                        >
                          <span className="banner-page__switch-thumb" />
                        </button>
                        <div className="banner-register-dialog__switch-copy">
                          <strong>{bannerRegisterActiveContent.buttonEnabled ? '버튼 사용' : '버튼 미사용'}</strong>
                          <span>버튼 사용 여부를 선택합니다.</span>
                        </div>
                      </div>

                      <label className="banner-page__dialog-field">
                        <span className="banner-page__dialog-label">버튼 텍스트</span>
                        <input
                          className="banner-page__dialog-control"
                          type="text"
                          value={bannerRegisterActiveContent.buttonText}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'buttonText', event.target.value)}
                          disabled={!bannerRegisterActiveContent.buttonEnabled}
                        />
                      </label>
                      <label className="banner-page__dialog-field">
                        <span className="banner-page__dialog-label">버튼 배경 색</span>
                        <input
                          className="banner-page__dialog-control"
                          type="color"
                          value={bannerRegisterActiveContent.buttonBgColor}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'buttonBgColor', event.target.value)}
                          disabled={!bannerRegisterActiveContent.buttonEnabled}
                        />
                      </label>
                      <label className="banner-page__dialog-field">
                        <span className="banner-page__dialog-label">버튼 텍스트 색</span>
                        <input
                          className="banner-page__dialog-control"
                          type="color"
                          value={bannerRegisterActiveContent.buttonTextColor}
                          onChange={(event) => updateBannerContentDraft(bannerRegisterDraft.activeContentTab, 'buttonTextColor', event.target.value)}
                          disabled={!bannerRegisterActiveContent.buttonEnabled}
                        />
                      </label>
                    </div>
                  </section>
                </div>

                <aside className="banner-register-dialog__preview">
                  <div className="banner-register-dialog__preview-head">
                    <h4 className="banner-register-dialog__card-title">미리보기</h4>
                    <span className="banner-page__dialog-subtitle">{selectedBannerRegisterProgram?.title ?? '연결 교육과정 미선택'}</span>
                  </div>

                  <div className="banner-register-dialog__preview-grid">
                    {(['pc', 'mo'] as const).map((tab) => {
                      const content = tab === 'pc' ? bannerRegisterDraft.pcContent : bannerRegisterDraft.moContent;
                      const image = tab === 'pc' ? bannerRegisterDraft.pcImage : bannerRegisterDraft.moImage;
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

            {bannerRegisterError ? <div className="banner-page__dialog-error">{bannerRegisterError}</div> : null}

            <div className="banner-page__dialog-actions banner-page__dialog-actions--sticky">
              <button type="button" className="banner-page__button banner-page__button--secondary" onClick={() => setIsBannerRegisterDialogOpen(false)}>
                취소
              </button>
              <button type="button" className="banner-page__button" onClick={() => void handleSaveBanner()} disabled={isSavingBanner}>
                {isSavingBanner ? (editingBannerId ? '저장 중' : '등록 중') : editingBannerId ? '저장' : '등록'}
              </button>
            </div>
          </div>
        </div>
      ) : null}

      {bannerMoreMenu ? <div className="banner-page__more-backdrop" role="presentation" onMouseDown={closeBannerMoreMenu} /> : null}
    </section>
  );
}

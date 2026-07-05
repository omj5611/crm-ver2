import { getSupabaseClient, isSupabaseConfigured } from '../lib/supabase';

export type BusinessOptionType = 'ministry' | 'agency';

export type BusinessOptionRecord = {
  id: string;
  type: BusinessOptionType | string;
  label: string;
  sort_order: number;
};

export type BusinessRecord = {
  id: string;
  created_at: string | null;
  updated_at: string | null;
  brand?: string | null;
  name: string;
  overview: string | null;
  ministries: string[] | null;
  agencies: string[] | null;
  start_date: string | null;
  end_date: string | null;
  budget: number | string | null;
  manager_ids: string[] | null;
  target_groups: string[] | null;
  author_id: string | null;
  memos: unknown;
};

export type BusinessManagerRecord = {
  id: string;
  name: string | null;
  organization: string | null;
  role: string | null;
};

export type BusinessMemoRecord = {
  id: string;
  brand: string | null;
  content: string;
  authorId: string;
  authorOrg: string;
  createdAt: string;
  authorName: string;
};

export type ProgramRecord = {
  id: string;
  created_at: string | null;
  title: string | null;
  slug: string | null;
  detail_link: string | null;
  recruit_start_date: string | null;
  recruit_end_date: string | null;
  brand: string;
  start_date: string | null;
  end_date: string | null;
  thumbnail: string | null;
  cumulative_students: string | null;
  apply_link: string | null;
  is_draft: boolean;
  is_hidden: boolean;
  metadata_title: string | null;
  manager_ids: string[] | null;
  created_by: string | null;
  category: string | null;
  updated_at: string | null;
  faq_id: string | null;
  jobs: string[] | null;
  price: number | null;
  is_archived: boolean;
  target: string[] | null;
  pre_recruit_start_date: string | null;
  pre_recruit_end_date: string | null;
  pre_apply_link: string | null;
  banners: unknown;
  design_requested_user_ids: string[] | null;
  discount_rate: number | null;
  original_price: number | null;
  business_id: string | null;
  job: string | null;
  company_id: string | null;
  trainee_count: number | null;
  trainee_target: number | null;
  current_recruit_count: number | null;
  recruitment_history: unknown;
  drive_link: string | null;
  company_ids: string[] | null;
  stages: {
    interview: boolean;
    levelTest: boolean;
  } | null;
};

export type BusinessRecordInput = {
  brand?: string | null;
  name: string;
  overview: string;
  ministries: string[];
  agencies: string[];
  startDate: string | null;
  endDate: string | null;
  budget: number | null;
  managerIds: string[];
  targetGroups: string[];
  authorId?: string | null;
};

export type ProgramRecordInput = {
  brand: string;
  businessId: string | null;
  title: string;
  slug: string;
  detailLink: string | null;
  recruitStartDate: string | null;
  recruitEndDate: string | null;
  startDate: string | null;
  endDate: string | null;
  thumbnail: string | null;
  cumulativeStudents: string | null;
  applyLink: string | null;
  isHidden: boolean;
  managerIds: string[];
  createdBy: string | null;
  target: string[];
  preRecruitStartDate: string | null;
  preRecruitEndDate: string | null;
  preApplyLink: string | null;
  discountRate: number | null;
  originalPrice: number | null;
  price: number | null;
  job: string | null;
  traineeCount: number | null;
  traineeTarget: number | null;
  currentRecruitCount?: number;
  recruitmentHistory?: unknown;
  driveLink: string | null;
  companyIds: string[];
  isDraft?: boolean;
  isArchived?: boolean;
  stages?: {
    interview: boolean;
    levelTest: boolean;
  };
};

type BusinessLoadResult = {
  businesses: BusinessRecord[];
  options: BusinessOptionRecord[];
  managers: BusinessManagerRecord[];
  warning?: string;
};

const DEFAULT_MINISTRY_OPTIONS = ['고용노동부', '중소벤처기업부', '과학기술정보통신부', '교육부', '문화체육관광부', '보건복지부'];
const DEFAULT_AGENCY_OPTIONS = ['한국산업인력공단', '중소기업기술정보진흥원', '한국디지털융합진흥원', '한국교육개발원', '한국문화정보원'];
const MOCK_BUSINESS_OPTIONS: BusinessOptionRecord[] = [
  ...DEFAULT_MINISTRY_OPTIONS.map((label, index) => ({
    id: `mock-ministry-${index + 1}`,
    type: 'ministry',
    label,
    sort_order: index,
  })),
  ...DEFAULT_AGENCY_OPTIONS.map((label, index) => ({
    id: `mock-agency-${index + 1}`,
    type: 'agency',
    label,
    sort_order: index,
  })),
];

const MOCK_BUSINESS_MANAGERS: BusinessManagerRecord[] = [
  { id: 'mock-manager-1', name: '김하늘', organization: '사업1팀', role: 'ADMIN' },
  { id: 'mock-manager-2', name: '이준호', organization: '사업1팀', role: 'ADMIN' },
  { id: 'mock-manager-3', name: '박서연', organization: '사업2팀', role: 'MASTER' },
  { id: 'mock-manager-4', name: '최민수', organization: '사업2팀', role: 'ADMIN' },
];

const MOCK_BUSINESSES: BusinessRecord[] = [
  {
    id: 'mock-business-1',
    created_at: '2026-06-28T03:10:00Z',
    updated_at: '2026-06-30T08:20:00Z',
    brand: 'SNIPERFACTORY',
    name: '청년 취업역량 강화 과정',
    overview: '청년 구직자를 대상으로 이력서, 면접, 포트폴리오를 집중 지원하는 사업입니다.',
    ministries: ['고용노동부', '교육부'],
    agencies: ['한국산업인력공단'],
    start_date: '2026-07-01',
    end_date: '2026-11-30',
    budget: 120000000,
    manager_ids: ['mock-manager-1', 'mock-manager-2'],
    target_groups: ['청년(구직자)'],
    author_id: 'mock-manager-1',
    memos: [],
  },
  {
    id: 'mock-business-2',
    created_at: '2026-05-15T04:10:00Z',
    updated_at: '2026-06-20T07:30:00Z',
    brand: 'SNIPERFACTORY',
    name: '재직자 AI 실무전환 과정',
    overview: '재직자의 업무 자동화와 AI 활용 역량을 높이기 위한 실무형 교육입니다.',
    ministries: ['과학기술정보통신부'],
    agencies: ['중소기업기술정보진흥원', '한국디지털융합진흥원'],
    start_date: '2026-06-10',
    end_date: '2026-10-15',
    budget: 98000000,
    manager_ids: ['mock-manager-3'],
    target_groups: ['재직자'],
    author_id: 'mock-manager-3',
    memos: [],
  },
  {
    id: 'mock-business-3',
    created_at: '2026-04-09T01:45:00Z',
    updated_at: '2026-05-18T09:05:00Z',
    brand: 'INSIDEOUT',
    name: '소상공인 브랜딩 지원 사업',
    overview: '소상공인의 브랜드 진단과 온라인 홍보 콘텐츠 제작을 지원합니다.',
    ministries: ['중소벤처기업부', '문화체육관광부'],
    agencies: ['한국교육개발원', '한국문화정보원'],
    start_date: '2026-04-01',
    end_date: '2026-09-30',
    budget: 76000000,
    manager_ids: ['mock-manager-4'],
    target_groups: ['소상공인', '기타'],
    author_id: 'mock-manager-4',
    memos: [],
  },
];

export async function loadBusinessManagementData(): Promise<BusinessLoadResult> {
  if (!isSupabaseConfigured) {
    return {
      businesses: MOCK_BUSINESSES,
      options: MOCK_BUSINESS_OPTIONS,
      managers: MOCK_BUSINESS_MANAGERS,
    };
  }

  const client = getSupabaseClient();
  const [businessesResult, optionsResult, managersResult] = await Promise.all([
    client.from('businesses').select('*').order('created_at', { ascending: false }),
    client.from('business_options').select('id,type,label,sort_order').order('sort_order', { ascending: true }),
    client.from('users').select('id,name,organization,role').in('role', ['MASTER', 'ADMIN']).order('name', { ascending: true }),
  ]);

  const warning = [businessesResult.error, optionsResult.error, managersResult.error].filter(Boolean).map((error) => error?.message ?? '알 수 없는 오류');

  return {
    businesses: (businessesResult.data ?? []) as BusinessRecord[],
    options: (optionsResult.data ?? []) as BusinessOptionRecord[],
    managers: (managersResult.data ?? []) as BusinessManagerRecord[],
    warning: warning.length ? warning.join(' / ') : undefined,
  };
}

export async function createBusinessRecord(input: BusinessRecordInput): Promise<BusinessRecord> {
  if (!isSupabaseConfigured) {
    throw new Error('Supabase 환경변수가 설정되지 않았습니다.');
  }

  const client = getSupabaseClient();
  const { data, error } = await client
    .from('businesses')
    .insert({
      name: input.name,
      brand: input.brand ?? null,
      overview: input.overview,
      ministries: input.ministries,
      agencies: input.agencies,
      start_date: input.startDate,
      end_date: input.endDate,
      budget: input.budget,
      manager_ids: input.managerIds,
      target_groups: input.targetGroups,
      author_id: input.authorId ?? null,
    })
    .select('*')
    .single();

  if (error) {
    throw new Error(resolveBusinessRecordErrorMessage(error, 'create'));
  }

  return data as BusinessRecord;
}

export async function updateBusinessRecord(businessId: string, input: BusinessRecordInput): Promise<BusinessRecord> {
  if (!isSupabaseConfigured) {
    throw new Error('Supabase 환경변수가 설정되지 않았습니다.');
  }

  const client = getSupabaseClient();
  const { data, error } = await client
    .from('businesses')
    .update({
      name: input.name,
      brand: input.brand ?? null,
      overview: input.overview,
      ministries: input.ministries,
      agencies: input.agencies,
      start_date: input.startDate,
      end_date: input.endDate,
      budget: input.budget,
      manager_ids: input.managerIds,
      target_groups: input.targetGroups,
      author_id: input.authorId ?? null,
    })
    .eq('id', businessId)
    .select('*')
    .single();

  if (error) {
    throw new Error(resolveBusinessRecordErrorMessage(error, 'update'));
  }

  return data as BusinessRecord;
}

export async function deleteBusinessRecord(businessId: string): Promise<void> {
  if (!isSupabaseConfigured) {
    throw new Error('Supabase 환경변수가 설정되지 않았습니다.');
  }

  const client = getSupabaseClient();
  const { error } = await client.from('businesses').delete().eq('id', businessId);

  if (error) {
    throw new Error(resolveBusinessRecordErrorMessage(error, 'delete'));
  }
}

export async function createBusinessOption(type: BusinessOptionType, label: string, sortOrder = 0): Promise<BusinessOptionRecord> {
  if (!isSupabaseConfigured) {
    throw new Error('Supabase 환경변수가 설정되지 않았습니다.');
  }

  const client = getSupabaseClient();
  const { error } = await client
    .from('business_options')
    .insert({
      type,
      label,
      sort_order: sortOrder,
    });

  if (error) {
    throw new Error(resolveBusinessOptionPermissionMessage(error, '추가'));
  }

  return {
    id:
      typeof crypto !== 'undefined' && 'randomUUID' in crypto
        ? crypto.randomUUID()
        : `business-option-${type}-${Date.now()}`,
    type,
    label,
    sort_order: sortOrder,
  };
}

export async function deleteBusinessOption(type: BusinessOptionType, label: string): Promise<void> {
  if (!isSupabaseConfigured) {
    throw new Error('Supabase 환경변수가 설정되지 않았습니다.');
  }

  const client = getSupabaseClient();
  const { error } = await client.from('business_options').delete().eq('type', type).eq('label', label);

  if (error) {
    throw new Error(resolveBusinessOptionPermissionMessage(error, '삭제'));
  }
}

export async function persistBusinessMemos(businessId: string, memos: BusinessMemoRecord[]): Promise<void> {
  if (!isSupabaseConfigured) return;

  const client = getSupabaseClient();
  const { error } = await client.from('businesses').update({ memos }).eq('id', businessId);

  if (error) throw error;
}

export async function loadProgramsByBrand(brand: string): Promise<ProgramRecord[]> {
  if (!isSupabaseConfigured) return [];

  const client = getSupabaseClient();
  const normalizedBrand = String(brand ?? '').toUpperCase();
  const programsTable = client.from('programs') as any;
  const { data, error } = await programsTable
    .select('*')
    .eq('brand', normalizedBrand)
    .eq('is_archived', false)
    .order('created_at', { ascending: false });

  if (error) {
    throw new Error(resolveProgramErrorMessage(error, '조회'));
  }

  return (data ?? []) as unknown as ProgramRecord[];
}

export async function createProgramRecord(input: ProgramRecordInput): Promise<ProgramRecord> {
  if (!isSupabaseConfigured) {
    throw new Error('Supabase 환경변수가 설정되지 않았습니다.');
  }

  const client = getSupabaseClient();
  const payload = buildProgramPayload(input);
  const { data, error } = await client.from('programs').insert(payload).select('*').single();

  if (error) {
    throw new Error(resolveProgramErrorMessage(error, '등록'));
  }

  return data as unknown as ProgramRecord;
}

export async function updateProgramRecord(programId: string, input: ProgramRecordInput): Promise<ProgramRecord> {
  if (!isSupabaseConfigured) {
    throw new Error('Supabase 환경변수가 설정되지 않았습니다.');
  }

  const client = getSupabaseClient();
  const payload = buildProgramPayload(input);
  const { data, error } = await client.from('programs').update(payload).eq('id', programId).select('*').single();

  if (error) {
    throw new Error(resolveProgramErrorMessage(error, '수정'));
  }

  return data as unknown as ProgramRecord;
}

export async function deleteProgramRecord(programId: string): Promise<void> {
  if (!isSupabaseConfigured) {
    throw new Error('Supabase 환경변수가 설정되지 않았습니다.');
  }

  const client = getSupabaseClient();
  const { error } = await client.from('programs').delete().eq('id', programId);
  if (error) {
    throw new Error(resolveProgramErrorMessage(error, '삭제'));
  }
}

export function getDefaultBusinessOptions(type: BusinessOptionType): string[] {
  return type === 'ministry' ? [...DEFAULT_MINISTRY_OPTIONS] : [...DEFAULT_AGENCY_OPTIONS];
}

function resolveBusinessOptionPermissionMessage(error: { message?: string; code?: string } | null, action: '추가' | '삭제') {
  const normalizedMessage = String(error?.message ?? '').toLowerCase();
  const normalizedCode = String(error?.code ?? '').toLowerCase();

  if (normalizedCode === '42501' || normalizedMessage.includes('row-level security') || normalizedMessage.includes('permission denied')) {
    return `주무부처/전담기관 ${action} 권한이 없습니다. Supabase business_options 테이블의 RLS 정책을 확인해 주세요.`;
  }

  return error?.message?.trim() || `주무부처/전담기관을 ${action}하지 못했습니다.`;
}

function resolveBusinessRecordErrorMessage(
  error: { message?: string; code?: string; details?: string | null; hint?: string | null } | null,
  action: 'create' | 'update' | 'delete',
) {
  const normalizedMessage = String(error?.message ?? '').toLowerCase();
  const normalizedCode = String(error?.code ?? '').toLowerCase();

  if (normalizedCode === '42501' || normalizedMessage.includes('row-level security') || normalizedMessage.includes('permission denied')) {
    if (action === 'delete') {
      return '사업 삭제 권한이 없습니다. Supabase businesses 테이블의 RLS 정책을 확인해 주세요.';
    }
    return '사업 등록/수정 권한이 없습니다. Supabase businesses 테이블의 RLS 정책을 확인해 주세요.';
  }

  if (normalizedMessage.includes('violates foreign key constraint') || normalizedMessage.includes('foreign key')) {
    return '담당팀 연결 정보가 올바르지 않습니다. users 테이블의 organization 또는 manager_ids 값을 확인해 주세요.';
  }

  if (normalizedMessage.includes('invalid input syntax for type uuid')) {
    return '담당팀 연결값이 올바르지 않습니다. users.id 형식과 manager_ids 저장값을 확인해 주세요.';
  }

  return error?.message?.trim() || error?.details?.trim() || error?.hint?.trim() || '사업 정보를 저장하지 못했습니다.';
}

function buildProgramPayload(input: ProgramRecordInput) {
  const now = new Date().toISOString();
  return {
    title: input.title,
    slug: input.slug,
    detail_link: input.detailLink,
    recruit_start_date: input.recruitStartDate,
    recruit_end_date: input.recruitEndDate,
    brand: input.brand,
    start_date: input.startDate,
    end_date: input.endDate,
    thumbnail: input.thumbnail,
    cumulative_students: input.cumulativeStudents,
    apply_link: input.applyLink,
    is_draft: Boolean(input.isDraft ?? false),
    is_hidden: input.isHidden,
    metadata_title: input.title,
    manager_ids: input.managerIds,
    created_by: input.createdBy,
    category: null,
    updated_at: now,
    faq_id: null,
    jobs: [],
    price: input.price,
    is_archived: Boolean(input.isArchived ?? false),
    target: input.target,
    pre_recruit_start_date: input.preRecruitStartDate,
    pre_recruit_end_date: input.preRecruitEndDate,
    pre_apply_link: input.preApplyLink,
    banners: [],
    stages: input.stages ?? { interview: false, levelTest: false },
    design_requested_user_ids: [],
    discount_rate: input.discountRate,
    original_price: input.originalPrice,
    business_id: input.businessId,
    job: input.job,
    company_id: null,
    trainee_count: input.traineeCount,
    trainee_target: input.traineeTarget,
    current_recruit_count: input.currentRecruitCount ?? 0,
    recruitment_history: input.recruitmentHistory ?? [],
    drive_link: input.driveLink,
    company_ids: input.companyIds,
  };
}

function resolveProgramErrorMessage(
  error: { message?: string; code?: string; details?: string | null; hint?: string | null } | null,
  action: '조회' | '등록' | '수정' | '삭제',
) {
  const normalizedMessage = String(error?.message ?? '').toLowerCase();
  const normalizedCode = String(error?.code ?? '').toLowerCase();

  if (normalizedCode === '42501' || normalizedMessage.includes('row-level security') || normalizedMessage.includes('permission denied')) {
    return `교육과정 ${action} 권한이 없습니다. Supabase programs 테이블의 RLS 정책을 확인해 주세요.`;
  }

  if (normalizedMessage.includes('foreign key') || normalizedMessage.includes('violates foreign key constraint')) {
    return '교육과정 연결 정보가 올바르지 않습니다. business_id, manager_ids, company_ids 값을 확인해 주세요.';
  }

  return error?.message?.trim() || error?.details?.trim() || error?.hint?.trim() || `교육과정을 ${action}하지 못했습니다.`;
}

import { getSupabaseClient, isSupabaseConfigured } from '../lib/supabase';

export type MemberWorkspace = '스팩' | '인사';
export type MemberBrand = 'SNIPERFACTORY' | 'SFACSPACE' | 'INSIDEOUT';

export type MemberUserRecord = {
  id: string;
  name?: string | null;
  email?: string | null;
  phone?: string | null;
  role?: 'MASTER' | 'USER' | 'ADMIN' | 'COMPANY' | string | null;
  brand?: string | null;
  organization?: string | null;
  metadata?: Record<string, unknown> | null;
  sms_consent?: boolean | null;
  created_at?: string | null;
  updated_at?: string | null;
  birth_date?: string | null;
  birthdate?: string | null;
  status?: string | null;
  tag?: string | string[] | null;
  memos?: unknown;
};

export type MemberApplicationRecord = {
  id: string;
  name?: string | null;
  phone?: string | null;
  email?: string | null;
  user_id?: string | null;
  program_id?: string | null;
  brand?: string | null;
  application_type?: string | null;
  created_at?: string | null;
  updated_at?: string | null;
  createdAt?: string | null;
  applied_at?: string | null;
  content?: string | null;
  message?: string | null;
  referral_source?: string | null;
  stage?: string | null;
  status?: string | null;
  form_data?: unknown;
  evaluations?: unknown;
};

export type MemberApplicationFormDataItem = {
  question: string;
  answer: string;
  answerKey?: string | null;
};

export type MemberOpenNotificationRecord = {
  id: string;
  created_at?: string | null;
  categories?: string | null;
  phone?: string | null;
  email?: string | null;
  expectation?: string | null;
  agree_personal?: boolean | null;
  brand?: string | null;
  user_id?: string | null;
};

export type MemberProgramRecord = {
  id: string;
  name?: string | null;
  title?: string | null;
  program_name?: string | null;
  course_name?: string | null;
  brand?: string | null;
  business_id?: string | null;
};

export type MemberCourseGroup = {
  id: string;
  label: string;
  courses: string[];
};

export type MemberViewRow = {
  id: string;
  name: string;
  email: string;
  ageLabel: string;
  age: number | null;
  phone: string;
  status: string;
  signupStatus: '가입 완료' | '미가입';
  interest: string;
  smsConsent: boolean | null;
  signupLabel: string;
  joinedAt: string;
  joinedAtLabel: string;
  updatedAt: string;
  updatedAtLabel: string;
  birthDate: string;
  birthDateLabel: string;
  major: string;
  majorCategory: string;
  job: string;
  jobCategory: string;
  supportPrograms: string[];
  courseHistory: string[];
  brand: MemberBrand;
  role: string;
  tagValue: string | null;
  memos: MemberMemoRecord[];
  applicationHistory: MemberApplicationHistoryRecord[];
  rawMetadata: Record<string, unknown>;
};

export type MemberApplicationHistoryRecord = {
  id: string;
  courseName: string;
  appliedAt: string;
  status: string;
  applicationType: 'pre' | 'formal' | 'open_notification';
  content: string;
};

export type MemberMemoRecord = {
  id: string;
  brand: MemberBrand | string | null;
  content: string;
  authorId: string;
  authorOrg: string;
  createdAt: string;
  authorName: string;
};

type MemberDataLoadResult = {
  rows: MemberViewRow[];
  programGroups: MemberCourseGroup[];
  warning?: string;
};

export type MemberPreApplicantRow = {
  id: string;
  userId: string | null;
  linkedMemberId: string | null;
  name: string;
  age: number | null;
  ageLabel: string;
  phone: string;
  email: string;
  appliedAtDate: string;
  appliedAt: string;
  appliedAtLabel: string;
  programName: string;
  referralSource: string;
  stage: string;
  brand: MemberBrand;
  applicationType: 'pre' | 'formal';
};

export type CourseApplicantRow = {
  id: string;
  userId: string | null;
  linkedMemberId: string | null;
  name: string;
  age: number | null;
  ageLabel: string;
  phone: string;
  email: string;
  appliedAtDate: string;
  appliedAt: string;
  appliedAtLabel: string;
  programId: string;
  programName: string;
  referralSource: string;
  stage: string;
  brand: MemberBrand;
  applicationType: 'pre' | 'formal';
  signupStatus: '가입 완료' | '미가입';
  evaluationsLabel: string;
  formDataItems: MemberApplicationFormDataItem[];
  formDataLabel: string;
  smsHistoryCount: number;
  smsHistoryLabel: string;
};

export type MemberPreApplicantDataLoadResult = {
  rows: MemberPreApplicantRow[];
  linkedMembers: MemberViewRow[];
  programGroups: MemberCourseGroup[];
  warning?: string;
};

export type CourseApplicantDataLoadResult = {
  rows: CourseApplicantRow[];
  linkedMembers: MemberViewRow[];
  warning?: string;
};

export type MemberApplicationType = 'pre' | 'formal';

export type MemberOpenNotificationRow = {
  id: string;
  userId: string | null;
  linkedMemberId: string | null;
  name: string;
  age: number | null;
  ageLabel: string;
  phone: string;
  email: string;
  categories: string;
  expectation: string;
  agreePersonal: boolean;
  appliedAt: string;
  appliedAtLabel: string;
  brand: MemberBrand;
  tagValue: string | null;
  memoCount: number;
};

export type MemberOpenNotificationDataLoadResult = {
  rows: MemberOpenNotificationRow[];
  linkedMembers: MemberViewRow[];
  warning?: string;
};

const WORKSPACE_BRAND_MAP: Record<MemberWorkspace, MemberBrand> = {
  스팩: 'SNIPERFACTORY',
  인사: 'INSIDEOUT',
};

const WORKSPACE_BRAND_ALIASES: Record<MemberWorkspace, MemberBrand[]> = {
  스팩: ['SNIPERFACTORY', 'SFACSPACE'],
  인사: ['INSIDEOUT'],
};

const MOCK_PROGRAMS: MemberProgramRecord[] = [
  { id: 'program-1', name: '데이터 분석 기초 과정', brand: 'SFACSPACE' },
  { id: 'program-2', name: 'AI 업무 자동화 실무', brand: 'SFACSPACE' },
  { id: 'program-3', name: '브랜딩 콘텐츠 제작', brand: 'SFACSPACE' },
  { id: 'program-4', name: '커리어 전환 부트캠프', brand: 'INSIDEOUT' },
  { id: 'program-5', name: '직무 역량 강화 과정', brand: 'INSIDEOUT' },
  { id: 'program-6', name: '현업형 포트폴리오 과정', brand: 'INSIDEOUT' },
];

const MOCK_USERS: MemberUserRecord[] = [
  {
    id: 'member-1',
    name: '김민지',
    email: 'kim.minji@example.com',
    phone: '010-1234-5678',
    role: 'USER',
    brand: 'SFACSPACE',
    sms_consent: true,
    created_at: '2026-06-18T09:10:00Z',
    birth_date: '1998-03-14',
    metadata: {
      birth: '1998-03-14',
      status: '취업준비',
      interest: '데이터분석',
      major: '경영학',
      job: '기획',
      signup_channel: 'kakao',
    },
  },
  {
    id: 'member-2',
    name: '이서연',
    email: 'lee.seoyeon@example.com',
    phone: '010-2222-3344',
    role: 'USER',
    brand: 'SFACSPACE',
    sms_consent: false,
    created_at: '2026-05-02T03:20:00Z',
    birthdate: '1995-11-22',
    metadata: {
      birth: '1995-11-22',
      status: '재직',
      interest: '마케팅',
      major: '광고홍보학',
      job: '마케팅',
    },
  },
  {
    id: 'member-3',
    name: '박준호',
    email: 'park.junho@example.com',
    phone: '010-7788-9911',
    role: 'USER',
    brand: 'SFACSPACE',
    sms_consent: true,
    created_at: '2026-03-16T13:05:00Z',
    birth_date: '1989-08-05',
    metadata: {
      birth: '1989-08-05',
      status: '재직',
      interest: 'AI활용',
      major: '컴퓨터공학',
      job: '개발',
      signup_channel: 'kakao',
    },
  },
  {
    id: 'member-4',
    name: '최유진',
    email: 'choi.yujin@example.com',
    phone: '010-4444-2211',
    role: 'USER',
    brand: 'INSIDEOUT',
    sms_consent: true,
    created_at: '2026-06-28T11:40:00Z',
    birth_date: '2000-01-03',
    metadata: {
      birth: '2000-01-03',
      status: '구직',
      interest: 'UIUX',
      major: '시각디자인',
      job: '디자인',
    },
  },
  {
    id: 'member-5',
    name: '정다은',
    email: 'jung.daeun@example.com',
    phone: '010-5555-9988',
    role: 'USER',
    brand: 'INSIDEOUT',
    sms_consent: false,
    created_at: '2026-04-23T02:00:00Z',
    birth_date: '1992-07-19',
    metadata: {
      birth: '1992-07-19',
      status: '취업준비',
      interest: '기획',
      major: '교육학',
      job: '운영',
      signup_channel: 'kakao',
    },
  },
  {
    id: 'member-6',
    name: '한지우',
    email: 'han.jiwoo@example.com',
    phone: '010-6633-4411',
    role: 'USER',
    brand: 'INSIDEOUT',
    sms_consent: true,
    created_at: '2026-02-11T05:45:00Z',
    birth_date: '1986-09-30',
    metadata: {
      birth: '1986-09-30',
      status: '재직',
      interest: '퍼실리테이션',
      major: '교육공학',
      job: '교육운영',
    },
  },
];

const MOCK_APPLICATIONS: MemberApplicationRecord[] = [
  {
    id: 'app-1',
    user_id: 'member-1',
    program_id: 'program-1',
    brand: 'SFACSPACE',
    name: '김민지',
    phone: '010-1234-5678',
    application_type: 'pre',
    created_at: '2026-06-20T02:00:00Z',
    form_data: [
      { question: '이름을 입력해주세요.', answer: '김민지', answerKey: 'name' },
      { question: '연락 가능한 휴대폰 번호를 입력해 주세요.', answer: '010-1234-5678', answerKey: 'phone' },
    ],
  },
  {
    id: 'app-2',
    user_id: 'member-1',
    program_id: 'program-2',
    brand: 'SFACSPACE',
    name: '김민지',
    phone: '010-1234-5678',
    application_type: 'formal',
    created_at: '2026-06-28T05:30:00Z',
    form_data: [
      { question: '이름을 입력해주세요.', answer: '김민지', answerKey: 'name' },
      { question: '이메일 주소를 입력해주세요.', answer: 'kim.minji@example.com', answerKey: 'email' },
    ],
  },
  { id: 'app-3', user_id: 'member-2', program_id: 'program-3', brand: 'SFACSPACE', name: '이서연', phone: '010-2222-3344', application_type: 'formal', created_at: '2026-06-29T03:20:00Z' },
  { id: 'app-4', user_id: 'member-4', program_id: 'program-4', brand: 'INSIDEOUT', name: '최유진', phone: '010-4444-2211', application_type: 'pre', created_at: '2026-06-29T10:10:00Z' },
  { id: 'app-5', user_id: 'member-5', program_id: 'program-5', brand: 'INSIDEOUT', name: '정다은', phone: '010-5555-9988', application_type: 'formal', created_at: '2026-06-30T01:00:00Z' },
  { id: 'app-6', user_id: 'member-6', program_id: 'program-6', brand: 'INSIDEOUT', name: '한지우', phone: '010-6633-4411', application_type: 'pre', created_at: '2026-06-30T07:40:00Z' },
];

const MOCK_OPEN_NOTIFICATIONS: MemberOpenNotificationRecord[] = [
  {
    id: 'open-noti-1',
    created_at: '2026-06-21T01:30:00Z',
    categories: 'UX/UI, 서비스기획',
    phone: '010-1234-5678',
    email: 'kim.minji@example.com',
    expectation: '상세 일정과 모집 안내를 받고 싶습니다.',
    agree_personal: true,
    brand: 'SFACSPACE',
    user_id: 'member-1',
  },
  {
    id: 'open-noti-2',
    created_at: '2026-06-24T05:10:00Z',
    categories: '백엔드 개발, 데이터',
    phone: '010-4444-2211',
    email: 'choi.yujin@example.com',
    expectation: '참여 가능 여부를 확인하고 싶어요.',
    agree_personal: false,
    brand: 'INSIDEOUT',
    user_id: 'member-4',
  },
  {
    id: 'open-noti-3',
    created_at: '2026-06-29T10:20:00Z',
    categories: '마케팅, 콘텐츠',
    phone: '010-6633-4411',
    email: 'han.jiwoo@example.com',
    expectation: '다음 기수 안내를 부탁드립니다.',
    agree_personal: true,
    brand: 'INSIDEOUT',
    user_id: 'member-6',
  },
];

const MOCK_COURSES_BY_INDEX = [
  ['챗GPT 업무 자동화', 'AI로 만드는 제안서'],
  ['포트폴리오 실전 제작', '데이터 기반 문제 해결'],
  ['프로젝트 기획과 실행'],
  ['UX 리서치 입문', '서비스 기획 실무'],
  ['취업 포트폴리오 완성', '직무 인터뷰 대비'],
  ['강의 운영 설계', '코칭 커뮤니케이션'],
];

export function getMemberWorkspaceBrand(workspace: MemberWorkspace): MemberBrand {
  return WORKSPACE_BRAND_MAP[workspace];
}

function getMemberWorkspaceBrandAliases(workspace: MemberWorkspace): MemberBrand[] {
  return WORKSPACE_BRAND_ALIASES[workspace];
}

export async function loadMemberManagementRows(workspace: MemberWorkspace): Promise<MemberDataLoadResult> {
  const brand = getMemberWorkspaceBrand(workspace);
  const allowedBrands = getMemberWorkspaceBrandAliases(workspace);

  if (!isSupabaseConfigured) {
    return {
      rows: createMockRows(brand, allowedBrands),
      programGroups: createMockProgramGroups(allowedBrands),
    };
  }

  const client = getSupabaseClient();

  const [usersResult, applicationsResult, programsResult, businessesResult, openNotificationsResult] = await Promise.all([
    client.from('users').select('*'),
    client.from('applications').select('*'),
    client.from('programs').select('*'),
    client.from('businesses').select('id,name,brand').eq('brand', brand),
    client.from('pre_open_notifications').select('*'),
  ]);

  const applications = (applicationsResult.data ?? []) as MemberApplicationRecord[];
  const programs = (programsResult.data ?? []) as MemberProgramRecord[];
  const businesses = (businessesResult.data ?? []) as Array<{ id: string; name: string | null; brand: string | null }>;
  const openNotifications = (openNotificationsResult.data ?? []) as MemberOpenNotificationRecord[];
  const syncWarning = await syncApplicantUsersFromApplications(client, (usersResult.data ?? []) as MemberUserRecord[], applications, allowedBrands, brand);
  const refreshedUsersResult = await client.from('users').select('*').eq('role', 'USER');
  const users = (refreshedUsersResult.data ?? []) as MemberUserRecord[];

  const rows = buildRowsFromSupabase(users, applications, programs, openNotifications, allowedBrands, brand);
  const warning = [usersResult.error, refreshedUsersResult.error, applicationsResult.error, programsResult.error, businessesResult.error, openNotificationsResult.error, syncWarning]
    .filter(Boolean)
    .map((error) => (typeof error === 'string' ? error : error?.message ?? '알 수 없는 오류'));

  return {
    rows,
    programGroups: buildCourseGroupsFromSupabase(programs, businesses, allowedBrands, brand),
    warning: warning.length ? warning.join(' / ') : undefined,
  };
}

export async function loadApplicantManagementRows(
  workspace: MemberWorkspace,
  applicationType: MemberApplicationType,
): Promise<MemberPreApplicantDataLoadResult> {
  const brand = getMemberWorkspaceBrand(workspace);
  const allowedBrands = getMemberWorkspaceBrandAliases(workspace);

  if (!isSupabaseConfigured) {
    const linkedMembers = createMockRows(brand, allowedBrands);
    return {
      rows: createMockApplicantRows(linkedMembers, allowedBrands, brand, applicationType),
      linkedMembers,
      programGroups: createMockProgramGroups(allowedBrands),
    };
  }

  const client = getSupabaseClient();

  const [usersResult, applicationsResult, programsResult, businessesResult, openNotificationsResult] = await Promise.all([
    client.from('users').select('*'),
    client.from('applications').select('*'),
    client.from('programs').select('*'),
    client.from('businesses').select('id,name,brand').eq('brand', brand),
    client.from('pre_open_notifications').select('*'),
  ]);

  const applications = (applicationsResult.data ?? []) as MemberApplicationRecord[];
  const programs = (programsResult.data ?? []) as MemberProgramRecord[];
  const businesses = (businessesResult.data ?? []) as Array<{ id: string; name: string | null; brand: string | null }>;
  const openNotifications = (openNotificationsResult.data ?? []) as MemberOpenNotificationRecord[];
  const syncWarning = await syncApplicantUsersFromApplications(client, (usersResult.data ?? []) as MemberUserRecord[], applications, allowedBrands, brand);
  const refreshedUsersResult = await client.from('users').select('*').eq('role', 'USER');
  const users = (refreshedUsersResult.data ?? []) as MemberUserRecord[];

  const linkedMembers = buildRowsFromSupabase(users, applications, programs, openNotifications, allowedBrands, brand);
  const warning = [usersResult.error, refreshedUsersResult.error, applicationsResult.error, programsResult.error, businessesResult.error, openNotificationsResult.error, syncWarning]
    .filter(Boolean)
    .map((error) => (typeof error === 'string' ? error : error?.message ?? '알 수 없는 오류'));

  return {
    rows: buildApplicantRowsFromSupabase(users, applications, programs, allowedBrands, brand, linkedMembers, applicationType),
    linkedMembers,
    programGroups: buildCourseGroupsFromSupabase(programs, businesses, allowedBrands, brand),
    warning: warning.length ? warning.join(' / ') : undefined,
  };
}

export async function loadPreApplicantManagementRows(workspace: MemberWorkspace): Promise<MemberPreApplicantDataLoadResult> {
  return loadApplicantManagementRows(workspace, 'pre');
}

export async function loadFormalApplicantManagementRows(workspace: MemberWorkspace): Promise<MemberPreApplicantDataLoadResult> {
  return loadApplicantManagementRows(workspace, 'formal');
}

export async function loadCourseApplicantManagementRows(
  workspace: MemberWorkspace,
  programId: string,
): Promise<CourseApplicantDataLoadResult> {
  const brand = getMemberWorkspaceBrand(workspace);
  const allowedBrands = getMemberWorkspaceBrandAliases(workspace);

  if (!isSupabaseConfigured) {
    const linkedMembers = createMockRows(brand, allowedBrands);
    return {
      rows: createMockCourseApplicantRows(linkedMembers, allowedBrands, brand, programId),
      linkedMembers,
    };
  }

  const client = getSupabaseClient();

  const [usersResult, applicationsResult, programsResult, businessesResult, openNotificationsResult] = await Promise.all([
    client.from('users').select('*'),
    client.from('applications').select('*'),
    client.from('programs').select('*'),
    client.from('businesses').select('id,name,brand').eq('brand', brand),
    client.from('pre_open_notifications').select('*'),
  ]);

  const applications = (applicationsResult.data ?? []) as MemberApplicationRecord[];
  const programs = (programsResult.data ?? []) as MemberProgramRecord[];
  const businesses = (businessesResult.data ?? []) as Array<{ id: string; name: string | null; brand: string | null }>;
  const openNotifications = (openNotificationsResult.data ?? []) as MemberOpenNotificationRecord[];
  const syncWarning = await syncApplicantUsersFromApplications(client, (usersResult.data ?? []) as MemberUserRecord[], applications, allowedBrands, brand);
  const refreshedUsersResult = await client.from('users').select('*').eq('role', 'USER');
  const users = (refreshedUsersResult.data ?? []) as MemberUserRecord[];

  const linkedMembers = buildRowsFromSupabase(users, applications, programs, openNotifications, allowedBrands, brand);
  const warning = [usersResult.error, refreshedUsersResult.error, applicationsResult.error, programsResult.error, businessesResult.error, openNotificationsResult.error, syncWarning]
    .filter(Boolean)
    .map((error) => (typeof error === 'string' ? error : error?.message ?? '알 수 없는 오류'));

  return {
    rows: buildCourseApplicantRowsFromSupabase(users, applications, programs, allowedBrands, brand, linkedMembers, programId),
    linkedMembers,
    warning: warning.length ? warning.join(' / ') : undefined,
  };
}

export async function persistMemberTagState(memberId: string, isTagged: boolean): Promise<void> {
  if (!isSupabaseConfigured) return;

  const client = getSupabaseClient();
  const { error } = await client.from('users').update({ tag: isTagged ? 'marked' : null }).eq('id', memberId);

  if (error) throw error;
}

export async function persistMemberMemos(memberId: string, memos: MemberMemoRecord[]): Promise<void> {
  if (!isSupabaseConfigured) return;

  const client = getSupabaseClient();
  const { error } = await client.from('users').update({ memos }).eq('id', memberId);

  if (error) throw error;
}

export async function persistMemberMarketingConsent(memberId: string, smsConsent: boolean): Promise<void> {
  if (!isSupabaseConfigured) return;

  const client = getSupabaseClient();
  const { data, error: fetchError } = await client.from('users').select('metadata').eq('id', memberId).single();
  if (fetchError) throw fetchError;

  const currentMetadata = normalizeMetadata((data as unknown as MemberUserRecord | null)?.metadata);
  const nextMetadata = {
    ...currentMetadata,
    sms_consent: smsConsent,
  };

  const { error } = await client.from('users').update({ metadata: nextMetadata, updated_at: new Date().toISOString() }).eq('id', memberId);
  if (error) throw error;
}

async function syncApplicantUsersFromApplications(
  client: ReturnType<typeof getSupabaseClient>,
  users: MemberUserRecord[],
  applications: MemberApplicationRecord[],
  allowedBrands: MemberBrand[],
  fallbackBrand: MemberBrand,
) {
  const existingContactKeys = new Set(
    users
      .filter((user) => allowedBrands.includes((user.brand ?? '').toUpperCase() as MemberBrand))
      .map((user) => makeUserIdentityKey(user.brand ?? fallbackBrand, user.name ?? '', user.phone ?? ''))
      .filter(Boolean),
  );
  const existingEmailKeys = new Set(
    users
      .filter((user) => allowedBrands.includes((user.brand ?? '').toUpperCase() as MemberBrand))
      .map((user) => makeUserEmailKey(user.brand ?? fallbackBrand, user.email ?? ''))
      .filter(Boolean),
  );
  const existingUserIds = new Set(users.map((user) => user.id));
  const errors: string[] = [];
  const now = new Date().toISOString();

  for (const application of applications) {
    if (!allowedBrands.includes((application.brand ?? '').toUpperCase() as MemberBrand)) continue;
    if (normalizeApplicationType(application.application_type) === null) continue;

    const name = application.name?.trim() ?? '';
    const phone = application.phone?.trim() ?? '';
    const email = application.email?.trim() ?? '';
    const brand = (application.brand as MemberBrand) ?? fallbackBrand;
    const contactKey = makeUserIdentityKey(brand, name, phone);
    const emailKey = makeUserEmailKey(brand, email);
    const userId = application.user_id?.trim() || '';
    const shouldCreate =
      Boolean(userId || contactKey || emailKey) &&
      (!userId ? !existingContactKeys.has(contactKey) && !existingEmailKeys.has(emailKey) : !existingUserIds.has(userId));
    if (!shouldCreate) continue;

    const nextUserId = userId || (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function' ? crypto.randomUUID() : `applicant-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`);
    const { error } = await client.from('users').insert(
      {
        id: nextUserId,
        name: name || null,
        email: email || null,
        phone: phone || null,
        role: 'USER',
        brand,
        organization: null,
        metadata: { sms_consent: false },
        tag: null,
        memos: [],
        company_id: null,
        status: '미가입',
        created_at: application.created_at ?? now,
        updated_at: application.updated_at ?? now,
      },
    );
    if (error) {
      errors.push(`${name || '지원자'}: ${error.message}`);
      continue;
    }

    if (contactKey) {
      existingContactKeys.add(contactKey);
    }
    if (emailKey) {
      existingEmailKeys.add(emailKey);
    }
    existingUserIds.add(nextUserId);
  }

  return errors.length ? errors.join(' / ') : null;
}

function buildRowsFromSupabase(
  users: MemberUserRecord[],
  applications: MemberApplicationRecord[],
  programs: MemberProgramRecord[],
  openNotifications: MemberOpenNotificationRecord[],
  allowedBrands: MemberBrand[],
  brand: MemberBrand,
): MemberViewRow[] {
  const programNameById = new Map(programs.map((program) => [program.id, resolveProgramLabel(program)]));
  const userRows = users.filter(
    (user) => allowedBrands.includes((user.brand ?? '').toUpperCase() as MemberBrand) && isUserRole(user.role),
  );

  const appsByUserId = new Map<string, string[]>();
  const appsByContact = new Map<string, string[]>();
  const finalCourseByUserId = new Map<string, string[]>();
  const finalCourseByContact = new Map<string, string[]>();
  const appHistoryByContact = new Map<string, MemberApplicationHistoryRecord[]>();
  const appHistoryByUserId = new Map<string, MemberApplicationHistoryRecord[]>();
  const openNotificationHistoryByPhone = new Map<string, MemberApplicationHistoryRecord[]>();
  const openNotificationHistoryByUserId = new Map<string, MemberApplicationHistoryRecord[]>();

  openNotifications
    .filter((notification) => allowedBrands.includes((notification.brand ?? '').toUpperCase() as MemberBrand))
    .forEach((notification, index) => {
      const appliedAt = normalizeDateTimeValue(notification.created_at) || formatDateTimeFallback(index + applications.length);
      const content = [
        notification.categories?.trim() ? `신청분야: ${notification.categories.trim()}` : '',
        notification.expectation?.trim() ? `기대하는점: ${notification.expectation.trim()}` : '',
        notification.agree_personal === true ? '마케팅수신동의: 동의' : '마케팅수신동의: 미동의',
      ]
        .filter(Boolean)
        .join('\n');

      const historyRecord: MemberApplicationHistoryRecord = {
        id: notification.id,
        courseName: '오픈 알림 신청',
        appliedAt,
        status: '신청완료',
        applicationType: 'open_notification',
        content,
      };

      if (notification.user_id) {
        const history = openNotificationHistoryByUserId.get(notification.user_id) ?? [];
        history.push(historyRecord);
        openNotificationHistoryByUserId.set(notification.user_id, history);
      }

      const phoneKey = makePhoneKey(notification.phone ?? '');
      if (phoneKey) {
        const history = openNotificationHistoryByPhone.get(phoneKey) ?? [];
        history.push(historyRecord);
        openNotificationHistoryByPhone.set(phoneKey, history);
      }
    });

  applications
    .filter((application) => allowedBrands.includes((application.brand ?? '').toUpperCase() as MemberBrand))
    .forEach((application, index) => {
      const applicationType = normalizeApplicationType(application.application_type);
      if (!applicationType) return;

      const programName = programNameById.get(application.program_id ?? '') ?? '';
      if (!programName) return;
      const appliedAt = normalizeDateTimeValue(
        application.created_at ?? application.updated_at ?? application.applied_at ?? application.createdAt,
      ) || formatDateTimeFallback(index);
      const content =
        stringifyValue(application.content) ||
        stringifyValue(application.message) ||
        formatApplicationFormData(application.form_data) ||
        `${programName} 지원 내용입니다.`;
      const historyRecord: MemberApplicationHistoryRecord = {
        id: application.id,
        courseName: programName,
        appliedAt,
        status: stringifyValue(application.status) || '지원완료',
        applicationType,
        content,
      };

      if (application.user_id) {
        const userPrograms = appsByUserId.get(application.user_id) ?? [];
        appsByUserId.set(application.user_id, uniqueList([...userPrograms, programName]));

        const history = appHistoryByUserId.get(application.user_id) ?? [];
        history.push(historyRecord);
        appHistoryByUserId.set(application.user_id, history);

        if (applicationType === 'formal' && normalizeFormalApplicantStage(stringifyValue(application.stage)) === '최종합격') {
          const finalPrograms = finalCourseByUserId.get(application.user_id) ?? [];
          finalCourseByUserId.set(application.user_id, uniqueList([...finalPrograms, programName]));
        }
      }

      const contactKey = makeContactKey(application.name ?? '', application.phone ?? '');
      if (contactKey) {
        const contactPrograms = appsByContact.get(contactKey) ?? [];
        appsByContact.set(contactKey, uniqueList([...contactPrograms, programName]));

        const contactHistory = appHistoryByContact.get(contactKey) ?? [];
        contactHistory.push(historyRecord);
        appHistoryByContact.set(contactKey, contactHistory);

        if (applicationType === 'formal' && normalizeFormalApplicantStage(stringifyValue(application.stage)) === '최종합격') {
          const finalPrograms = finalCourseByContact.get(contactKey) ?? [];
          finalCourseByContact.set(contactKey, uniqueList([...finalPrograms, programName]));
        }
      }
    });

  return userRows.map((user, index) => {
    const metadata = normalizeMetadata(user.metadata);
    const contactKey = makeContactKey(user.name ?? '', user.phone ?? '');
    const phoneKey = makePhoneKey(user.phone ?? '');
    const supportPrograms = uniqueList([
      ...(appsByUserId.get(user.id) ?? []),
      ...(contactKey ? appsByContact.get(contactKey) ?? [] : []),
    ]);
    const courseHistory = uniqueList([
      ...(finalCourseByUserId.get(user.id) ?? []),
      ...(contactKey ? finalCourseByContact.get(contactKey) ?? [] : []),
    ]);

    return {
      id: user.id,
      name: user.name ?? '이름 없음',
      email: user.email ?? '',
      ageLabel: formatAgeLabel(resolveAge(user)),
      age: resolveAge(user),
      phone: formatPhone(user.phone),
      status: normalizeEmploymentStatus(stringifyValue(metadata.status)),
      signupStatus: normalizeSignupStatus(user.status ?? stringifyValue(metadata.signup_status) ?? stringifyValue(metadata.status)),
      interest: stringifyValue(metadata.interest) || '미지정',
      smsConsent:
        typeof metadata.sms_consent === 'boolean'
          ? metadata.sms_consent
          : typeof user.sms_consent === 'boolean'
            ? user.sms_consent
            : null,
      signupLabel: buildSignupLabel(metadata),
      joinedAt: normalizeDateValue(user.created_at),
      joinedAtLabel: formatDateLabel(user.created_at),
      updatedAt: normalizeDateValue(user.updated_at),
      updatedAtLabel: formatDateLabel(user.updated_at),
      birthDate: normalizeDateValue(extractMetadataBirth(metadata) ?? user.birth_date ?? user.birthdate),
      birthDateLabel: formatDateLabel(extractMetadataBirth(metadata) ?? user.birth_date ?? user.birthdate),
      major: stringifyValue(metadata.major) || '미지정',
      majorCategory: categorizeMajor(stringifyValue(metadata.major)),
      job: stringifyValue(metadata.job) || '미지정',
      jobCategory: categorizeJob(stringifyValue(metadata.job)),
      supportPrograms,
      courseHistory,
      brand: (user.brand as MemberBrand) ?? brand,
      role: String(user.role ?? ''),
      tagValue: normalizeTagValue(user.tag),
      memos: parseMemberMemos(user.memos, brand),
      applicationHistory: uniqueApplicationHistory([
        ...(appHistoryByUserId.get(user.id) ?? []),
        ...(contactKey ? appHistoryByContact.get(contactKey) ?? [] : []),
        ...(openNotificationHistoryByUserId.get(user.id) ?? []),
        ...(phoneKey ? openNotificationHistoryByPhone.get(phoneKey) ?? [] : []),
      ]).sort((left, right) => right.appliedAt.localeCompare(left.appliedAt, 'ko')),
      rawMetadata: metadata,
    };
  });
}

function buildApplicantRowsFromSupabase(
  users: MemberUserRecord[],
  applications: MemberApplicationRecord[],
  programs: MemberProgramRecord[],
  allowedBrands: MemberBrand[],
  brand: MemberBrand,
  linkedMembers: MemberViewRow[],
  targetApplicationType: MemberApplicationType,
): MemberPreApplicantRow[] {
  const programNameById = new Map(programs.map((program) => [program.id, resolveProgramLabel(program)]));
  const linkedMemberByUserId = new Map(linkedMembers.map((member) => [member.id, member]));
  const linkedMemberByContact = new Map(linkedMembers.map((member) => [makeContactKey(member.name, member.phone), member]));
  const userById = new Map(users.map((user) => [user.id, user]));

  return applications
    .filter((application) => allowedBrands.includes((application.brand ?? '').toUpperCase() as MemberBrand))
    .map((application, index) => {
      const applicationType = normalizeApplicationType(application.application_type);
      if (applicationType !== targetApplicationType) return null;

      const programName = programNameById.get(application.program_id ?? '') ?? '미지정';
      const appliedAtValue = normalizeDateTimeValue(application.created_at ?? application.updated_at ?? application.applied_at ?? application.createdAt);
      const fallbackAppliedAt = formatDateTimeFallback(index);
      const user = application.user_id ? userById.get(application.user_id) ?? null : null;
      const linkedMember =
        (application.user_id ? linkedMemberByUserId.get(application.user_id) : null) ??
        linkedMemberByContact.get(makeContactKey(application.name ?? '', application.phone ?? '')) ??
        null;
      const age = linkedMember?.age ?? (user ? resolveAge(user) : null);

      return {
        id: application.id,
        userId: application.user_id ?? null,
        linkedMemberId: linkedMember?.id ?? null,
        name: application.name?.trim() || linkedMember?.name || user?.name || '이름 없음',
        age,
        ageLabel: age === null ? '-' : `${age}세`,
        phone: formatPhone(application.phone ?? user?.phone ?? linkedMember?.phone),
        email: application.email?.trim() || user?.email || linkedMember?.email || '-',
        appliedAtDate: normalizeDateValue(application.created_at ?? application.updated_at ?? application.applied_at ?? application.createdAt) || '',
        appliedAt: appliedAtValue || fallbackAppliedAt,
        appliedAtLabel: appliedAtValue || fallbackAppliedAt,
        programName,
        referralSource: application.referral_source?.trim() || '-',
        stage: application.stage?.trim() || '대기',
        brand: (application.brand as MemberBrand) ?? brand,
        applicationType: targetApplicationType,
      } satisfies MemberPreApplicantRow;
    })
    .filter(Boolean) as MemberPreApplicantRow[];
}

function buildCourseApplicantRowsFromSupabase(
  users: MemberUserRecord[],
  applications: MemberApplicationRecord[],
  programs: MemberProgramRecord[],
  allowedBrands: MemberBrand[],
  brand: MemberBrand,
  linkedMembers: MemberViewRow[],
  targetProgramId: string,
): CourseApplicantRow[] {
  const programNameById = new Map(programs.map((program) => [program.id, resolveProgramLabel(program)]));
  const linkedMemberByUserId = new Map(linkedMembers.map((member) => [member.id, member]));
  const linkedMemberByContact = new Map(linkedMembers.map((member) => [makeContactKey(member.name, member.phone), member]));
  const userById = new Map(users.map((user) => [user.id, user]));

  return applications
    .filter((application) => allowedBrands.includes((application.brand ?? '').toUpperCase() as MemberBrand))
    .filter((application) => application.program_id === targetProgramId)
    .map((application, index) => {
      const applicationType = normalizeApplicationType(application.application_type);
      if (!applicationType) return null;

      const programName = programNameById.get(application.program_id ?? '') ?? '미지정';
      const appliedAtValue = normalizeDateTimeValue(application.created_at ?? application.updated_at ?? application.applied_at ?? application.createdAt);
      const fallbackAppliedAt = formatDateTimeFallback(index);
      const user = application.user_id ? userById.get(application.user_id) ?? null : null;
      const linkedMember =
        (application.user_id ? linkedMemberByUserId.get(application.user_id) : null) ??
        linkedMemberByContact.get(makeContactKey(application.name ?? '', application.phone ?? '')) ??
        null;
      const age = linkedMember?.age ?? (user ? resolveAge(user) : null);
      const formDataItems = parseApplicationFormDataItems(application.form_data, ['name', 'phone']);
      const formDataLabel = formDataItems
        .map((item) => (item.question && item.answer ? `${item.question}: ${item.answer}` : item.answer || item.question))
        .filter(Boolean)
        .join('\n');
      const evaluationsLabel = formatApplicationEvaluations(application.evaluations);
      const smsHistoryCount = linkedMember?.applicationHistory?.length ?? 0;

      return {
        id: application.id,
        userId: application.user_id ?? null,
        linkedMemberId: linkedMember?.id ?? null,
        name: application.name?.trim() || linkedMember?.name || user?.name || '이름 없음',
        age,
        ageLabel: age === null ? '-' : `${age}세`,
        phone: formatPhone(application.phone ?? user?.phone ?? linkedMember?.phone),
        email: application.email?.trim() || user?.email || linkedMember?.email || '-',
        appliedAtDate: normalizeDateValue(application.created_at ?? application.updated_at ?? application.applied_at ?? application.createdAt) || '',
        appliedAt: appliedAtValue || fallbackAppliedAt,
        appliedAtLabel: appliedAtValue || fallbackAppliedAt,
        programId: application.program_id ?? targetProgramId,
        programName,
        referralSource: application.referral_source?.trim() || '-',
        stage: application.stage?.trim() || '대기',
        brand: (application.brand as MemberBrand) ?? brand,
        applicationType,
        signupStatus: application.user_id ? '가입 완료' : '미가입',
        evaluationsLabel,
        formDataItems,
        formDataLabel,
        smsHistoryCount,
        smsHistoryLabel: smsHistoryCount ? `${smsHistoryCount}건` : '0건',
      } satisfies CourseApplicantRow;
    })
    .filter(Boolean) as CourseApplicantRow[];
}

function createMockApplicantRows(
  linkedMembers: MemberViewRow[],
  allowedBrands: MemberBrand[],
  brand: MemberBrand,
  targetApplicationType: MemberApplicationType,
): MemberPreApplicantRow[] {
  const mockApplications = MOCK_APPLICATIONS.filter(
    (application) =>
      allowedBrands.includes((application.brand ?? '').toUpperCase() as MemberBrand) &&
      normalizeApplicationType(application.application_type) === targetApplicationType,
  );
  const programNameByBrand: Record<MemberBrand, string[]> = {
    SNIPERFACTORY: ['UXUI 인턴형 프로그램 9기', '프론트엔드 실무 부트캠프 2기', '데이터 분석 인턴형 프로그램 4기'],
    SFACSPACE: ['UXUI 인턴형 프로그램 9기', '프론트엔드 실무 부트캠프 2기', '데이터 분석 인턴형 프로그램 4기'],
    INSIDEOUT: ['커리어 전환 부트캠프', '직무 역량 강화 과정', '현업형 포트폴리오 과정'],
  };

  return mockApplications.map((application, index) => {
    const linkedMember = linkedMembers.find(
      (member) =>
        member.id === application.user_id ||
        makeContactKey(member.name, member.phone) === makeContactKey(application.name ?? '', application.phone ?? ''),
    );
    const appBrand = (application.brand ?? brand) as MemberBrand;
    const programList = programNameByBrand[appBrand] ?? programNameByBrand[brand];
    const appliedAt = normalizeDateTimeValue(application.created_at) || formatDateTimeFallback(index);
    const age = linkedMember?.age ?? null;
    const appliedAtDate = normalizeDateValue(application.created_at) || '';

    return {
      id: application.id,
      userId: application.user_id ?? null,
      linkedMemberId: linkedMember?.id ?? null,
      name: application.name?.trim() || linkedMember?.name || '이름 없음',
      age,
      ageLabel: age === null ? '-' : `${age}세`,
      phone: formatPhone(application.phone ?? linkedMember?.phone),
      email: application.email?.trim() || linkedMember?.email || '-',
      appliedAtDate,
      appliedAt,
      appliedAtLabel: appliedAt,
      programName: programList[index % programList.length] ?? '미지정',
      referralSource: application.referral_source?.trim() || '-',
      stage: application.stage?.trim() || '대기',
      brand: appBrand,
      applicationType: targetApplicationType,
    };
  });
}

function createMockCourseApplicantRows(
  linkedMembers: MemberViewRow[],
  allowedBrands: MemberBrand[],
  brand: MemberBrand,
  targetProgramId: string,
): CourseApplicantRow[] {
  const mockApplications = MOCK_APPLICATIONS.filter(
    (application) =>
      allowedBrands.includes((application.brand ?? '').toUpperCase() as MemberBrand) && application.program_id === targetProgramId,
  );
  const programNameByBrand: Record<MemberBrand, string[]> = {
    SNIPERFACTORY: ['UXUI 인턴형 프로그램 9기', '프론트엔드 실무 부트캠프 2기', '데이터 분석 인턴형 프로그램 4기'],
    SFACSPACE: ['UXUI 인턴형 프로그램 9기', '프론트엔드 실무 부트캠프 2기', '데이터 분석 인턴형 프로그램 4기'],
    INSIDEOUT: ['커리어 전환 부트캠프', '직무 역량 강화 과정', '현업형 포트폴리오 과정'],
  };

  return mockApplications.map((application, index) => {
    const linkedMember = linkedMembers.find(
      (member) =>
        member.id === application.user_id ||
        makeContactKey(member.name, member.phone) === makeContactKey(application.name ?? '', application.phone ?? ''),
    );
    const appBrand = (application.brand ?? brand) as MemberBrand;
    const programList = programNameByBrand[appBrand] ?? programNameByBrand[brand];
    const appliedAt = normalizeDateTimeValue(application.created_at) || formatDateTimeFallback(index);
    const age = linkedMember?.age ?? null;
    const appliedAtDate = normalizeDateValue(application.created_at) || '';
    const formDataItems = parseApplicationFormDataItems(application.form_data, ['name', 'phone']);
    const formDataLabel = formDataItems.map((item) => (item.question && item.answer ? `${item.question}: ${item.answer}` : item.answer || item.question)).join('\n');
    const smsHistoryCount = linkedMember?.applicationHistory?.length ?? 0;

    return {
      id: application.id,
      userId: application.user_id ?? null,
      linkedMemberId: linkedMember?.id ?? null,
      name: application.name?.trim() || linkedMember?.name || '이름 없음',
      age,
      ageLabel: age === null ? '-' : `${age}세`,
      phone: formatPhone(application.phone ?? linkedMember?.phone),
      email: application.email?.trim() || linkedMember?.email || '-',
      appliedAtDate,
      appliedAt,
      appliedAtLabel: appliedAt,
      programId: application.program_id ?? targetProgramId,
      programName: programList[index % programList.length] ?? '미지정',
      referralSource: application.referral_source?.trim() || '-',
      stage: application.stage?.trim() || '대기',
      brand: appBrand,
      applicationType: normalizeApplicationType(application.application_type) ?? 'pre',
      signupStatus: application.user_id ? '가입 완료' : '미가입',
      evaluationsLabel: formatApplicationEvaluations(application.evaluations),
      formDataItems,
      formDataLabel,
      smsHistoryCount,
      smsHistoryLabel: smsHistoryCount ? `${smsHistoryCount}건` : '0건',
    };
  });
}

function createMockRows(brand: MemberBrand, allowedBrands: MemberBrand[]): MemberViewRow[] {
  const users = MOCK_USERS.filter((user) => allowedBrands.includes((user.brand ?? '').toUpperCase() as MemberBrand) && isUserRole(user.role));
  const applications = MOCK_APPLICATIONS.filter((application) => allowedBrands.includes((application.brand ?? '').toUpperCase() as MemberBrand));
  return buildRowsFromSupabase(
    users,
    applications,
    MOCK_PROGRAMS.filter((program) => allowedBrands.includes(program.brand as MemberBrand)),
    MOCK_OPEN_NOTIFICATIONS.filter((notification) => allowedBrands.includes((notification.brand ?? '').toUpperCase() as MemberBrand)),
    allowedBrands,
    brand,
  );
}

export async function loadOpenNotificationManagementRows(workspace: MemberWorkspace): Promise<MemberOpenNotificationDataLoadResult> {
  const brand = getMemberWorkspaceBrand(workspace);
  const allowedBrands = getMemberWorkspaceBrandAliases(workspace);

  if (!isSupabaseConfigured) {
    const linkedMembers = createMockRows(brand, allowedBrands);
    return {
      rows: createMockOpenNotificationRows(linkedMembers, allowedBrands, brand),
      linkedMembers,
    };
  }

  const client = getSupabaseClient();

  const [usersResult, applicationsResult, programsResult, openNotificationsResult] = await Promise.all([
    client.from('users').select('*'),
    client.from('applications').select('*'),
    client.from('programs').select('*'),
    client.from('pre_open_notifications').select('*'),
  ]);

  const users = (usersResult.data ?? []) as MemberUserRecord[];
  const applications = (applicationsResult.data ?? []) as MemberApplicationRecord[];
  const programs = (programsResult.data ?? []) as MemberProgramRecord[];
  const openNotifications = (openNotificationsResult.data ?? []) as MemberOpenNotificationRecord[];

  const linkedMembers = buildRowsFromSupabase(users, applications, programs, openNotifications, allowedBrands, brand);
  const warning = [usersResult.error, applicationsResult.error, programsResult.error, openNotificationsResult.error]
    .filter(Boolean)
    .map((error) => error?.message ?? '알 수 없는 오류');

  return {
    rows: buildOpenNotificationRowsFromSupabase(users, openNotifications, allowedBrands, brand, linkedMembers),
    linkedMembers,
    warning: warning.length ? warning.join(' / ') : undefined,
  };
}

function createMockProgramGroups(allowedBrands: MemberBrand[]): MemberCourseGroup[] {
  const businessByBrand: Record<MemberBrand, Array<{ id: string; label: string }>> = {
    SNIPERFACTORY: [
      { id: 'mock-business-1', label: '스팩 대표 사업' },
      { id: 'mock-business-2', label: '스팩 보조 사업' },
    ],
    SFACSPACE: [
      { id: 'mock-business-1', label: '스팩 대표 사업' },
      { id: 'mock-business-2', label: '스팩 보조 사업' },
    ],
    INSIDEOUT: [
      { id: 'mock-business-3', label: '인사 대표 사업' },
      { id: 'mock-business-4', label: '인사 보조 사업' },
    ],
  };

  const programsByBrand = MOCK_PROGRAMS.filter((program) => allowedBrands.includes((program.brand ?? '').toUpperCase() as MemberBrand));
  const groups = allowedBrands.flatMap((allowedBrand) => {
    const businessGroups = businessByBrand[allowedBrand];
    const brandPrograms = programsByBrand.filter((program) => (program.brand ?? '').toUpperCase() === allowedBrand);
    return businessGroups.map((business, index) => ({
      id: business.id,
      label: business.label,
      courses: brandPrograms.slice(index * 2, index * 2 + 2).map((program) => resolveProgramLabel(program)),
    }));
  });

  return groups.filter((group) => group.courses.length > 0);
}

function createMockOpenNotificationRows(linkedMembers: MemberViewRow[], allowedBrands: MemberBrand[], brand: MemberBrand): MemberOpenNotificationRow[] {
  const openNotifications = MOCK_OPEN_NOTIFICATIONS.filter((notification) => allowedBrands.includes((notification.brand ?? '').toUpperCase() as MemberBrand));
  return buildOpenNotificationRowsFromSupabase([], openNotifications, allowedBrands, brand, linkedMembers);
}

function buildOpenNotificationRowsFromSupabase(
  users: MemberUserRecord[],
  openNotifications: MemberOpenNotificationRecord[],
  allowedBrands: MemberBrand[],
  brand: MemberBrand,
  linkedMembers: MemberViewRow[],
): MemberOpenNotificationRow[] {
  const linkedMemberByUserId = new Map(linkedMembers.map((member) => [member.id, member]));
  const linkedMemberByPhone = new Map(linkedMembers.map((member) => [makePhoneKey(member.phone), member]));
  const userById = new Map(users.map((user) => [user.id, user]));

  return openNotifications
    .filter((notification) => allowedBrands.includes((notification.brand ?? '').toUpperCase() as MemberBrand))
    .map((notification, index) => {
      const user = notification.user_id ? userById.get(notification.user_id) ?? null : null;
      const linkedMember =
        (notification.user_id ? linkedMemberByUserId.get(notification.user_id) : null) ??
        linkedMemberByPhone.get(makePhoneKey(notification.phone ?? '')) ??
        null;
      const age = linkedMember?.age ?? (user ? resolveAge(user) : null);
      const appliedAt = normalizeDateTimeValue(notification.created_at) || formatDateTimeFallback(index);

      return {
        id: notification.id,
        userId: notification.user_id ?? null,
        linkedMemberId: linkedMember?.id ?? notification.user_id ?? null,
        name: linkedMember?.name || user?.name || '이름 없음',
        age,
        ageLabel: age === null ? '-' : `${age}세`,
        phone: formatPhone(notification.phone ?? linkedMember?.phone ?? user?.phone),
        email: notification.email?.trim() || linkedMember?.email || user?.email || '-',
        categories: notification.categories?.trim() || '-',
        expectation: notification.expectation?.trim() || '-',
        agreePersonal: notification.agree_personal === true,
        appliedAt,
        appliedAtLabel: appliedAt,
        brand: (notification.brand as MemberBrand) ?? brand,
        tagValue: linkedMember?.tagValue ?? normalizeTagValue(user?.tag),
        memoCount: linkedMember?.memos.length ?? parseMemberMemos(user?.memos, brand).length ?? 0,
      };
    });
}

function buildCourseGroupsFromSupabase(
  programs: MemberProgramRecord[],
  businesses: Array<{ id: string; name: string | null; brand: string | null }>,
  allowedBrands: MemberBrand[],
  brand: MemberBrand,
): MemberCourseGroup[] {
  const allowedBusinessIds = new Set(businesses.filter((business) => allowedBrands.includes((business.brand ?? '').toUpperCase() as MemberBrand)).map((business) => business.id));
  const businessLabelById = new Map(
    businesses
      .filter((business) => allowedBusinessIds.has(business.id))
      .map((business) => [business.id, business.name?.trim() || '미지정 사업']),
  );

  const groupsByBusiness = new Map<string, string[]>();
  const unassignedPrograms: string[] = [];

  programs
    .filter((program) => allowedBrands.includes((program.brand ?? '').toUpperCase() as MemberBrand))
    .forEach((program) => {
      const courseLabel = resolveProgramLabel(program);
      if (!courseLabel) return;

      if (program.business_id && businessLabelById.has(program.business_id)) {
        const list = groupsByBusiness.get(program.business_id) ?? [];
        list.push(courseLabel);
        groupsByBusiness.set(program.business_id, list);
        return;
      }

      unassignedPrograms.push(courseLabel);
    });

  const groups = Array.from(groupsByBusiness.entries())
    .map(([businessId, courses]) => ({
      id: businessId,
      label: businessLabelById.get(businessId) ?? '미지정 사업',
      courses: uniqueList(courses),
    }))
    .filter((group) => group.courses.length > 0);

  if (unassignedPrograms.length) {
    groups.unshift({
      id: `${brand}-unassigned`,
      label: '미지정 사업',
      courses: uniqueList(unassignedPrograms),
    });
  }

  return groups;
}

function normalizeMetadata(metadata: Record<string, unknown> | null | undefined): Record<string, unknown> {
  return metadata ?? {};
}

function stringifyValue(value: unknown): string {
  if (typeof value === 'string') return value;
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);
  if (Array.isArray(value)) return value.map((item) => stringifyValue(item)).filter(Boolean).join(', ');
  return '';
}

function makeContactKey(name: string, phone: string): string {
  const trimmedName = name.trim();
  const normalizedPhone = phone.replace(/[^\d]/g, '');
  return trimmedName && normalizedPhone ? `${trimmedName}|${normalizedPhone}` : '';
}

function makeUserIdentityKey(brand: string, name: string, phone: string): string {
  const normalizedBrand = brand.trim().toUpperCase();
  const normalizedName = name.trim().toLowerCase();
  const normalizedPhone = phone.replace(/[^\d]/g, '');
  return normalizedBrand && normalizedName && normalizedPhone ? `${normalizedBrand}|${normalizedName}|${normalizedPhone}` : '';
}

function makeUserEmailKey(brand: string, email: string): string {
  const normalizedBrand = brand.trim().toUpperCase();
  const normalizedEmail = email.trim().toLowerCase();
  return normalizedBrand && normalizedEmail ? `${normalizedBrand}|${normalizedEmail}` : '';
}

function makePhoneKey(phone: string): string {
  const normalizedPhone = phone.replace(/[^\d]/g, '');
  return normalizedPhone || '';
}

function uniqueList(values: string[]): string[] {
  return Array.from(new Set(values.filter(Boolean)));
}

function formatPhone(phone?: string | null): string {
  if (!phone) return '미기재';

  const digits = phone.replace(/[^\d]/g, '');
  if (digits.length === 11) {
    return `${digits.slice(0, 3)}-${digits.slice(3, 7)}-${digits.slice(7)}`;
  }

  if (digits.length === 10) {
    return `${digits.slice(0, 3)}-${digits.slice(3, 6)}-${digits.slice(6)}`;
  }

  return phone.includes('-') ? phone : digits || phone;
}

function formatDateLabel(value?: string | null): string {
  if (!value) return '미기재';
  const normalized = normalizeDateValue(value);
  return normalized ? normalized.replace(/-/g, '.') : value;
}

function formatDateTimeFallback(index: number): string {
  const base = new Date(2026, 6, 1, 9, 0, 0);
  base.setDate(base.getDate() + index);
  return `${base.getFullYear()}.${String(base.getMonth() + 1).padStart(2, '0')}.${String(base.getDate()).padStart(2, '0')} ${String(base.getHours()).padStart(2, '0')}:${String(base.getMinutes()).padStart(2, '0')}`;
}

function normalizeDateTimeValue(value?: string | null): string {
  if (!value) return '';
  const parsed = new Date(value);
  if (Number.isNaN(parsed.getTime())) return '';
  const year = parsed.getFullYear();
  const month = String(parsed.getMonth() + 1).padStart(2, '0');
  const day = String(parsed.getDate()).padStart(2, '0');
  const hours = String(parsed.getHours()).padStart(2, '0');
  const minutes = String(parsed.getMinutes()).padStart(2, '0');
  return `${year}.${month}.${day} ${hours}:${minutes}`;
}

function normalizeSignupStatus(value?: string | null): '가입 완료' | '미가입' {
  const normalized = String(value ?? '').trim();
  if (normalized === '가입 완료' || normalized === '가입완료') return '가입 완료';
  if (normalized === '미가입') return '미가입';
  return normalized ? '가입 완료' : '미가입';
}

function normalizeEmploymentStatus(value?: string | null): string {
  const normalized = String(value ?? '').trim();
  if (!normalized) return '미확인';

  const lower = normalized.toLowerCase();
  if (lower.includes('재직') || lower.includes('근무') || lower.includes('취업중')) return '재직중';
  if (lower.includes('취업') || lower.includes('준비') || lower.includes('구직') || lower.includes('구직중')) return '취업 준비중';
  if (normalized === '미확인') return '미확인';
  return '미확인';
}

function categorizeMajor(value: string): string {
  const normalized = value.trim().toLowerCase();
  if (!normalized) return '그 외 전공';
  if (normalized.includes('경영') || normalized.includes('경제') || normalized.includes('회계') || normalized.includes('세무')) return '경영/경제';
  if (normalized.includes('디자인') || normalized.includes('시각') || normalized.includes('미술') || normalized.includes('예술')) return '디자인';
  if (normalized.includes('컴퓨터') || normalized.includes('소프트') || normalized.includes('정보') || normalized.includes('전산') || normalized.includes('데이터')) {
    return '컴퓨터공학';
  }
  if (normalized.includes('인문') || normalized.includes('사회') || normalized.includes('국어') || normalized.includes('영어') || normalized.includes('교육') || normalized.includes('언론')) {
    return '인문/사회';
  }
  if (normalized.includes('자연') || normalized.includes('과학') || normalized.includes('수학') || normalized.includes('물리') || normalized.includes('화학') || normalized.includes('생명')) {
    return '자연/과학';
  }
  if (normalized.includes('체육') || normalized.includes('예체능') || normalized.includes('음악') || normalized.includes('무용') || normalized.includes('연극') || normalized.includes('공연')) {
    return '예체능';
  }
  return '그 외 전공';
}

function categorizeJob(value: string): string {
  const normalized = value.trim().toLowerCase();
  if (!normalized) return '그 외 직무';
  if (normalized.includes('디자인') || normalized.includes('ui') || normalized.includes('ux')) return '디자이너';
  if (normalized.includes('프론트') || normalized.includes('frontend') || normalized.includes('웹개발')) return '프론트엔드 개발자';
  if (normalized.includes('백엔드') || normalized.includes('backend') || normalized.includes('서버') || normalized.includes('개발')) return '백엔드 개발자';
  if (normalized.includes('pm') || normalized.includes('po') || normalized.includes('product')) return 'PM/PO';
  if (normalized.includes('마케') || normalized.includes('브랜딩') || normalized.includes('광고') || normalized.includes('홍보') || normalized.includes('콘텐츠')) return '마케터';
  if (normalized.includes('hr') || normalized.includes('인사') || normalized.includes('채용') || normalized.includes('노무')) return 'HR/인사';
  return '그 외 직무';
}

function normalizeApplicationType(value?: string | null): 'pre' | 'formal' | null {
  const normalized = String(value ?? '').trim().toLowerCase();
  if (normalized === 'pre' || normalized === 'formal') return normalized;
  return null;
}

function normalizeFormalApplicantStage(value?: string | null): string {
  const normalized = String(value ?? '').trim();
  if (!normalized) return '대기';
  if (normalized === '최종합격') return '최종합격';
  if (normalized === '면접') return '면접';
  if (normalized === '레벨테스트') return '레벨테스트';
  if (normalized === '불합격') return '불합격';
  if (normalized === '중도 포기' || normalized === '중도포기') return '중도 포기';
  if (normalized === '보류') return '보류';
  return '대기';
}

function formatApplicationFormData(value: unknown, skipAnswerKeys: string[] = []): string {
  if (Array.isArray(value)) {
    const lines = value
      .map((item) => {
        if (!item || typeof item !== 'object') return '';
        const record = item as Record<string, unknown>;
        const answerKey = stringifyValue(record.answerKey);
        if (answerKey && skipAnswerKeys.includes(answerKey)) return '';
        const question = stringifyValue(record.question);
        const answer = stringifyValue(record.answer);
        return question && answer ? `${question}: ${answer}` : answer || question;
      })
      .filter(Boolean);

    return lines.join('\n');
  }

  if (value && typeof value === 'object') {
    return Object.entries(value as Record<string, unknown>)
      .map(([key, entry]) => `${key}: ${stringifyValue(entry)}`)
      .filter((line) => !line.endsWith(': '))
      .join('\n');
  }

  return stringifyValue(value);
}

function parseApplicationFormDataItems(value: unknown, skipAnswerKeys: string[] = []): MemberApplicationFormDataItem[] {
  if (!Array.isArray(value)) return [];

  return value
    .map((item) => {
      if (!item || typeof item !== 'object') return null;
      const record = item as Record<string, unknown>;
      const answerKey = stringifyValue(record.answerKey);
      if (answerKey && skipAnswerKeys.includes(answerKey)) return null;

      const question = stringifyValue(record.question).trim();
      const answer = stringifyValue(record.answer).trim();
      if (!question && !answer) return null;

      return {
        question,
        answer,
        answerKey,
      } satisfies MemberApplicationFormDataItem;
    })
    .filter(Boolean) as MemberApplicationFormDataItem[];
}

function formatApplicationEvaluations(value: unknown): string {
  if (Array.isArray(value)) {
    const lines = value
      .map((item) => {
        if (!item || typeof item !== 'object') return '';
        const record = item as Record<string, unknown>;
        const question = stringifyValue(record.question);
        const answer = stringifyValue(record.answer);
        return question && answer ? `${question}: ${answer}` : answer || question;
      })
      .filter(Boolean);

    return lines.join('\n');
  }

  if (value && typeof value === 'object') {
    return Object.entries(value as Record<string, unknown>)
      .map(([key, entry]) => `${key}: ${stringifyValue(entry)}`)
      .filter((line) => !line.endsWith(': '))
      .join('\n');
  }

  return stringifyValue(value);
}

function uniqueApplicationHistory(items: MemberApplicationHistoryRecord[]): MemberApplicationHistoryRecord[] {
  const seen = new Set<string>();
  return items.filter((item) => {
    if (seen.has(item.id)) return false;
    seen.add(item.id);
    return true;
  });
}

function buildSignupLabel(metadata: Record<string, unknown>): string {
  return metadata.signup_channel === 'kakao' ? '카카오톡 가입' : '홈페이지 가입';
}

function normalizeTagValue(tag: MemberUserRecord['tag']): string | null {
  if (Array.isArray(tag)) {
    return tag.includes('marked') ? 'marked' : null;
  }

  if (typeof tag === 'string') {
    return tag.trim() || null;
  }

  return null;
}

function parseMemberMemos(value: unknown, brand: MemberBrand): MemberMemoRecord[] {
  if (!Array.isArray(value)) return [];

  return value
    .map((item) => {
      if (!item || typeof item !== 'object') return null;

      const record = item as Record<string, unknown>;
      const content = typeof record.content === 'string' ? record.content.trim() : '';
      if (!content) return null;

      return {
        id: typeof record.id === 'string' && record.id.trim() ? record.id : `memo-${Date.now()}`,
        brand: typeof record.brand === 'string' ? record.brand : brand,
        content,
        authorId: typeof record.authorId === 'string' ? record.authorId : '',
        authorOrg: typeof record.authorOrg === 'string' ? record.authorOrg : '',
        createdAt: typeof record.createdAt === 'string' ? record.createdAt : '',
        authorName: typeof record.authorName === 'string' ? record.authorName : '',
      } satisfies MemberMemoRecord;
    })
    .filter(Boolean) as MemberMemoRecord[];
}

function resolveAge(user: MemberUserRecord): number | null {
  const rawBirth = extractMetadataBirth(user.metadata);
  if (!rawBirth) return null;

  const birthDate = new Date(rawBirth);
  if (Number.isNaN(birthDate.getTime())) return null;

  const today = new Date();
  let age = today.getFullYear() - birthDate.getFullYear();
  const monthDelta = today.getMonth() - birthDate.getMonth();
  if (monthDelta < 0 || (monthDelta === 0 && today.getDate() < birthDate.getDate())) {
    age -= 1;
  }
  return age >= 0 ? age : null;
}

function extractMetadataBirth(metadata?: Record<string, unknown> | null): string | null {
  if (!metadata) return null;
  const value = metadata.birth ?? metadata.birth_date ?? metadata.birthdate ?? metadata.birthDate;
  return typeof value === 'string' ? value : null;
}

function formatAgeLabel(age: number | null): string {
  return age === null ? '-' : `${age}세`;
}

function resolveProgramLabel(program: MemberProgramRecord): string {
  return program.name ?? program.title ?? program.program_name ?? program.course_name ?? '';
}

function normalizeDateValue(value?: string | null): string {
  if (!value) return '';

  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (match) {
    return `${match[1]}-${match[2]}-${match[3]}`;
  }

  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return '';

  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function isUserRole(role?: MemberUserRecord['role']): boolean {
  return String(role ?? '').toUpperCase() === 'USER';
}

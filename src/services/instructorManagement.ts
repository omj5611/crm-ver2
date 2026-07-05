import { getSupabaseClient, isSupabaseConfigured } from '../lib/supabase';
import type { InstructorRow } from '../components/InstructorManagementPage';

type InstructorProgramLinkRecord = {
  id: string;
  instructor_id: string;
  program_id: string;
  role: string;
  created_at: string;
};

type InstructorCompanyRecord = {
  id: string;
  name: string | null;
};

type InstructorUserRecord = {
  id: string;
  name: string | null;
  phone: string | null;
  email: string | null;
  company_id: string | null;
  status?: string | null;
  brand: string | null;
};

type InstructorProgramRecord = {
  id: string;
  title: string | null;
  name?: string | null;
  program_name?: string | null;
  course_name?: string | null;
};

type InstructorServiceMemoRecord = {
  id: string;
  content?: string | null;
  memo?: string | null;
  createdAt?: string | null;
  created_at?: string | null;
  authorName?: string | null;
  author?: string | null;
  date?: string | null;
};

type InstructorMemoSnapshot = {
  text: string;
  date: string;
  author: string;
};

type InstructorMemoEntry = {
  id: string;
  memo: string;
  content: string;
  author: string;
  authorName: string;
  authorId: string | null;
  authorOrg: string | null;
  createdAt: string;
  date: string;
};

type InstructorMemoAuthor = {
  id: string | null;
  name: string | null;
  organization: string | null;
};

export type InstructorRosterRole = '강사' | '멘토';

export type InstructorManagementLoadResult = {
  instructors: InstructorRow[];
  mentors: InstructorRow[];
  companyOptions: { id: string; label: string }[];
  warning?: string;
};

export type InstructorRegistrationRow = Pick<
  InstructorRow,
  | 'name'
  | 'birthDate'
  | 'phone'
  | 'email'
  | 'organization'
  | 'nscEnrolled'
  | 'lectureRegions'
  | 'lectureFields'
  | 'lectureTargets'
  | 'resumeUrl'
  | 'resumeFiles'
  | 'ncsField'
  | 'finalEducation'
  | 'educations'
  | 'careers'
  | 'certificateFiles'
  | 'participationItems'
  | 'hasNoOrganization'
>;

const normalizeText = (value: string | null | undefined) => value?.trim().toLowerCase() ?? '';
const normalizePhone = (value: string | null | undefined) => (value ?? '').replace(/[^\d]/g, '');

const createMemoCount = (value: unknown) => (Array.isArray(value) ? value.length : 0);

const getProgramLabel = (record: InstructorProgramRecord) => record.title?.trim() || '미지정 교육과정';

const parseMemoSnapshot = (value: unknown): InstructorMemoSnapshot => {
  if (!Array.isArray(value) || !value.length) {
    return { text: '', date: '', author: '' };
  }
  const record = value[value.length - 1] as InstructorServiceMemoRecord | undefined;
  if (!record || typeof record !== 'object') {
    return { text: '', date: '', author: '' };
  }

  const text = (record.memo ?? record.content ?? '').toString().trim();
  const createdAt = (record.createdAt ?? record.created_at ?? '').toString().trim();
  const date = (record.date ?? createdAt ?? '').toString().trim();
  const author = (record.authorName ?? record.author ?? '').toString().trim();

  return {
    text,
    date,
    author,
  };
};

const mapInstructorRecord = (
  record: Record<string, unknown>,
  companyName: string,
  matchedUserId: string | null,
  isInstructor: boolean,
  isMentor: boolean,
  participationDetails: { id: string; programId: string; programName: string; role: string }[],
  memoCount: number,
  memoSnapshot: InstructorMemoSnapshot,
): InstructorRow => {
  const resumeFiles = Array.isArray(record.resume_file) ? (record.resume_file as InstructorRow['resumeFiles']) : [];
  const certificateFiles = Array.isArray(record.attachments) ? (record.attachments as InstructorRow['certificateFiles']) : [];
  const educators = Array.isArray(record.educations) ? (record.educations as InstructorRow['educations']) : [];
  const careers = Array.isArray(record.careers) ? (record.careers as InstructorRow['careers']) : [];
  const regions = Array.isArray(record.regions) ? (record.regions as string[]).filter(Boolean) : [];
  const fields = Array.isArray(record.fields) ? (record.fields as string[]).filter(Boolean) : [];
  const targets = Array.isArray(record.lecture_targets) ? (record.lecture_targets as string[]).filter(Boolean) : [];
  const tagValue = typeof record.tag === 'string' ? record.tag : null;
  const status = matchedUserId ? '가입완료' : '미가입';

  return {
    id: String(record.id),
    name: typeof record.name === 'string' ? record.name : '',
    birthDate: typeof record.birth === 'string' ? record.birth : '',
    phone: typeof record.phone === 'string' ? record.phone : '',
    email: typeof record.email === 'string' ? record.email : '',
    organization: companyName || '소속 없음',
    companyName: companyName || '소속 없음',
    companyId: typeof record.company_id === 'string' ? record.company_id : null,
    userId: matchedUserId,
    status,
    nscEnrolled: Boolean(record.ncs),
    lectureRegions: regions,
    lectureFields: fields,
    lectureTargets: targets,
    resumeUrl: typeof record.resume_url === 'string' ? record.resume_url : '',
    resumeFiles,
    ncsField: typeof record.ncs_field === 'string' ? record.ncs_field : undefined,
    finalEducation: typeof record.education_level === 'string' ? record.education_level : undefined,
    educations: educators,
    careers,
    certificateFiles,
    participationItems: participationDetails.map((item) => item.programName),
    participationDetails,
    hasNoOrganization: !companyName,
    memoCount,
    memoText: memoSnapshot.text,
    memoDate: memoSnapshot.date,
    memoAuthor: memoSnapshot.author,
    tagValue,
    isInstructor,
    isMentor,
  };
};

export async function loadInstructorManagementData(brand: string): Promise<InstructorManagementLoadResult> {
  if (!isSupabaseConfigured) {
    return {
      instructors: [],
      mentors: [],
      companyOptions: [],
    };
  }

  const client = getSupabaseClient();
  const [instructorsResult, usersResult, companiesResult, programsResult] = await Promise.all([
    client
      .from('instructors')
      .select('*')
      .eq('brand', brand)
      .order('created_at', { ascending: false }),
    client
      .from('users')
      .select('id,name,phone,email,company_id,status,brand')
      .eq('brand', brand),
    client.from('companies').select('id,name').eq('brand', brand).order('name', { ascending: true }),
    client
      .from('programs')
      .select('id,title,brand,business_id,is_archived')
      .eq('brand', brand)
      .order('created_at', { ascending: false }),
  ]);

  const warning = [instructorsResult.error, usersResult.error, companiesResult.error, programsResult.error]
    .filter(Boolean)
    .map((error) => error?.message ?? '알 수 없는 오류');

  if (warning.length) {
    return {
      instructors: [],
      mentors: [],
      companyOptions: [],
      warning: warning.join(' / '),
    };
  }

  const instructorRecords = (instructorsResult.data ?? []) as Array<Record<string, unknown>>;
  const userRecords = (usersResult.data ?? []) as InstructorUserRecord[];
  const companyRecords = (companiesResult.data ?? []) as InstructorCompanyRecord[];
  const programRecords = (programsResult.data ?? []) as InstructorProgramRecord[];

  const companyNameById = new Map(companyRecords.map((record) => [record.id, record.name?.trim() || '']));
  const programLabelById = new Map(programRecords.map((record) => [record.id, getProgramLabel(record)]));
  const userByNamePhone = new Map(
    userRecords
      .filter((record) => record.name && record.phone)
      .map((record) => [`${normalizeText(record.name)}|${normalizePhone(record.phone)}`, record]),
  );

  if (!instructorRecords.length) {
    return {
      instructors: [],
      mentors: [],
      companyOptions: companyRecords.map((record) => ({ id: record.id, label: record.name?.trim() || '미지정 회사' })),
    };
  }

  const programLinksResult = await client
    .from('instructor_programs')
    .select('id,instructor_id,program_id,role,created_at')
    .in(
      'instructor_id',
      instructorRecords.map((record) => String(record.id)),
    );

  if (programLinksResult.error) {
    return {
      instructors: [],
      mentors: [],
      companyOptions: [],
      warning: programLinksResult.error.message,
    };
  }

  const programLinks = (programLinksResult.data ?? []) as InstructorProgramLinkRecord[];
  const linksByInstructorId = new Map<string, InstructorProgramLinkRecord[]>();
  programLinks.forEach((link) => {
    const next = linksByInstructorId.get(link.instructor_id) ?? [];
    next.push(link);
    linksByInstructorId.set(link.instructor_id, next);
  });

  const mappedRows = instructorRecords.map((record) => {
    const name = typeof record.name === 'string' ? record.name : '';
    const phone = typeof record.phone === 'string' ? record.phone : '';
    const matchedUser = userByNamePhone.get(`${normalizeText(name)}|${normalizePhone(phone)}`) ?? null;
    const companyId = typeof record.company_id === 'string' ? record.company_id : null;
    const companyName = companyId ? companyNameById.get(companyId) ?? '' : '';
    const links = linksByInstructorId.get(String(record.id)) ?? [];
    const participationDetails = links
      .map((link) => ({
        id: link.id,
        programId: link.program_id,
        programName: programLabelById.get(link.program_id) ?? '미지정 교육과정',
        role: link.role || '강사',
      }))
      .filter((item) => item.programName && item.programName !== '미지정 교육과정' ? true : true);

    return mapInstructorRecord(
      record,
      companyName,
      matchedUser?.id ?? (typeof record.user_id === 'string' ? record.user_id : null),
      Boolean(record.is_instructor),
      Boolean(record.is_mentor),
      participationDetails,
      createMemoCount(record.memos),
      parseMemoSnapshot(record.memos),
    );
  });

  const instructors = mappedRows.filter((row) => row.isInstructor !== false && row.isInstructor);
  const mentors = mappedRows.filter((row) => row.isMentor !== false && row.isMentor);

  return {
    instructors,
    mentors,
    companyOptions: companyRecords.map((record) => ({ id: record.id, label: record.name?.trim() || '미지정 회사' })),
  };
}

export async function saveInstructorRegistrations(
  brand: string,
  rosterRole: InstructorRosterRole,
  rows: InstructorRegistrationRow[],
): Promise<void> {
  if (!isSupabaseConfigured) {
    throw new Error('Supabase 환경변수가 설정되지 않았습니다.');
  }

  const client = getSupabaseClient();
  const [usersResult, companiesResult, programsResult, existingInstructorsResult] = await Promise.all([
    client.from('users').select('id,name,phone,brand,status,company_id').eq('brand', brand),
    client.from('companies').select('id,name').eq('brand', brand),
    client
      .from('programs')
      .select('id,title,brand,business_id,is_archived')
      .eq('brand', brand),
    client
      .from('instructors')
      .select('*')
      .eq('brand', brand),
  ]);

  const errorMessage = [usersResult.error, companiesResult.error, programsResult.error, existingInstructorsResult.error]
    .filter(Boolean)
    .map((error) => error?.message ?? '알 수 없는 오류')
    .join(' / ');

  if (errorMessage) {
    throw new Error(errorMessage);
  }

  const userRecords = (usersResult.data ?? []) as InstructorUserRecord[];
  const companyRecords = (companiesResult.data ?? []) as InstructorCompanyRecord[];
  const programRecords = (programsResult.data ?? []) as InstructorProgramRecord[];
  const existingInstructors = (existingInstructorsResult.data ?? []) as Array<{
    id: string;
    name: string | null;
    phone: string | null;
    email?: string | null;
    birth?: string | null;
    is_instructor?: boolean | null;
    is_mentor?: boolean | null;
    user_id?: string | null;
    status?: string | null;
    company_id?: string | null;
    regions?: string[] | null;
    fields?: string[] | null;
    resume_url?: string | null;
    resume_file?: unknown;
    education_level?: string | null;
    educations?: unknown;
    careers?: unknown;
    attachments?: unknown;
    ncs?: boolean | null;
    ncs_field?: string | null;
    lecture_targets?: string[] | null;
    tag?: string | null;
    memos?: unknown;
  }>;

  const companyIdByName = new Map(companyRecords.map((record) => [normalizeText(record.name), record.id]));
  const programIdByLabel = new Map(programRecords.map((record) => [normalizeText(getProgramLabel(record)), record.id]));
  const userByNamePhone = new Map(
    userRecords
      .filter((record) => record.name && record.phone)
      .map((record) => [`${normalizeText(record.name)}|${normalizePhone(record.phone)}`, record]),
  );
  const pendingProgramLinks: Array<{ instructorId: string; programId: string; role: string }> = [];
  const existingProgramLinkKeys = new Set<string>();
  if (existingInstructors.length) {
    const existingProgramLinksResult = await client
      .from('instructor_programs')
      .select('instructor_id,program_id')
      .in(
        'instructor_id',
        existingInstructors.map((record) => record.id),
      );

    if (existingProgramLinksResult.error) {
      throw new Error(existingProgramLinksResult.error.message || '강사 참여 이력 조회에 실패했습니다.');
    }

    (existingProgramLinksResult.data ?? []).forEach((link) => {
      existingProgramLinkKeys.add(`${link.instructor_id}|${link.program_id}`);
    });
  }

  const inputPhoneSet = new Set<string>();
  const inputNamePhoneSet = new Set<string>();
  for (const row of rows) {
    const phone = normalizePhone(row.phone);
    const namePhoneKey = `${normalizeText(row.name)}|${phone}`;
    if (!phone) {
      throw new Error('연락처가 비어 있는 강사 데이터가 있습니다.');
    }
    if (inputPhoneSet.has(phone) || inputNamePhoneSet.has(namePhoneKey)) {
      throw new Error(`엑셀/입력 목록 안에서 연락처가 중복됩니다. (${row.phone})`);
    }
    inputPhoneSet.add(phone);
    inputNamePhoneSet.add(namePhoneKey);
  }

  for (const row of rows) {
    const normalizedName = normalizeText(row.name);
    const normalizedPhoneValue = normalizePhone(row.phone);
    const rowKey = `${normalizedName}|${normalizedPhoneValue}`;
    const matchedUser = userByNamePhone.get(`${normalizedName}|${normalizedPhoneValue}`) ?? null;
    const existingInstructor = existingInstructors.find(
      (record) => `${normalizeText(record.name)}|${normalizePhone(record.phone)}` === rowKey,
    ) ?? null;
    const companyKey = row.hasNoOrganization ? '' : normalizeText(row.organization);
    const companyId = companyKey ? companyIdByName.get(companyKey) ?? null : null;
    const isInstructor = rosterRole === '강사';
    const isMentor = rosterRole === '멘토';

    let instructorId = existingInstructor?.id ?? null;
    if (existingInstructor) {
      const existingRecord = existingInstructor as typeof existingInstructor & {
        email?: string | null;
        birth?: string | null;
        regions?: string[] | null;
        fields?: string[] | null;
        resume_url?: string | null;
        resume_file?: unknown;
        education_level?: string | null;
        educations?: unknown;
        careers?: unknown;
        attachments?: unknown;
        ncs?: boolean | null;
        ncs_field?: string | null;
        lecture_targets?: string[] | null;
        tag?: string | null;
        memos?: unknown;
      };
      const nextCompanyId = row.hasNoOrganization ? existingRecord.company_id ?? null : companyId ?? existingRecord.company_id ?? null;
      const nextRegions = row.lectureRegions.length ? row.lectureRegions : Array.isArray(existingRecord.regions) ? existingRecord.regions.filter(Boolean) : [];
      const nextFields = row.lectureFields.length ? row.lectureFields : Array.isArray(existingRecord.fields) ? existingRecord.fields.filter(Boolean) : [];
      const nextTargets = row.lectureTargets?.length ? row.lectureTargets : Array.isArray(existingRecord.lecture_targets) ? existingRecord.lecture_targets.filter(Boolean) : [];
      const nextResumeFiles = row.resumeFiles.length ? row.resumeFiles : Array.isArray(existingRecord.resume_file) ? existingRecord.resume_file : [];
      const nextEducations = row.educations?.length ? row.educations : Array.isArray(existingRecord.educations) ? existingRecord.educations : [];
      const nextCareers = row.careers?.length ? row.careers : Array.isArray(existingRecord.careers) ? existingRecord.careers : [];
      const nextAttachments = row.certificateFiles?.length ? row.certificateFiles : Array.isArray(existingRecord.attachments) ? existingRecord.attachments : [];

      const { error: updateError } = await client
        .from('instructors')
        .update({
          phone: row.phone.trim() || existingRecord.phone || '',
          user_id: matchedUser?.id ?? existingRecord.user_id ?? null,
          name: row.name.trim() || existingRecord.name || '',
          status: matchedUser ? '가입완료' : existingInstructor.status ?? '미가입',
          email: row.email.trim() || existingRecord.email || null,
          birth: row.birthDate.trim() || existingRecord.birth || null,
          brand,
          regions: nextRegions,
          fields: nextFields,
          lecture_targets: nextTargets,
          resume_url: row.resumeUrl.trim() || existingRecord.resume_url || null,
          resume_file: nextResumeFiles,
          education_level: row.finalEducation || existingRecord.education_level || null,
          educations: nextEducations,
          careers: nextCareers,
          attachments: nextAttachments,
          company_id: nextCompanyId,
          ncs: row.nscEnrolled ?? Boolean(existingRecord.ncs),
          ncs_field: row.ncsField?.trim() || existingRecord.ncs_field || null,
          is_instructor: Boolean(existingInstructor.is_instructor) || isInstructor,
          is_mentor: Boolean(existingInstructor.is_mentor) || isMentor,
        })
        .eq('id', existingInstructor.id)
        .eq('brand', brand);

      if (updateError) {
        throw new Error(updateError.message || '강사 정보 갱신에 실패했습니다.');
      }
    } else {
      const { data: insertedInstructor, error: insertError } = await client
        .from('instructors')
        .insert({
          phone: row.phone.trim(),
          user_id: matchedUser?.id ?? null,
          name: row.name.trim(),
          status: matchedUser ? '가입완료' : '미가입',
          email: row.email.trim() || null,
          birth: row.birthDate.trim() || null,
          brand,
          regions: row.lectureRegions,
          fields: row.lectureFields,
          lecture_targets: row.lectureTargets ?? [],
          resume_url: row.resumeUrl.trim() || null,
          resume_file: row.resumeFiles ?? [],
          education_level: row.finalEducation ?? null,
          educations: row.educations ?? [],
          careers: row.careers ?? [],
          attachments: row.certificateFiles ?? [],
          memos: [],
          company_id: companyId,
          tag: null,
          ncs: Boolean(row.nscEnrolled),
          ncs_field: row.ncsField?.trim() || null,
          is_instructor: isInstructor,
          is_mentor: isMentor,
        })
        .select('id')
        .single();

      if (insertError || !insertedInstructor) {
        throw new Error(insertError?.message || '강사 등록에 실패했습니다.');
      }

      instructorId = insertedInstructor.id;
    }

    if (!instructorId) {
      throw new Error('강사 식별자 확인에 실패했습니다.');
    }

    const uniqueProgramLabels = Array.from(new Set(row.participationItems ?? [])).filter(Boolean);

    uniqueProgramLabels.forEach((label) => {
      const programId = programIdByLabel.get(normalizeText(label));
      if (programId && !existingProgramLinkKeys.has(`${instructorId}|${programId}`)) {
        pendingProgramLinks.push({
          instructorId,
          programId,
          role: rosterRole,
        });
      }
    });
  }

  if (pendingProgramLinks.length) {
    const { error } = await client.from('instructor_programs').insert(pendingProgramLinks);
    if (error) {
      throw new Error(error.message || '강사 참여 이력 저장에 실패했습니다.');
    }
  }
}

export async function updateInstructorRecord(
  brand: string,
  instructorId: string,
  row: InstructorRow,
): Promise<void> {
  if (!isSupabaseConfigured) {
    throw new Error('Supabase 환경변수가 설정되지 않았습니다.');
  }

  const client = getSupabaseClient();
  const [programsResult, existingInstructorResult] = await Promise.all([
    client.from('programs').select('id,title,brand,business_id,is_archived').eq('brand', brand),
    client.from('instructors').select('id,brand').eq('id', instructorId).eq('brand', brand).single(),
  ]);

  const errorMessage = [programsResult.error, existingInstructorResult.error]
    .filter(Boolean)
    .map((error) => error?.message ?? '알 수 없는 오류')
    .join(' / ');

  if (errorMessage) {
    throw new Error(errorMessage);
  }

  const [companyRecordsResult] = await Promise.all([client.from('companies').select('id,name').eq('brand', brand)]);
  if (companyRecordsResult.error) {
    throw new Error(companyRecordsResult.error.message || '회사 목록 조회에 실패했습니다.');
  }

  const programRecords = (programsResult.data ?? []) as InstructorProgramRecord[];
  const companyRecords = (companyRecordsResult.data ?? []) as InstructorCompanyRecord[];
  const programIdByLabel = new Map(programRecords.map((record) => [normalizeText(getProgramLabel(record)), record.id]));
  const companyIdByName = new Map(companyRecords.map((record) => [normalizeText(record.name), record.id]));
  const companyId = row.companyId ?? (row.companyName ? companyIdByName.get(normalizeText(row.companyName)) ?? null : null);

  const { error: updateError } = await client
    .from('instructors')
    .update({
      phone: row.phone.trim(),
      name: row.name.trim(),
      email: row.email.trim() || null,
      birth: row.birthDate.trim() || null,
      brand,
      regions: row.lectureRegions ?? [],
      fields: row.lectureFields ?? [],
      lecture_targets: row.lectureTargets ?? [],
      resume_url: row.resumeUrl.trim() || null,
      resume_file: row.resumeFiles ?? [],
      education_level: row.finalEducation ?? null,
      educations: row.educations ?? [],
      careers: row.careers ?? [],
      attachments: row.certificateFiles ?? [],
      company_id: row.hasNoOrganization ? null : companyId,
      ncs: Boolean(row.nscEnrolled),
      ncs_field: row.ncsField?.trim() || null,
      is_instructor: row.isInstructor !== false,
      is_mentor: Boolean(row.isMentor),
    })
    .eq('id', instructorId)
    .eq('brand', brand);

  if (updateError) {
    throw new Error(updateError.message || '강사 정보 수정에 실패했습니다.');
  }

  const existingLinksResult = await client.from('instructor_programs').select('id').eq('instructor_id', instructorId);
  if (existingLinksResult.error) {
    throw new Error(existingLinksResult.error.message || '강사 참여 이력 조회에 실패했습니다.');
  }

  const nextLabels = Array.from(new Set(row.participationItems ?? [])).filter(Boolean);
  const nextProgramLinks = nextLabels
    .map((label) => {
      const programId = programIdByLabel.get(normalizeText(label));
      return programId ? { instructor_id: instructorId, program_id: programId, role: row.isMentor ? '멘토' : '강사' } : null;
    })
    .filter((item): item is { instructor_id: string; program_id: string; role: string } => Boolean(item));

  if (existingLinksResult.data?.length) {
    const { error: deleteError } = await client.from('instructor_programs').delete().eq('instructor_id', instructorId);
    if (deleteError) {
      throw new Error(deleteError.message || '강사 참여 이력 삭제에 실패했습니다.');
    }
  }

  if (nextProgramLinks.length) {
    const { error: insertError } = await client.from('instructor_programs').insert(nextProgramLinks);
    if (insertError) {
      throw new Error(insertError.message || '강사 참여 이력 저장에 실패했습니다.');
    }
  }
}

export async function deleteInstructorRecord(
  brand: string,
  instructorId: string,
  rosterRole: InstructorRosterRole,
): Promise<void> {
  if (!isSupabaseConfigured) {
    throw new Error('Supabase 환경변수가 설정되지 않았습니다.');
  }

  const client = getSupabaseClient();
  const { data: existingInstructor, error: fetchError } = await client
    .from('instructors')
    .select('id,is_instructor,is_mentor')
    .eq('id', instructorId)
    .eq('brand', brand)
    .single();

  if (fetchError || !existingInstructor) {
    throw new Error(fetchError?.message || '강사 정보를 찾을 수 없습니다.');
  }

  const nextIsInstructor = rosterRole === '강사' ? false : Boolean(existingInstructor.is_instructor);
  const nextIsMentor = rosterRole === '멘토' ? false : Boolean(existingInstructor.is_mentor);

  if (!nextIsInstructor && !nextIsMentor) {
    const { error } = await client.from('instructors').delete().eq('id', instructorId).eq('brand', brand);
    if (error) {
      throw new Error(error.message || '강사 삭제에 실패했습니다.');
    }
    return;
  }

  const { error } = await client
    .from('instructors')
    .update({
      is_instructor: nextIsInstructor,
      is_mentor: nextIsMentor,
    })
    .eq('id', instructorId)
    .eq('brand', brand);

  if (error) {
    throw new Error(error.message || '강사 삭제에 실패했습니다.');
  }
}

const serializeInstructorMemoEntry = (memoText: string, author: InstructorMemoAuthor): InstructorMemoEntry => {
  const createdAt = new Date().toISOString();
  const date = `${String(new Date(createdAt).getFullYear()).slice(2)}.${String(new Date(createdAt).getMonth() + 1).padStart(2, '0')}.${String(new Date(createdAt).getDate()).padStart(2, '0')}`;

  return {
    id: `instructor-memo-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    memo: memoText,
    content: memoText,
    author: author.name?.trim() || '알 수 없음',
    authorName: author.name?.trim() || '알 수 없음',
    authorId: author.id,
    authorOrg: author.organization?.trim() || null,
    createdAt,
    date,
  };
};

export async function persistInstructorTagMemo(
  brand: string,
  instructorId: string,
  memoText: string,
  author: InstructorMemoAuthor,
): Promise<void> {
  if (!isSupabaseConfigured) {
    throw new Error('Supabase 환경변수가 설정되지 않았습니다.');
  }

  const client = getSupabaseClient();
  const trimmedMemo = memoText.trim();
  const payload = {
    tag: trimmedMemo ? 'marked' : null,
    memos: trimmedMemo ? [serializeInstructorMemoEntry(trimmedMemo, author)] : [],
  };

  const { error } = await client.from('instructors').update(payload).eq('id', instructorId).eq('brand', brand);
  if (error) {
    throw new Error(error.message || '강사 태그/메모 저장에 실패했습니다.');
  }
}

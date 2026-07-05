import { getSupabaseClient, isSupabaseConfigured } from '../lib/supabase';
import { isLockedUserRoleId } from '../lib/userRoleGuards';

export type AdminUserRecord = {
  id: string;
  name: string | null;
  phone: string | null;
  email: string | null;
  role: string | null;
  brand: string | null;
  organization: string | null;
};

export type AdminManagementLoadResult = {
  admins: AdminUserRecord[];
  organizationOptions: string[];
  warning?: string;
};

type OrganizationSource = {
  organization: string | null;
};

const ADMIN_ORGANIZATION_STORAGE_PREFIX = 'crm-admin-organization-options-v1';

const MOCK_ADMIN_USERS: AdminUserRecord[] = [
  {
    id: 'mock-admin-1',
    name: '오민진',
    phone: '010-1111-2222',
    email: 'minjin@sniperfactory.com',
    role: 'MASTER',
    brand: 'SNIPERFACTORY',
    organization: '운영총괄팀',
  },
  {
    id: 'mock-admin-2',
    name: '김하늘',
    phone: '010-2222-3333',
    email: 'haneul@sniperfactory.com',
    role: 'ADMIN',
    brand: 'SNIPERFACTORY',
    organization: '사업1팀',
  },
  {
    id: 'mock-admin-3',
    name: '박서연',
    phone: '010-3333-4444',
    email: 'seoyeon@insideout.com',
    role: 'MASTER',
    brand: 'INSIDEOUT',
    organization: '인사운영팀',
  },
  {
    id: 'mock-admin-4',
    name: '최민수',
    phone: '010-4444-5555',
    email: 'minsu@insideout.com',
    role: 'ADMIN',
    brand: 'INSIDEOUT',
    organization: '교육운영팀',
  },
];

export async function loadAdminManagementData(brand: string): Promise<AdminManagementLoadResult> {
  const normalizedBrand = String(brand ?? '').toUpperCase();

  if (!isSupabaseConfigured) {
    const admins = MOCK_ADMIN_USERS.filter((user) => user.brand === normalizedBrand && isAdminRole(user.role));
    return {
      admins,
      organizationOptions: loadStoredOrganizationOptions(normalizedBrand, admins),
    };
  }

  const client = getSupabaseClient();
  const { data, error } = await client
    .from('users')
    .select('id, name, phone, email, role, brand, organization')
    .eq('brand', normalizedBrand)
    .in('role', ['MASTER', 'ADMIN'])
    .order('name', { ascending: true });

  const admins = (data ?? []) as AdminUserRecord[];
  return {
    admins,
    organizationOptions: loadStoredOrganizationOptions(normalizedBrand, admins),
    warning: error?.message ?? undefined,
  };
}

export async function updateAdminUserRole(userId: string, role: 'MASTER' | 'ADMIN'): Promise<void> {
  if (!isSupabaseConfigured) return;
  if (isLockedUserRoleId(userId)) {
    throw new Error('해당 계정의 권한은 변경할 수 없습니다.');
  }

  const client = getSupabaseClient();
  const { error } = await client.from('users').update({ role }).eq('id', userId);
  if (error) throw error;
}

export async function updateAdminUserOrganization(userId: string, organization: string | null): Promise<void> {
  if (!isSupabaseConfigured) return;

  const client = getSupabaseClient();
  const { error } = await client.from('users').update({ organization }).eq('id', userId);
  if (error) throw error;
}

export type AdminUserUpdateInput = {
  name: string;
  phone: string;
  role: 'MASTER' | 'ADMIN';
  organization: string | null;
};

export async function updateAdminUserProfile(userId: string, input: AdminUserUpdateInput): Promise<void> {
  if (!isSupabaseConfigured) return;

  const client = getSupabaseClient();
  const nextPayload = {
    name: input.name,
    phone: input.phone || null,
    organization: input.organization,
    ...(isLockedUserRoleId(userId) ? {} : { role: input.role }),
  };

  const { error } = await client.from('users').update(nextPayload).eq('id', userId);

  if (error) throw error;
}

export async function deleteAdminUser(userId: string): Promise<void> {
  if (!isSupabaseConfigured) return;

  const client = getSupabaseClient();
  const { data: targetUser, error: fetchError } = await client.from('users').select('role').eq('id', userId).maybeSingle();
  if (fetchError) throw fetchError;
  if (isLockedUserRoleId(userId) || ['MASTER', 'ADMIN'].includes(String(targetUser?.role ?? '').toUpperCase())) {
    throw new Error('MASTER 및 ADMIN 계정은 삭제할 수 없습니다.');
  }

  const { error } = await client.from('users').delete().eq('id', userId);
  if (error) throw error;
}

export function loadStoredOrganizationOptions(brand: string, fallbackAdmins: OrganizationSource[] = []): string[] {
  const fallbackOptions = Array.from(
    new Set(fallbackAdmins.map((admin) => admin.organization?.trim()).filter((value): value is string => Boolean(value))),
  );

  if (typeof window === 'undefined') {
    return fallbackOptions;
  }

  const storageKey = getOrganizationStorageKey(brand);
  const raw = window.localStorage.getItem(storageKey);
  if (!raw) {
    if (fallbackOptions.length) {
      window.localStorage.setItem(storageKey, JSON.stringify(fallbackOptions));
    }
    return fallbackOptions;
  }

  try {
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) {
      return fallbackOptions;
    }

    const values = parsed.map((value) => String(value ?? '').trim()).filter(Boolean);
    return Array.from(new Set(values));
  } catch {
    return fallbackOptions;
  }
}

export function saveStoredOrganizationOptions(brand: string, options: string[]) {
  if (typeof window === 'undefined') return;

  const storageKey = getOrganizationStorageKey(brand);
  const normalized = Array.from(new Set(options.map((value) => value.trim()).filter(Boolean)));
  window.localStorage.setItem(storageKey, JSON.stringify(normalized));
}

function getOrganizationStorageKey(brand: string) {
  return `${ADMIN_ORGANIZATION_STORAGE_PREFIX}:${String(brand ?? '').toUpperCase()}`;
}

function isAdminRole(role: string | null | undefined) {
  return ['MASTER', 'ADMIN'].includes(String(role ?? '').toUpperCase());
}

export const LOCKED_USER_ROLE_IDS = new Set([
  'd503b166-a994-426b-9258-910ff650d671',
  'da7adfc5-107a-433a-a0c3-64aa195ff703',
  '8f7dc507-22a4-4bbf-938a-9799d434bdce',
]);

export function isLockedUserRoleId(userId: string | null | undefined): boolean {
  const normalizedUserId = String(userId ?? '').trim();
  return Boolean(normalizedUserId) && LOCKED_USER_ROLE_IDS.has(normalizedUserId);
}

export function shouldAllowRoleMutation(userId: string | null | undefined, currentRole: string | null | undefined): boolean {
  if (isLockedUserRoleId(userId)) return false;
  const normalizedRole = String(currentRole ?? '').toUpperCase();
  return !['MASTER', 'ADMIN'].includes(normalizedRole);
}

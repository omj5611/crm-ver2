import { createPortal } from 'react-dom';
import { useEffect, useMemo, useState } from 'react';

import { DropdownSelect } from './DropdownSelect';
import { PaginationControls } from './PaginationControls';
import { TagDialog } from './TagDialog';
import { useInfiniteScroll } from '../hooks/useInfiniteScroll';
import {
  deleteAdminUser,
  loadAdminManagementData,
  saveStoredOrganizationOptions,
  updateAdminUserProfile,
  type AdminUserRecord,
} from '../services/adminManagement';
import type { AuthUserProfile } from '../services/auth';

type AdminManagementPageProps = {
  currentUser: AuthUserProfile | null;
  workspace: '스팩' | '인사';
  onNotify?: (message: string) => void;
};

type AdminManagementTab = 'admins' | 'permissions';
type AdminTableView = 'all' | 'organization' | 'role';

type AdminDraftRecord = {
  name: string;
  phone: string;
  role: 'MASTER' | 'ADMIN';
  organization: string;
};

type AdminDraftMap = Record<string, AdminDraftRecord>;
type AdminTableRow =
  | {
      type: 'group';
      key: string;
      label: string;
      count: number;
    }
  | {
      type: 'admin';
      admin: AdminUserRecord;
    };

const normalizePhoneNumber = (value: string) => value.replace(/[^\d]/g, '').slice(0, 11);

const formatPhoneNumber = (value: string) => {
  const digits = normalizePhoneNumber(value);
  if (digits.length <= 3) return digits;
  if (digits.length <= 7) return `${digits.slice(0, 3)}-${digits.slice(3)}`;
  return `${digits.slice(0, 3)}-${digits.slice(3, 7)}-${digits.slice(7)}`;
};

const getBrandLabel = (value: string | null | undefined) => {
  const normalized = String(value ?? '').toUpperCase();
  if (normalized === 'SNIPERFACTORY') return '스나이퍼팩토리';
  if (normalized === 'INSIDEOUT') return '인사이드아웃';
  return normalized || '-';
};

export function AdminManagementPage({ currentUser, workspace, onNotify }: AdminManagementPageProps) {
  const isMaster = currentUser?.role === 'MASTER';
  const brand = workspace === '인사' ? 'INSIDEOUT' : 'SNIPERFACTORY';
  const secondaryBrand = brand === 'SNIPERFACTORY' ? 'INSIDEOUT' : 'SNIPERFACTORY';

  const [activeTab, setActiveTab] = useState<AdminManagementTab>('admins');
  const [admins, setAdmins] = useState<AdminUserRecord[]>([]);
  const [organizationOptions, setOrganizationOptions] = useState<string[]>([]);
  const [isLoading, setIsLoading] = useState(true);
  const [loadWarning, setLoadWarning] = useState<string | null>(null);
  const [pageError, setPageError] = useState<string | null>(null);
  const [pendingDeleteUser, setPendingDeleteUser] = useState<AdminUserRecord | null>(null);
  const [isOrgDialogOpen, setIsOrgDialogOpen] = useState(false);
  const [orgDraft, setOrgDraft] = useState<string[]>([]);
  const [orgDialogError, setOrgDialogError] = useState<string | null>(null);
  const [selectedAdminId, setSelectedAdminId] = useState<string | null>(null);
  const [adminEditError, setAdminEditError] = useState<string | null>(null);
  const [isAdminTableEditing, setIsAdminTableEditing] = useState(false);
  const [adminDrafts, setAdminDrafts] = useState<AdminDraftMap>({});
  const [isSavingAdminDrafts, setIsSavingAdminDrafts] = useState(false);
  const [adminTableView, setAdminTableView] = useState<AdminTableView>('all');

  useEffect(() => {
    let cancelled = false;

    async function load() {
      setIsLoading(true);
      setPageError(null);

      try {
        const [currentBrandResult, secondaryBrandResult] = await Promise.all([
          loadAdminManagementData(brand),
          loadAdminManagementData(secondaryBrand),
        ]);
        if (cancelled) return;

        const nextAdmins = new Map<string, AdminUserRecord>();
        [...currentBrandResult.admins, ...secondaryBrandResult.admins].forEach((admin) => {
          nextAdmins.set(admin.id, admin);
        });
        setAdmins(Array.from(nextAdmins.values()));

        setOrganizationOptions(Array.from(new Set([...currentBrandResult.organizationOptions, ...secondaryBrandResult.organizationOptions])));
        setLoadWarning([currentBrandResult.warning, secondaryBrandResult.warning].filter(Boolean).join(' / ') || null);
      } catch (error) {
        if (cancelled) return;
        setAdmins([]);
        setOrganizationOptions([]);
        setLoadWarning(null);
        setPageError(error instanceof Error ? error.message : '관리자 목록을 불러오지 못했습니다.');
      } finally {
        if (!cancelled) setIsLoading(false);
      }
    }

    void load();

    return () => {
      cancelled = true;
    };
  }, [brand, secondaryBrand]);

  const roleSummary = useMemo(() => {
    const masterCount = admins.filter((admin) => String(admin.role).toUpperCase() === 'MASTER').length;
    const adminCount = admins.filter((admin) => String(admin.role).toUpperCase() === 'ADMIN').length;
    return { masterCount, adminCount };
  }, [admins]);

  const organizationSelectOptions = useMemo(() => {
    const values = new Set<string>(organizationOptions);
    admins.forEach((admin) => {
      if (admin.organization?.trim()) values.add(admin.organization.trim());
    });
    return Array.from(values);
  }, [admins, organizationOptions]);

  const visibleAdmins = useMemo(
    () =>
      admins.filter((admin) => {
        const role = String(admin.role ?? '').toUpperCase();
        const adminBrand = String(admin.brand ?? '').toUpperCase();
        return role === 'MASTER' || (role === 'ADMIN' && adminBrand === brand);
      }),
    [admins, brand],
  );

  const tableViewAdmins = useMemo(() => {
    const sorted = [...visibleAdmins];

    if (adminTableView === 'organization') {
      sorted.sort((left, right) => {
        const leftGroup = (left.organization ?? '미지정').trim() || '미지정';
        const rightGroup = (right.organization ?? '미지정').trim() || '미지정';
        if (leftGroup !== rightGroup) return leftGroup.localeCompare(rightGroup, 'ko');
        return String(left.name ?? '').localeCompare(String(right.name ?? ''), 'ko');
      });
      return sorted;
    }

    if (adminTableView === 'role') {
      const roleOrder = (role: string | null | undefined) => (String(role ?? '').toUpperCase() === 'MASTER' ? 0 : 1);
      sorted.sort((left, right) => {
        const leftRank = roleOrder(left.role);
        const rightRank = roleOrder(right.role);
        if (leftRank !== rightRank) return leftRank - rightRank;
        return String(left.name ?? '').localeCompare(String(right.name ?? ''), 'ko');
      });
      return sorted;
    }

    sorted.sort((left, right) => String(left.name ?? '').localeCompare(String(right.name ?? ''), 'ko'));
    return sorted;
  }, [adminTableView, visibleAdmins]);

  const tableRows = useMemo<AdminTableRow[]>(() => {
    if (adminTableView === 'all') {
      return tableViewAdmins.map((admin) => ({ type: 'admin', admin }));
    }

    if (adminTableView === 'organization') {
      const grouped = new Map<string, AdminUserRecord[]>();
      tableViewAdmins.forEach((admin) => {
        const groupKey = (admin.organization ?? '미지정').trim() || '미지정';
        grouped.set(groupKey, [...(grouped.get(groupKey) ?? []), admin]);
      });

      return Array.from(grouped.entries()).flatMap(([groupKey, groupAdmins]) => [
        {
          type: 'group' as const,
          key: `organization:${groupKey}`,
          label: groupKey,
          count: groupAdmins.length,
        },
        ...groupAdmins.map((admin) => ({ type: 'admin' as const, admin })),
      ]);
    }

    const roleGroups = [
      { key: 'role:MASTER', label: 'MASTER' },
      { key: 'role:ADMIN', label: 'ADMIN' },
    ];

    return roleGroups.flatMap((group) => {
      const groupAdmins = tableViewAdmins.filter((admin) => String(admin.role ?? '').toUpperCase() === group.label);
      return groupAdmins.length
        ? [
            {
              type: 'group' as const,
              key: group.key,
              label: group.label,
              count: groupAdmins.length,
            },
            ...groupAdmins.map((admin) => ({ type: 'admin' as const, admin })),
          ]
        : [];
    });
  }, [adminTableView, tableViewAdmins]);
  const {
    visibleItems: visibleTableRows,
    pageSize: adminPageSize,
    setPageSize: setAdminPageSize,
    currentPage: adminCurrentPage,
    pageCount: adminPageCount,
    startIndex: adminStartIndex,
    endIndex: adminEndIndex,
    hasPreviousPage: hasPreviousAdminPage,
    hasNextPage: hasNextAdminPage,
    goToPreviousPage: goToPreviousAdminPage,
    goToNextPage: goToNextAdminPage,
  } = useInfiniteScroll(tableRows, {
    initialCount: 20,
    step: 20,
    resetKey: `${adminTableView}|${tableRows
      .map((row) => (row.type === 'group' ? `group:${row.key}` : `admin:${row.admin.id}`))
      .join(',')}`,
  });

  const getOrganizationUsageCount = (organization: string) =>
    admins.filter((admin) => admin.organization?.trim() === organization.trim()).length;

  const openOrganizationDialog = () => {
    setOrgDraft(organizationSelectOptions.length ? organizationSelectOptions : ['']);
    setOrgDialogError(null);
    setIsOrgDialogOpen(true);
  };

  useEffect(() => {
    if (!tableViewAdmins.length) {
      setSelectedAdminId(null);
      return;
    }

    setSelectedAdminId((current) => (current && tableViewAdmins.some((admin) => admin.id === current) ? current : tableViewAdmins[0].id));
  }, [tableViewAdmins]);

  const startAdminTableEditing = () => {
    if (!isMaster || !visibleAdmins.length) return;

    setAdminDrafts(
      visibleAdmins.reduce<AdminDraftMap>((accumulator, admin) => {
        accumulator[admin.id] = {
          name: admin.name ?? '',
          phone: formatPhoneNumber(admin.phone ?? ''),
          role: String(admin.role ?? 'ADMIN').toUpperCase() === 'MASTER' ? 'MASTER' : 'ADMIN',
          organization: admin.organization ?? '',
        };
        return accumulator;
      }, {}),
    );
    setAdminEditError(null);
    setIsAdminTableEditing(true);
  };

  const cancelAdminTableEditing = () => {
    setIsAdminTableEditing(false);
    setAdminDrafts({});
    setAdminEditError(null);
  };

  const validateOrganizationDraft = (draft: string[]) => {
    const trimmed = draft.map((value) => value.trim()).filter(Boolean);

    if (!trimmed.length) {
      return '최소 1개의 조직/팀 이름을 입력해 주세요.';
    }

    const duplicates = trimmed.filter((value, index) => trimmed.indexOf(value) !== index);
    if (duplicates.length) {
      return '중복된 조직/팀명은 등록할 수 없습니다.';
    }

    const removedInUse = organizationOptions.find((organization) => !trimmed.includes(organization) && getOrganizationUsageCount(organization) > 0);
    if (removedInUse) {
      return `"${removedInUse}"은(는) 소속된 사람이 있어 삭제할 수 없습니다.`;
    }

    return '';
  };

  const saveOrganizationDialog = () => {
    const nextOptions = Array.from(new Set(orgDraft.map((value) => value.trim()).filter(Boolean)));
    const validationError = validateOrganizationDraft(orgDraft);

    if (validationError) {
      setOrgDialogError(validationError);
      return;
    }

    saveStoredOrganizationOptions(brand, nextOptions);
    setOrganizationOptions(nextOptions);
    setIsOrgDialogOpen(false);
    setOrgDialogError(null);
    onNotify?.('저장되었습니다.');
  };

  const updateAdminDraft = (userId: string, field: keyof AdminDraftRecord, value: string) => {
    setAdminDrafts((current) => {
      const target = current[userId];
      if (!target) return current;
      return {
        ...current,
        [userId]: {
          ...target,
          [field]: value,
        },
      };
    });
    setAdminEditError(null);
  };

  const saveAdminTableEditing = async () => {
    if (!isMaster || !visibleAdmins.length) return;

    for (const admin of visibleAdmins) {
      const draft = adminDrafts[admin.id];
      const nextName = (draft?.name ?? admin.name ?? '').trim();
      const nextPhone = formatPhoneNumber(draft?.phone ?? admin.phone ?? '').trim();
      const nextOrganization = (draft?.organization ?? admin.organization ?? '').trim();

      if (!nextName) {
        setAdminEditError('관리자 이름을 입력해 주세요.');
        return;
      }

      if (nextOrganization && !organizationSelectOptions.includes(nextOrganization)) {
        setAdminEditError('선택한 조직/팀이 목록에 없습니다. 조직/팀 편집에서 먼저 추가해 주세요.');
        return;
      }
    }

    const updates = visibleAdmins
      .map((admin) => {
        const draft = adminDrafts[admin.id];
        const nextName = (draft?.name ?? admin.name ?? '').trim();
        const nextPhone = formatPhoneNumber(draft?.phone ?? admin.phone ?? '').trim();
        const nextRole = String(draft?.role ?? admin.role ?? 'ADMIN').toUpperCase() === 'MASTER' ? 'MASTER' : 'ADMIN';
        const nextOrganization = (draft?.organization ?? admin.organization ?? '').trim() || null;
        const currentRole = String(admin.role ?? 'ADMIN').toUpperCase() === 'MASTER' ? 'MASTER' : 'ADMIN';
        const currentOrganization = (admin.organization ?? '').trim() || null;
        const hasChanges =
          nextName !== (admin.name ?? '') ||
          nextPhone !== (admin.phone ?? '') ||
          nextRole !== currentRole ||
          nextOrganization !== currentOrganization;

        return hasChanges
          ? {
              id: admin.id,
              name: nextName,
              phone: nextPhone,
              role: nextRole,
              organization: nextOrganization,
            }
          : null;
      })
      .filter((value): value is { id: string; name: string; phone: string; role: 'MASTER' | 'ADMIN'; organization: string | null } => Boolean(value));

    if (!updates.length) {
      cancelAdminTableEditing();
      onNotify?.('저장되었습니다.');
      return;
    }

    setIsSavingAdminDrafts(true);
    const previousAdmins = admins;

    try {
      await Promise.all(
        updates.map((update) =>
          updateAdminUserProfile(update.id, {
            name: update.name,
            phone: update.phone,
            role: update.role,
            organization: update.organization,
          }),
        ),
      );

      const refreshed = await loadAdminManagementData(brand);
      setAdmins(refreshed.admins);
      setOrganizationOptions(refreshed.organizationOptions);
      setLoadWarning(refreshed.warning ?? null);
      cancelAdminTableEditing();
      onNotify?.('저장되었습니다.');
    } catch (error) {
      setAdmins(previousAdmins);
      setAdminEditError(error instanceof Error ? error.message : '관리자 정보를 저장하지 못했습니다.');
    } finally {
      setIsSavingAdminDrafts(false);
    }
  };

  const confirmDeleteUser = async () => {
    if (!pendingDeleteUser) return;

    const userId = pendingDeleteUser.id;
    setPendingDeleteUser(null);

    const previousAdmins = admins;
    setAdmins((current) => current.filter((user) => user.id !== userId));

    try {
      await deleteAdminUser(userId);
      onNotify?.('삭제되었습니다.');
    } catch (error) {
      setAdmins(previousAdmins);
      setPageError(error instanceof Error ? error.message : '계정을 삭제하지 못했습니다.');
    }
  };

  return (
    <section className="admin-page" aria-label="관리자 및 권한 관리">
      <header className="admin-page__header">
        <div>
          <div className="admin-page__eyebrow">설정</div>
          <h1 className="admin-page__title">관리자 및 권한 관리</h1>
          <p className="admin-page__description">해당 브랜드의 관리자 목록, 권한, 조직/팀 카테고리를 관리합니다.</p>
        </div>
      </header>

      <div className="admin-page__tabs" role="tablist" aria-label="관리자 관리 탭">
        <button
          type="button"
          role="tab"
          aria-selected={activeTab === 'admins'}
          className={`admin-page__tab ${activeTab === 'admins' ? 'admin-page__tab--active' : ''}`}
          onClick={() => setActiveTab('admins')}
        >
          관리자 관리
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={activeTab === 'permissions'}
          className={`admin-page__tab ${activeTab === 'permissions' ? 'admin-page__tab--active' : ''}`}
          onClick={() => setActiveTab('permissions')}
        >
          권한 관리
        </button>
      </div>

      {loadWarning ? <div className="admin-page__notice">{loadWarning}</div> : null}
      {pageError ? <div className="admin-page__notice admin-page__notice--error">{pageError}</div> : null}

      {activeTab === 'admins' ? (
        <div className="admin-page__card">
          <div className="admin-page__summary">
            <div className="admin-page__summary-item">
              <span>MASTER</span>
              <strong>{roleSummary.masterCount}명</strong>
            </div>
            <div className="admin-page__summary-item">
              <span>ADMIN</span>
              <strong>{roleSummary.adminCount}명</strong>
            </div>
            <div className="admin-page__summary-item">
              <span>조직/팀</span>
              <strong>{organizationSelectOptions.length}개</strong>
            </div>
            <div className="admin-page__summary-item">
              <span>브랜드</span>
              <strong>{brand}</strong>
            </div>
          </div>

          <div className="admin-page__table-toolbar">
            <div className="admin-page__table-toolbar-copy">
              <strong>관리자 테이블</strong>
              <span>{isAdminTableEditing ? '행 수정 후 저장 버튼을 눌러 DB에 반영합니다.' : '관리자 정보 편집 버튼으로 인라인 편집을 시작할 수 있습니다.'}</span>
            </div>
            <div className="admin-page__table-toolbar-actions">
              <div className="admin-page__chip-group" role="tablist" aria-label="관리자 테이블 보기 방식">
                <button
                  type="button"
                  role="tab"
                  aria-selected={adminTableView === 'all'}
                  className={`admin-page__chip ${adminTableView === 'all' ? 'admin-page__chip--active' : ''}`}
                  onClick={() => setAdminTableView('all')}
                >
                  전체보기
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={adminTableView === 'organization'}
                  className={`admin-page__chip ${adminTableView === 'organization' ? 'admin-page__chip--active' : ''}`}
                  onClick={() => setAdminTableView('organization')}
                >
                  조직/팀별
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={adminTableView === 'role'}
                  className={`admin-page__chip ${adminTableView === 'role' ? 'admin-page__chip--active' : ''}`}
                  onClick={() => setAdminTableView('role')}
                >
                  권한별
                </button>
              </div>
              {isAdminTableEditing ? (
                <>
                  <button type="button" className="admin-page__ghost-button" onClick={cancelAdminTableEditing} disabled={isSavingAdminDrafts}>
                    취소
                  </button>
                  <button
                    type="button"
                    className="admin-page__primary-button"
                    onClick={() => void saveAdminTableEditing()}
                    disabled={!isMaster || isSavingAdminDrafts}
                  >
                    저장
                  </button>
                </>
              ) : (
                <>
                  <button type="button" className="admin-page__ghost-button" onClick={startAdminTableEditing} disabled={!isMaster || !visibleAdmins.length}>
                    관리자 정보 편집
                  </button>
                  <button type="button" className="admin-page__ghost-button" onClick={openOrganizationDialog} disabled={!isMaster}>
                    조직/팀 편집
                  </button>
                </>
              )}
            </div>
          </div>

          {adminEditError ? <div className="admin-page__notice admin-page__notice--error">{adminEditError}</div> : null}

          <div className="admin-page__table-wrap">
            <PaginationControls
              totalCount={tableRows.length}
              pageSize={adminPageSize}
              currentPage={adminCurrentPage}
              pageCount={adminPageCount}
              startIndex={adminStartIndex}
              endIndex={adminEndIndex}
              hasPreviousPage={hasPreviousAdminPage}
              hasNextPage={hasNextAdminPage}
              onPageSizeChange={setAdminPageSize}
              onPreviousPage={goToPreviousAdminPage}
              onNextPage={goToNextAdminPage}
              label="관리자 목록 페이지네이션"
              className="admin-page__pagination"
            />
            <table className="admin-table">
              <colgroup>
                <col style={{ width: '18%' }} />
                <col style={{ width: '12%' }} />
                <col style={{ width: '22%' }} />
                <col style={{ width: '12%' }} />
                <col style={{ width: '14%' }} />
                <col style={{ width: '14%' }} />
                <col style={{ width: '8%' }} />
              </colgroup>
              <thead>
                <tr>
                  <th scope="col">관리자 이름</th>
                  <th scope="col">번호</th>
                  <th scope="col">이메일</th>
                  <th scope="col">권한</th>
                  <th scope="col">브랜드</th>
                  <th scope="col">조직/팀</th>
                  <th scope="col">관리</th>
                </tr>
              </thead>
              <tbody>
                {isLoading ? (
                  <tr>
                    <td colSpan={7}>
                      <div className="admin-page__empty">관리자 목록을 불러오는 중입니다.</div>
                    </td>
                  </tr>
                ) : visibleTableRows.length ? (
                  visibleTableRows.map((row) => {
                    if (row.type === 'group') {
                      return (
                            <tr key={row.key} className="admin-table__group-row">
                          <td colSpan={7}>
                            <div className="admin-table__group">
                              <strong>{row.label}</strong>
                              <span>{row.count}명</span>
                            </div>
                          </td>
                        </tr>
                      );
                    }

                    const admin = row.admin;
                    const isCurrentUser = currentUser?.id === admin.id;
                    const draft = adminDrafts[admin.id] ?? {
                      name: admin.name ?? '',
                      phone: admin.phone ?? '',
                      role: String(admin.role ?? 'ADMIN').toUpperCase() === 'MASTER' ? 'MASTER' : 'ADMIN',
                      organization: admin.organization ?? '',
                    };
                    return (
                      <tr
                        key={admin.id}
                        className={selectedAdminId === admin.id ? 'admin-table__row admin-table__row--selected' : 'admin-table__row'}
                        onClick={() => {
                          if (!isAdminTableEditing) {
                            setSelectedAdminId(admin.id);
                          }
                        }}
                      >
                        <td>
                          <div className="admin-table__name">
                            {isAdminTableEditing ? (
                              <input
                                type="text"
                                className="admin-table__inline-input"
                                value={draft.name}
                                onChange={(event) => updateAdminDraft(admin.id, 'name', event.target.value)}
                                onClick={(event) => event.stopPropagation()}
                                placeholder="관리자 이름"
                              />
                            ) : (
                              <strong>{admin.name || '이름 없음'}</strong>
                            )}
                            {isCurrentUser ? <span className="admin-table__badge">내 계정</span> : null}
                          </div>
                        </td>
                        <td>
                          {isAdminTableEditing ? (
                              <input
                                type="text"
                                className="admin-table__inline-input"
                                value={draft.phone}
                                onChange={(event) => updateAdminDraft(admin.id, 'phone', formatPhoneNumber(event.target.value))}
                                onClick={(event) => event.stopPropagation()}
                                placeholder="번호"
                              />
                          ) : (
                            formatPhoneNumber(admin.phone ?? '') || '-'
                          )}
                        </td>
                        <td>{admin.email || '-'}</td>
                        <td>
                          {isAdminTableEditing ? (
                            <div onClick={(event) => event.stopPropagation()}>
                              <DropdownSelect
                                label="권한"
                                value={draft.role}
                                placeholder="권한 선택"
                                options={[
                                  { label: 'ADMIN', value: 'ADMIN' },
                                  { label: 'MASTER', value: 'MASTER' },
                                ]}
                                onChange={(nextValue) => updateAdminDraft(admin.id, 'role', nextValue === 'MASTER' ? 'MASTER' : 'ADMIN')}
                              />
                            </div>
                          ) : (
                            <span className="admin-table__value">{String(admin.role ?? '-').toUpperCase()}</span>
                          )}
                        </td>
                        <td>
                          <span className="admin-table__value">
                            {String(admin.role ?? '').toUpperCase() === 'ADMIN' ? getBrandLabel(admin.brand) : '-'}
                          </span>
                        </td>
                        <td>
                          {isAdminTableEditing ? (
                            <div onClick={(event) => event.stopPropagation()}>
                              <DropdownSelect
                                label="조직/팀"
                                value={draft.organization}
                                placeholder="조직/팀 선택"
                                options={organizationSelectOptions.map((organization) => ({ label: organization, value: organization }))}
                                onChange={(nextValue) => updateAdminDraft(admin.id, 'organization', nextValue)}
                              />
                            </div>
                          ) : (
                            <span className="admin-table__value">{admin.organization || '미지정'}</span>
                          )}
                        </td>
                        <td>
                          {isAdminTableEditing ? (
                            <button
                              type="button"
                              className="admin-table__danger-button"
                              disabled={!isMaster || isCurrentUser}
                              onClick={(event) => {
                                event.stopPropagation();
                                setPendingDeleteUser(admin);
                              }}
                            >
                              삭제
                            </button>
                          ) : null}
                        </td>
                      </tr>
                    );
                  })
                ) : (
                  <tr>
                    <td colSpan={7}>
                      <div className="admin-page__empty">해당 브랜드에 등록된 관리자 계정이 없습니다.</div>
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      ) : (
        <div className="admin-page__card">
          <div className="admin-page__empty admin-page__empty--centered">기능 준비중입니다.</div>
          </div>
      )}

      {isOrgDialogOpen
        ? createPortal(
            <div
              className="sidebar-profile-dialog admin-org-dialog"
              role="presentation"
              onMouseDown={(event) => {
                if (event.target === event.currentTarget) {
                  setIsOrgDialogOpen(false);
                  setOrgDialogError(null);
                }
              }}
            >
              <div className="sidebar-profile-dialog__panel admin-org-dialog__panel" role="dialog" aria-modal="true" aria-labelledby="admin-org-dialog-title">
                <div className="sidebar-profile-dialog__header">
                  <div>
                    <div className="sidebar-profile-dialog__eyebrow">설정</div>
                    <h2 id="admin-org-dialog-title" className="sidebar-profile-dialog__title">
                      조직/팀 편집
                    </h2>
                  </div>
                  <button
                    type="button"
                    className="sidebar-profile-dialog__close"
                    aria-label="조직/팀 편집 닫기"
                    onClick={() => {
                      setIsOrgDialogOpen(false);
                      setOrgDialogError(null);
                    }}
                  >
                    ×
                  </button>
                </div>

                <div className="sidebar-profile-dialog__body admin-org-dialog__body">
                  <p className="sidebar-profile-dialog__description">현재 브랜드에서 사용할 조직/팀 카테고리를 직접 편집합니다.</p>
                  <div className="admin-org-dialog__list">
                    {orgDraft.map((organization, index) => (
                      <div key={index} className="admin-org-dialog__row">
                        <input
                          type="text"
                          value={organization}
                          onChange={(event) =>
                            setOrgDraft((current) => current.map((item, itemIndex) => (itemIndex === index ? event.target.value : item)))
                          }
                          placeholder="조직/팀 이름"
                        />
                        <button
                          type="button"
                          className="admin-org-dialog__remove"
                          onClick={() => {
                            const targetOrganization = organization.trim();
                            if (targetOrganization && getOrganizationUsageCount(targetOrganization) > 0) {
                              setOrgDialogError(`"${targetOrganization}"은(는) 소속된 사람이 있어 삭제할 수 없습니다.`);
                              return;
                            }

                            setOrgDraft((current) => current.filter((_, itemIndex) => itemIndex !== index));
                            setOrgDialogError(null);
                          }}
                          disabled={orgDraft.length === 1}
                        >
                          삭제
                        </button>
                      </div>
                    ))}
                  </div>

                  {orgDialogError ? <div className="sidebar-profile-dialog__help admin-org-dialog__error">{orgDialogError}</div> : null}

                  <button type="button" className="admin-org-dialog__add" onClick={() => setOrgDraft((current) => [...current, ''])}>
                    조직/팀 추가
                  </button>
                </div>

                <div className="sidebar-profile-dialog__actions">
                  <button
                    type="button"
                    className="sidebar-profile-dialog__button sidebar-profile-dialog__button--secondary"
                    onClick={() => {
                      setIsOrgDialogOpen(false);
                      setOrgDialogError(null);
                    }}
                  >
                    취소
                  </button>
                  <button type="button" className="sidebar-profile-dialog__button sidebar-profile-dialog__button--primary" onClick={saveOrganizationDialog}>
                    저장
                  </button>
                </div>
              </div>
            </div>,
            document.body,
          )
        : null}

      {pendingDeleteUser ? (
        <TagDialog
          titleId="admin-user-delete-dialog-title"
          eyebrow="관리자 삭제"
          title="삭제하시겠습니까?"
          description={`"${pendingDeleteUser.name ?? '관리자'}" 계정을 삭제합니다.`}
          isRemoval
          showField={false}
          value=""
          confirmLabel="확인"
          onChange={() => undefined}
          onClose={() => setPendingDeleteUser(null)}
          onConfirm={() => void confirmDeleteUser()}
        />
      ) : null}
    </section>
  );
}

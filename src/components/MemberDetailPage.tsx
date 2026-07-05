import { useEffect, useMemo, useState } from 'react';

import { DetailMemoPanel, type DetailMemoPanelItem } from './DetailMemoPanel';
import { TagDialog } from './TagDialog';
import type { MemberViewRow } from '../services/memberManagement';

type MemberDetailPageProps = {
  member: MemberViewRow;
  isTagged: boolean;
  onBack: () => void;
  onCopyValue: (value: string) => void;
  onShowToast: (message: string) => void;
  onOpenTag: () => void;
  onMemoAdd: (memo: string) => void;
  onMemoEdit: (memoId: string, nextMemo: string) => void;
  onMemoDelete: (memoId: string) => void;
  onRevokeMarketingConsent: () => Promise<void>;
};

type SentMessage = {
  id: string;
  title: string;
  sentAt: string;
  content: string;
};

export function MemberDetailPage({
  member,
  isTagged,
  onBack,
  onCopyValue,
  onShowToast,
  onOpenTag,
  onMemoAdd,
  onMemoEdit,
  onMemoDelete,
  onRevokeMarketingConsent,
}: MemberDetailPageProps) {
  const [expandedApplicationId, setExpandedApplicationId] = useState<string | null>(member.applicationHistory[0]?.id ?? null);
  const [memoDraft, setMemoDraft] = useState('');
  const [editingMemoId, setEditingMemoId] = useState<string | null>(null);
  const [isMemoPanelCollapsed, setIsMemoPanelCollapsed] = useState(false);
  const [isConsentDialogOpen, setIsConsentDialogOpen] = useState(false);
  const [isConsentUpdating, setIsConsentUpdating] = useState(false);

  useEffect(() => {
    window.scrollTo(0, 0);
    document.documentElement.scrollTop = 0;
    document.body.scrollTop = 0;
  }, []);

  const copyValueWithToast = async (value: string) => {
    try {
      await navigator.clipboard.writeText(value);
    } catch {
      const textarea = document.createElement('textarea');
      textarea.value = value;
      textarea.setAttribute('readonly', 'true');
      textarea.style.position = 'fixed';
      textarea.style.opacity = '0';
      document.body.appendChild(textarea);
      textarea.select();
      document.execCommand('copy');
      document.body.removeChild(textarea);
    }

    onShowToast('복사되었습니다.');
  };

  const sentMessages = useMemo<SentMessage[]>(
    () =>
      member.applicationHistory.length
        ? member.applicationHistory.slice(0, 3).map((application, index) => ({
            id: `${member.id}-message-${application.id}-${index}`,
            title: `${application.courseName} 안내 문자`,
            sentAt: application.appliedAt,
            content: `${member.name}님께 ${application.courseName} 관련 안내를 보냈습니다.`,
          }))
        : [
            {
              id: `${member.id}-message-fallback-1`,
              title: '환영 안내 문자',
              sentAt: member.joinedAtLabel,
              content: `${member.name}님께 가입 환영 안내 문자를 보낸 기록이 없습니다. 예시 메시지입니다.`,
            },
          ],
    [member],
  );

  const dashboardCards = [
    { label: '가입 정보', value: member.signupStatus, note: member.signupLabel },
    { label: '지원 이력', value: `${member.applicationHistory.length}건`, note: '지원한 과정' },
    { label: '수강 이력', value: `${member.courseHistory.length}건`, note: '수강 완료 및 이력' },
    { label: '보낸 문자', value: `${sentMessages.length}건`, note: '최근 발송' },
  ];

  const handleSubmitMemo = () => {
    const nextMemo = memoDraft.trim();
    if (!nextMemo) return;

    if (editingMemoId) {
      onMemoEdit(editingMemoId, nextMemo);
    } else {
      onMemoAdd(nextMemo);
    }

    setMemoDraft('');
    setEditingMemoId(null);
  };

  return (
    <div className={`company-detail-layout ${isMemoPanelCollapsed ? 'company-detail-layout--memo-collapsed' : ''}`}>
      <section className="company-detail company-detail--frame member-detail-page" aria-label="가입 회원 상세">
        <div className="company-detail__workspace">
          <div className="company-detail__main-column">
            <div className="member-detail-page__header">
              <div className="company-detail__title-row">
                <button type="button" className="member-detail-page__back-button" aria-label="목록으로 이동" onClick={onBack}>
                  <img src="/assets/arrow-down.svg" alt="" aria-hidden="true" className="member-detail-page__back-button-icon" />
                </button>
                <h1 className="company-detail__title">{member.name}</h1>
                <span className={`company-detail__title-dot ${isTagged ? 'company-detail__title-dot--active' : ''}`} aria-hidden="true" />
                <button type="button" className={`company-detail__tag-edit ${isTagged ? 'company-detail__tag-edit--active' : ''}`} onClick={onOpenTag}>
                  {isTagged ? '태그 해제' : '태그 추가'}
                </button>
              </div>
              <p className="company-detail__header-subtitle">
                {member.email || '이메일 미등록'} / {member.phone || '연락처 미등록'}
              </p>
            </div>

            <div className="member-detail-page__actions">
              <button
                type="button"
                className="company-detail__quick-action"
                onClick={() => {
                  onCopyValue(window.location.href);
                }}
              >
                <img src="/assets/share.svg" alt="" aria-hidden="true" className="company-detail__quick-action-symbol" />
                <span className="company-detail__quick-action-label">공유</span>
              </button>
            </div>

            <div className="member-detail-page__dashboard">
              {dashboardCards.map((card) => (
                <article key={card.label} className="member-detail-page__dashboard-card">
                  <span className="member-detail-page__dashboard-label">{card.label}</span>
                  <strong className="member-detail-page__dashboard-value">{card.value}</strong>
                  <span className="member-detail-page__dashboard-note">{card.note}</span>
                </article>
              ))}
            </div>

            <section className="member-detail-page__section">
              <div className="detail-section__header">
                <h2 className="detail-section__title">가입 정보</h2>
              </div>
              <div className="member-detail-page__info-list">
                {[
                  { label: '이름', value: member.name },
                  { label: '생년월일', value: member.birthDateLabel || '-' },
                  { label: '이메일', value: member.email || '-', copyable: !!member.email },
                  { label: '연락처', value: member.phone || '-', copyable: !!member.phone },
                  { label: '가입여부', value: member.signupStatus },
                  { label: '가입경로', value: member.signupLabel },
                  { label: '가입일자', value: member.joinedAtLabel || '-' },
                  { label: '가입정보 업데이트 일자', value: member.updatedAtLabel || '-' },
                  {
                    label: '마케팅 정보 수신 동의 여부',
                    value: member.smsConsent === null ? '미확인' : member.smsConsent ? '동의' : '미동의',
                    action:
                      member.smsConsent === true ? (
                        <button type="button" className="member-detail-page__revoke-button" onClick={() => setIsConsentDialogOpen(true)}>
                          수신 거부
                        </button>
                      ) : null,
                  },
                  { label: '상태', value: member.status || '미확인' },
                  { label: '관심분야', value: member.interest || '-' },
                  { label: '전공', value: member.major || '-' },
                  { label: '직무', value: member.job || '-' },
                ].map((row) => (
                  <div key={row.label} className="member-detail-page__info-row">
                    <div className="member-detail-page__info-label">{row.label}</div>
                    <div className="member-detail-page__info-value">
                      <span>{row.value}</span>
                      {'action' in row ? row.action : null}
                      {row.copyable ? (
                        <button
                          type="button"
                          className="company-detail__copy-button member-detail-page__copy-button"
                          aria-label={`${row.label} 복사`}
                          onClick={() => {
                            void copyValueWithToast(String(row.value));
                          }}
                        >
                          <img src="/assets/copy.svg" alt="" aria-hidden="true" className="company-detail__copy-icon" />
                        </button>
                      ) : null}
                    </div>
                  </div>
                ))}
              </div>
            </section>

            <section className="member-detail-page__section">
              <div className="detail-section__header">
                <h2 className="detail-section__title">지원이력</h2>
                <span className="company-detail__summary-value">{member.applicationHistory.length}건</span>
              </div>
              {member.applicationHistory.length ? (
                <div className="member-detail-page__application-grid">
                  {member.applicationHistory.map((application) => {
                    const isOpen = expandedApplicationId === application.id;
                    return (
                      <article
                        key={application.id}
                        className={`member-detail-page__application-card ${isOpen ? 'member-detail-page__application-card--open' : ''}`}
                      >
                        <button
                          type="button"
                          className="member-detail-page__application-head"
                          onClick={() => setExpandedApplicationId((current) => (current === application.id ? null : application.id))}
                        >
                          <div className="member-detail-page__application-head-copy">
                            <strong>{application.courseName}</strong>
                            <span className="member-detail-page__application-type">
                              {application.applicationType === 'formal'
                                ? '정식 모집 지원'
                                : application.applicationType === 'open_notification'
                                  ? '오픈 알림 지원'
                                  : '사전 모집 지원'}
                            </span>
                          </div>
                          <span>{application.appliedAt}</span>
                        </button>
                        {isOpen ? (
                          <div className="member-detail-page__application-body">
                            <div className="member-detail-page__application-status">상태: {application.status}</div>
                            <div className="member-detail-page__application-content">{application.content}</div>
                          </div>
                        ) : null}
                      </article>
                    );
                  })}
                </div>
              ) : (
                <div className="company-detail__tab-placeholder">지원 이력이 없습니다.</div>
              )}
            </section>

            <section className="member-detail-page__section">
              <div className="detail-section__header">
                <h2 className="detail-section__title">수강이력</h2>
                <span className="company-detail__summary-value">{member.courseHistory.length}건</span>
              </div>
              {member.courseHistory.length ? (
                <div className="member-detail-page__chip-wrap">
                  {member.courseHistory.map((course) => (
                    <span key={course} className="member-detail-page__chip">
                      {course}
                    </span>
                  ))}
                </div>
              ) : (
                <div className="company-detail__tab-placeholder">수강 이력이 없습니다.</div>
              )}
            </section>

            <section className="member-detail-page__section">
              <div className="detail-section__header">
                <h2 className="detail-section__title">보낸 문자</h2>
                <span className="company-detail__summary-value">{sentMessages.length}건</span>
              </div>
              <div className="member-detail-page__message-list">
                {sentMessages.map((message) => (
                  <article key={message.id} className="member-detail-page__message-card">
                    <strong>{message.title}</strong>
                    <span>{message.sentAt}</span>
                    <p>{message.content}</p>
                  </article>
                ))}
              </div>
            </section>
          </div>
        </div>
      </section>

      <DetailMemoPanel
        ariaLabel="회원 메모"
        title="메모"
        note="가입 회원 메모를 여기에서 빠르게 확인하고 관리할 수 있습니다."
        items={member.memos.map((memo): DetailMemoPanelItem => ({
          id: memo.id,
          date: new Date(memo.createdAt).toLocaleDateString('ko-KR', { year: '2-digit', month: '2-digit', day: '2-digit' }),
          author: memo.authorName || '운영자',
          body: memo.content,
          onEdit: () => {
            setMemoDraft(memo.content);
            setEditingMemoId(memo.id);
          },
          onDelete: () => onMemoDelete(memo.id),
        }))}
        emptyMessage="남긴 메모가 없습니다."
        collapsed={isMemoPanelCollapsed}
        onToggleCollapsed={setIsMemoPanelCollapsed}
        composer={{
          mode: 'textarea',
          title: editingMemoId ? '메모 수정' : '메모 등록',
          submitLabel: editingMemoId ? '수정' : '등록',
          value: memoDraft,
          onChange: setMemoDraft,
          onSubmit: handleSubmitMemo,
          placeholder: '메모를 입력하세요',
          rows: 4,
        }}
      />

      {isConsentDialogOpen ? (
        <TagDialog
          className="member-detail-page__consent-dialog"
          panelClassName="member-detail-page__consent-dialog-panel"
          titleId="member-marketing-consent-dialog-title"
          eyebrow="마케팅 수신 거부"
          title="해당 회원이 수신 거부를 요청하셨나요?"
          description="마케팅 수신 동의가 해제됩니다"
          isRemoval
          showField={false}
          value=""
          confirmLabel={isConsentUpdating ? '처리 중...' : '확인'}
          onChange={() => undefined}
          onClose={() => {
            if (!isConsentUpdating) {
              setIsConsentDialogOpen(false);
            }
          }}
          onConfirm={() => {
            if (isConsentUpdating) return;
            setIsConsentUpdating(true);
            void onRevokeMarketingConsent()
              .then(() => {
                setIsConsentDialogOpen(false);
              })
              .finally(() => {
                setIsConsentUpdating(false);
              });
          }}
        />
      ) : null}
    </div>
  );
}

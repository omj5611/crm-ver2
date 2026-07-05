import { useEffect, useMemo, useRef, useState } from 'react';

import { PaginationControls } from './PaginationControls';
import { useInfiniteScroll } from '../hooks/useInfiniteScroll';

type NoticeCategory = '공지' | '점검' | '시스템' | '운영';

type NoticeAttachment = {
  id: string;
  name: string;
  type: string;
  url: string;
  sizeLabel: string;
  width: number;
  isImage: boolean;
};

type NoticeBlock = {
  id: string;
  kind: 'text' | 'image' | 'file';
  text: string;
  attachment?: NoticeAttachment;
  width?: number;
};

type NoticeRecord = {
  id: string;
  title: string;
  category: NoticeCategory;
  content: string;
  attachments: NoticeAttachment[];
  blocks?: NoticeBlock[];
  authorName: string;
  authorRole: string;
  createdAt: string;
  isNew: boolean;
};

type NoticeDraft = {
  title: string;
  category: NoticeCategory;
  blocks: NoticeBlock[];
};

const NOTICE_CATEGORIES: NoticeCategory[] = ['공지', '점검', '시스템', '운영'];

const INITIAL_NOTICES: NoticeRecord[] = [
  {
    id: 'notice-1',
    title: '정기 점검 안내',
    category: '점검',
    content: '# 서비스 점검 안내\n\n- 점검 시간: 07:00 ~ 08:00\n- 영향 범위: 일부 페이지 접속 지연\n\n업데이트 후 다시 확인해 주세요.',
    attachments: [],
    authorName: '오민진',
    authorRole: 'MASTER',
    createdAt: '2026-07-02T01:30:00.000Z',
    isNew: false,
  },
  {
    id: 'notice-2',
    title: '공지사항 카테고리 정리',
    category: '공지',
    content: '## 공지 카테고리 안내\n\n1. 공지\n2. 점검\n3. 시스템\n4. 운영',
    attachments: [],
    authorName: '오민진',
    authorRole: 'MASTER',
    createdAt: '2026-07-01T07:45:00.000Z',
    isNew: false,
  },
];

const NOTICE_STORAGE_KEY = 'crm-notices-v1';

function loadStoredNotices() {
  if (typeof window === 'undefined') return INITIAL_NOTICES;

  const storedValue = window.sessionStorage.getItem(NOTICE_STORAGE_KEY);
  if (!storedValue) return INITIAL_NOTICES;

  try {
    const parsed = JSON.parse(storedValue) as NoticeRecord[];
    if (!Array.isArray(parsed)) return INITIAL_NOTICES;

    return parsed.map((notice) => ({
      ...notice,
      isNew: Boolean(notice.isNew),
      blocks: hydrateNoticeBlocks(notice.content ?? '', notice.attachments ?? [], notice.blocks),
    }));
  } catch {
    return INITIAL_NOTICES;
  }
}

function createNoticeId(prefix: string) {
  return typeof crypto !== 'undefined' && 'randomUUID' in crypto ? crypto.randomUUID() : `${prefix}-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

function createNoticeAttachment(file: File) {
  return {
    id: createNoticeId('notice-attachment'),
    name: file.name,
    type: file.type,
    url: URL.createObjectURL(file),
    sizeLabel: formatFileSize(file.size),
    width: 320,
    isImage: file.type.startsWith('image/'),
  };
}

function createTextBlock(text = ''): NoticeBlock {
  return {
    id: createNoticeId('notice-block'),
    kind: 'text',
    text,
  };
}

function createBlockFromAttachment(attachment: NoticeAttachment): NoticeBlock {
  return {
    id: createNoticeId('notice-block'),
    kind: attachment.isImage ? 'image' : 'file',
    text: '',
    attachment,
    width: attachment.isImage ? attachment.width : undefined,
  };
}

function normalizeNoticeBlock(block: NoticeBlock): NoticeBlock {
  if (block.kind === 'text') {
    return {
      id: block.id || createNoticeId('notice-block'),
      kind: 'text',
      text: block.text ?? '',
    };
  }

  if (!block.attachment) {
    return createTextBlock();
  }

  return {
    id: block.id || createNoticeId('notice-block'),
    kind: block.kind,
    text: '',
    attachment: block.attachment,
    width: block.kind === 'image' ? block.width ?? block.attachment.width : undefined,
  };
}

function hydrateNoticeBlocks(content: string, attachments: NoticeAttachment[], existingBlocks?: NoticeBlock[]) {
  if (Array.isArray(existingBlocks) && existingBlocks.length) {
    return existingBlocks.map((block) => normalizeNoticeBlock(block));
  }

  const attachmentMap = new Map(attachments.map((attachment) => [attachment.id, attachment]));
  const lines = content.split('\n');
  const blocks: NoticeBlock[] = [];
  const textBuffer: string[] = [];

  const flushTextBuffer = () => {
    if (!textBuffer.length) return;
    blocks.push(createTextBlock(textBuffer.join('\n')));
    textBuffer.length = 0;
  };

  lines.forEach((line) => {
    const imageMatch = line.match(/!\[([^\]]*)\]\(attachment:([^)]+)\)/);
    if (imageMatch) {
      flushTextBuffer();
      const attachment = attachmentMap.get(imageMatch[2]);
      if (attachment) {
        blocks.push({
          id: createNoticeId('notice-block'),
          kind: 'image',
          text: '',
          attachment,
          width: attachment.width,
        });
      }
      return;
    }

    const fileMatch = line.match(/^\[file:([^\]]+)\]\(attachment:([^)]+)\)$/);
    if (fileMatch) {
      flushTextBuffer();
      const attachment = attachmentMap.get(fileMatch[2]);
      if (attachment) {
        blocks.push({
          id: createNoticeId('notice-block'),
          kind: 'file',
          text: '',
          attachment,
        });
      }
      return;
    }

    if (!line.trim()) {
      flushTextBuffer();
      return;
    }

    textBuffer.push(line);
  });

  flushTextBuffer();

  attachments
    .filter((attachment) => !blocks.some((block) => block.attachment?.id === attachment.id))
    .forEach((attachment) => {
      blocks.push({
        id: createNoticeId('notice-block'),
        kind: attachment.isImage ? 'image' : 'file',
        text: '',
        attachment,
        width: attachment.isImage ? attachment.width : undefined,
      });
    });

  return blocks.length ? blocks : [createTextBlock()];
}

function serializeNoticeBlocksToContent(blocks: NoticeBlock[]) {
  return blocks
    .map((block) => {
      if (block.kind === 'text') {
        return block.text.trim();
      }

      return '';
    })
    .filter(Boolean)
    .join('\n\n');
}

function renderNoticeBlocksPreview(blocks: NoticeBlock[]) {
  return (
    <div className="notice-preview__content">
      {blocks.map((block) => {
        if (block.kind === 'text') {
          const text = block.text.trim();
          if (!text) {
            return <div key={block.id} className="notice-preview__spacer" aria-hidden="true" />;
          }

          return (
            <p key={block.id} className="notice-preview__paragraph">
              {text}
            </p>
          );
        }

        if (!block.attachment) {
          return null;
        }

        if (block.kind === 'image' || block.attachment.isImage) {
          return (
            <figure key={block.id} className="notice-preview__figure">
              <img src={block.attachment.url} alt={block.attachment.name} style={{ width: `${block.width ?? block.attachment.width}px` }} />
              <figcaption>{block.attachment.name}</figcaption>
            </figure>
          );
        }

        return (
          <div key={block.id} className="notice-preview__file">
            <div className="notice-preview__file-copy">
              <strong>{block.attachment.name}</strong>
              <span>{block.attachment.sizeLabel}</span>
            </div>
          </div>
        );
      })}
    </div>
  );
}

export function NoticeManagementPage({
  currentUser,
  onUnreadCountChange,
}: {
  currentUser?: {
    id: string;
    name: string;
    role: string;
    brand: string | null;
    organization: string | null;
  } | null;
  onUnreadCountChange?: (count: number) => void;
}) {
  const isMaster = currentUser?.role === 'MASTER';
  const [notices, setNotices] = useState<NoticeRecord[]>(() => loadStoredNotices());
  const [selectedCategory, setSelectedCategory] = useState<NoticeCategory | '전체'>('전체');
  const [selectedNoticeId, setSelectedNoticeId] = useState<string | null>(null);
  const [isRegisterOpen, setIsRegisterOpen] = useState(false);
  const [editingNoticeId, setEditingNoticeId] = useState<string | null>(null);
  const [isNoticeMenuOpen, setIsNoticeMenuOpen] = useState(false);
  const [draft, setDraft] = useState<NoticeDraft>({
    title: '',
    category: '공지',
    blocks: [createTextBlock()],
  });
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const visibleNotices = useMemo(
    () => notices.filter((notice) => selectedCategory === '전체' || notice.category === selectedCategory),
    [notices, selectedCategory],
  );

  const sortedNotices = useMemo(
    () => [...visibleNotices].sort((left, right) => new Date(right.createdAt).getTime() - new Date(left.createdAt).getTime()),
    [visibleNotices],
  );
  const {
    visibleItems: visibleNoticeRows,
    pageSize: noticePageSize,
    setPageSize: setNoticePageSize,
    currentPage: noticeCurrentPage,
    pageCount: noticePageCount,
    startIndex: noticeStartIndex,
    endIndex: noticeEndIndex,
    hasPreviousPage: hasPreviousNoticePage,
    hasNextPage: hasNextNoticePage,
    goToPreviousPage: goToPreviousNoticePage,
    goToNextPage: goToNextNoticePage,
  } = useInfiniteScroll(sortedNotices, {
    initialCount: 20,
    step: 20,
    resetKey: `${selectedCategory}|${sortedNotices.map((notice) => notice.id).join(',')}`,
  });

  const unreadCount = useMemo(() => notices.filter((notice) => notice.isNew).length, [notices]);

  const selectedNotice = useMemo(
    () => notices.find((notice) => notice.id === selectedNoticeId) ?? null,
    [notices, selectedNoticeId],
  );

  useEffect(() => {
    onUnreadCountChange?.(unreadCount);
  }, [onUnreadCountChange, unreadCount]);

  useEffect(() => {
    if (typeof window === 'undefined') return;
    window.sessionStorage.setItem(NOTICE_STORAGE_KEY, JSON.stringify(notices));
  }, [notices]);

  useEffect(() => {
    if (selectedNoticeId && !visibleNotices.some((notice) => notice.id === selectedNoticeId)) {
      setSelectedNoticeId(null);
    }
  }, [selectedNoticeId, visibleNotices]);

  const openRegisterDialog = () => {
    if (!isMaster) return;
    setEditingNoticeId(null);
    setDraft({
      title: '',
      category: '공지',
      blocks: [createTextBlock()],
    });
    setIsRegisterOpen(true);
    setIsNoticeMenuOpen(false);
  };

  const closeRegisterDialog = () => {
    setIsRegisterOpen(false);
    setEditingNoticeId(null);
    setDraft({
      title: '',
      category: '공지',
      blocks: [createTextBlock()],
    });
    setIsNoticeMenuOpen(false);
  };

  const createDraftFromNotice = (notice: NoticeRecord): NoticeDraft => ({
    title: notice.title,
    category: notice.category,
    blocks: notice.blocks?.length ? notice.blocks.map((block) => normalizeNoticeBlock(block)) : hydrateNoticeBlocks(notice.content, notice.attachments),
  });

  const updateDraft = (patch: Partial<NoticeDraft>) => {
    setDraft((current) => ({ ...current, ...patch }));
  };

  const appendBlock = (block: NoticeBlock) => {
    setDraft((current) => ({
      ...current,
      blocks: [...current.blocks, block],
    }));
  };

  const updateBlock = (blockId: string, patch: Partial<NoticeBlock>) => {
    setDraft((current) => ({
      ...current,
      blocks: current.blocks.map((block) => (block.id === blockId ? { ...block, ...patch } : block)),
    }));
  };

  const removeBlock = (blockId: string) => {
    setDraft((current) => ({
      ...current,
      blocks: current.blocks.length > 1 ? current.blocks.filter((block) => block.id !== blockId) : [createTextBlock()],
    }));
  };

  const moveBlock = (blockId: string, direction: -1 | 1) => {
    setDraft((current) => {
      const index = current.blocks.findIndex((block) => block.id === blockId);
      const targetIndex = index + direction;
      if (index < 0 || targetIndex < 0 || targetIndex >= current.blocks.length) {
        return current;
      }

      const nextBlocks = [...current.blocks];
      const [movedBlock] = nextBlocks.splice(index, 1);
      nextBlocks.splice(targetIndex, 0, movedBlock);
      return { ...current, blocks: nextBlocks };
    });
  };

  const handleFileChange = (files: FileList | null) => {
    if (!files?.length) return;

    setDraft((current) => ({
      ...current,
      blocks: [...current.blocks, ...Array.from(files).map((file) => createBlockFromAttachment(createNoticeAttachment(file)))],
    }));
  };

  const openNoticeDetail = (notice: NoticeRecord) => {
    setIsNoticeMenuOpen(false);
    setSelectedNoticeId(notice.id);
    if (notice.isNew) {
      setNotices((current) => current.map((item) => (item.id === notice.id ? { ...item, isNew: false } : item)));
    }
  };

  const closeNoticeDetail = () => {
    setSelectedNoticeId(null);
    setIsNoticeMenuOpen(false);
  };

  const openEditNotice = () => {
    if (!selectedNotice || !isMaster) return;

    setEditingNoticeId(selectedNotice.id);
    setDraft(createDraftFromNotice(selectedNotice));
    setIsRegisterOpen(true);
    setIsNoticeMenuOpen(false);
  };

  const deleteNotice = () => {
    if (!selectedNotice || !isMaster) return;
    const shouldDelete = window.confirm('삭제하시겠습니까?');
    if (!shouldDelete) return;

    setNotices((current) => current.filter((notice) => notice.id !== selectedNotice.id));
    setSelectedNoticeId(null);
    setIsNoticeMenuOpen(false);
  };

  const saveNotice = () => {
    const title = draft.title.trim();
    const content = serializeNoticeBlocksToContent(draft.blocks).trim();
    if (!title || !content) return;

    const attachments = draft.blocks
      .filter((block) => block.kind === 'image' || block.kind === 'file')
      .map((block) => block.attachment)
      .filter((attachment): attachment is NoticeAttachment => Boolean(attachment));

    if (editingNoticeId) {
      setNotices((current) =>
        current.map((notice) =>
          notice.id === editingNoticeId
            ? {
                ...notice,
                title,
                category: draft.category,
                content,
                attachments,
                blocks: draft.blocks,
              }
            : notice,
        ),
      );
      setIsRegisterOpen(false);
      setEditingNoticeId(null);
      setSelectedNoticeId(editingNoticeId);
      setDraft({
        title: '',
        category: '공지',
        blocks: [createTextBlock()],
      });
      return;
    }

    const nextNotice: NoticeRecord = {
      id: createNoticeId('notice'),
      title,
      category: draft.category,
      content,
      attachments,
      blocks: draft.blocks,
      authorName: currentUser?.name ?? '관리자',
      authorRole: currentUser?.role ?? 'MASTER',
      createdAt: new Date().toISOString(),
      isNew: true,
    };

    setNotices((current) => [nextNotice, ...current]);
    setDraft({
      title: '',
      category: '공지',
      blocks: [createTextBlock()],
    });
    setIsRegisterOpen(false);
    setSelectedNoticeId(nextNotice.id);
  };

  return (
    <section className="notice-page" aria-label="공지사항">
      <div className="notice-page__hero">
        <div className="notice-page__hero-copy">
          <p className="notice-page__eyebrow">내부 공지사항</p>
          <h1 className="notice-page__title">공지사항</h1>
          <p className="notice-page__description">관리자 공지사항을 확인하고, MASTER 계정은 새 공지사항을 등록할 수 있습니다.</p>
        </div>

        <div className="notice-page__hero-actions">
          <div className="notice-page__summary">
            <article className="notice-page__summary-card">
              <span className="notice-page__summary-label">전체 공지</span>
              <strong className="notice-page__summary-value">{notices.length}</strong>
            </article>
            <article className="notice-page__summary-card">
              <span className="notice-page__summary-label">표시 중</span>
              <strong className="notice-page__summary-value">{sortedNotices.length}</strong>
            </article>
          </div>
          {isMaster ? (
              <button type="button" className="notice-page__register-button" onClick={openRegisterDialog}>
              공지사항 등록
            </button>
          ) : null}
        </div>
      </div>

      <div className="notice-page__filters" role="tablist" aria-label="공지사항 카테고리">
        {(['전체', ...NOTICE_CATEGORIES] as const).map((category) => (
          <button
            key={category}
            type="button"
            className={`notice-page__filter ${selectedCategory === category ? 'notice-page__filter--active' : ''}`}
            aria-selected={selectedCategory === category}
            role="tab"
            onClick={() => setSelectedCategory(category)}
          >
            {category}
          </button>
        ))}
      </div>

      <div className="notice-table-wrap" aria-label="공지사항 목록">
        {sortedNotices.length ? (
          <>
            <PaginationControls
              totalCount={sortedNotices.length}
              pageSize={noticePageSize}
              currentPage={noticeCurrentPage}
              pageCount={noticePageCount}
              startIndex={noticeStartIndex}
              endIndex={noticeEndIndex}
              hasPreviousPage={hasPreviousNoticePage}
              hasNextPage={hasNextNoticePage}
              onPageSizeChange={setNoticePageSize}
              onPreviousPage={goToPreviousNoticePage}
              onNextPage={goToNextNoticePage}
              label="공지사항 페이지네이션"
              className="notice-page__pagination"
            />
            <table className="notice-table">
              <colgroup>
                <col className="notice-table__col notice-table__col--category" />
                <col className="notice-table__col notice-table__col--title" />
                <col className="notice-table__col notice-table__col--author" />
                <col className="notice-table__col notice-table__col--date" />
                <col className="notice-table__col notice-table__col--attachment" />
              </colgroup>
              <thead>
                <tr>
                  <th scope="col">카테고리</th>
                  <th scope="col">제목</th>
                  <th scope="col">작성자</th>
                  <th scope="col">작성일</th>
                  <th scope="col">첨부</th>
                </tr>
              </thead>
              <tbody>
                {visibleNoticeRows.map((notice) => (
                  <tr
                    key={notice.id}
                    className={`notice-table__row ${notice.isNew ? 'notice-table__row--new' : ''}`}
                    role="button"
                    tabIndex={0}
                    onClick={() => openNoticeDetail(notice)}
                    onKeyDown={(event) => {
                      if (event.key === 'Enter' || event.key === ' ') {
                        event.preventDefault();
                        openNoticeDetail(notice);
                      }
                    }}
                  >
                    <td>
                      <div className="notice-table__category-cell">
                        <span className="notice-table__category">{notice.category}</span>
                        {notice.isNew ? <span className="notice-table__new-badge">N</span> : null}
                      </div>
                    </td>
                    <td>
                      <div className="notice-table__title-cell">
                        <strong>{notice.title}</strong>
                        <span>{extractNoticeExcerpt(notice.content)}</span>
                      </div>
                    </td>
                    <td>{notice.authorName}</td>
                    <td>{formatNoticeDate(notice.createdAt)}</td>
                    <td>{notice.attachments.length}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </>
        ) : (
          <div className="notice-page__empty">선택한 카테고리에 공지사항이 없습니다.</div>
        )}
      </div>

      {selectedNotice ? (
        <div
          className="notice-modal"
          role="presentation"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) {
              closeNoticeDetail();
            }
          }}
        >
          <article className="notice-modal__panel" role="dialog" aria-modal="true" aria-labelledby="notice-detail-title">
            <div className="notice-modal__header">
              <div className="notice-modal__header-copy">
                <div className="notice-modal__badge-row">
                  <span className="notice-modal__category">{selectedNotice.category}</span>
                  {selectedNotice.isNew ? <span className="notice-modal__new-badge">N</span> : null}
                </div>
                <h2 id="notice-detail-title" className="notice-modal__title">
                  {selectedNotice.title}
                </h2>
                <div className="notice-modal__meta">
                  <span>{selectedNotice.authorName}</span>
                  <span>{selectedNotice.authorRole}</span>
                  <span>{formatNoticeDate(selectedNotice.createdAt)}</span>
                  <span>첨부 {selectedNotice.attachments.length}</span>
                </div>
              </div>
              <div className="notice-modal__header-actions">
                {isMaster ? (
                  <div className="notice-modal__menu-wrap">
                    <button
                      type="button"
                      className="notice-modal__menu-button"
                      aria-label="공지사항 더보기"
                      aria-expanded={isNoticeMenuOpen}
                      onClick={() => setIsNoticeMenuOpen((current) => !current)}
                    >
                      ⋯
                    </button>
                    {isNoticeMenuOpen ? (
                      <div className="notice-modal__menu" role="menu" aria-label="공지사항 작업">
                        <button type="button" role="menuitem" className="notice-modal__menu-item" onClick={openEditNotice}>
                          수정
                        </button>
                        <button type="button" role="menuitem" className="notice-modal__menu-item notice-modal__menu-item--danger" onClick={deleteNotice}>
                          삭제
                        </button>
                      </div>
                    ) : null}
                  </div>
                ) : null}
                <button type="button" className="notice-modal__close" aria-label="공지사항 상세 닫기" onClick={closeNoticeDetail}>
                  ×
                </button>
              </div>
            </div>

            <div className="notice-modal__body">
              <div className="notice-modal__content notice-preview">
                {selectedNotice.blocks?.length ? renderNoticeBlocksPreview(selectedNotice.blocks) : renderNoticePreview(selectedNotice.content, selectedNotice.attachments)}
              </div>

              {selectedNotice.attachments.length ? (
                <div className="notice-modal__attachments">
                  <div className="notice-modal__section-title">첨부파일</div>
                  <div className="notice-modal__attachment-list">
                    {selectedNotice.attachments.map((attachment) => (
                      <div key={attachment.id} className="notice-modal__attachment-item">
                        <div className="notice-modal__attachment-copy">
                          <strong>{attachment.name}</strong>
                          <span>{attachment.sizeLabel}</span>
                        </div>
                        <a className="notice-modal__attachment-download" href={attachment.url} download={attachment.name}>
                          다운로드
                        </a>
                      </div>
                    ))}
                  </div>
                </div>
              ) : null}
            </div>
          </article>
        </div>
      ) : null}

      {isRegisterOpen ? (
        <div
          className="notice-dialog"
          role="presentation"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) {
              closeRegisterDialog();
            }
          }}
        >
          <div className="notice-dialog__panel" role="dialog" aria-modal="true" aria-labelledby="notice-register-title">
            <div className="notice-dialog__header">
              <div>
                <div className="notice-dialog__eyebrow">{editingNoticeId ? '공지 수정' : '공지 등록'}</div>
                <h2 id="notice-register-title" className="notice-dialog__title">
                  {editingNoticeId ? '공지사항 수정' : '공지사항 작성'}
                </h2>
              </div>
              <button type="button" className="notice-dialog__close" aria-label="공지사항 작성 닫기" onClick={closeRegisterDialog}>
                ×
              </button>
            </div>

            <div className="notice-dialog__body">
                <div className="notice-dialog__editor">
                  <label className="notice-dialog__field notice-dialog__field--wide">
                    <span className="notice-dialog__label">공지사항 제목</span>
                  <input
                    type="text"
                    value={draft.title}
                    onChange={(event) => updateDraft({ title: event.target.value })}
                    placeholder="제목을 입력하세요"
                  />
                </label>

                <div className="notice-dialog__field notice-dialog__field--wide">
                  <span className="notice-dialog__label">공지사항 카테고리</span>
                  <div className="notice-dialog__chip-group" role="radiogroup" aria-label="공지사항 카테고리">
                    {NOTICE_CATEGORIES.map((category) => {
                      const isSelected = draft.category === category;
                      return (
                        <button
                          key={category}
                          type="button"
                          role="radio"
                          aria-checked={isSelected}
                          className={`notice-dialog__chip ${isSelected ? 'notice-dialog__chip--active' : ''}`}
                          onClick={() => updateDraft({ category })}
                        >
                          {category}
                        </button>
                      );
                    })}
                  </div>
                </div>

                <div className="notice-dialog__field notice-dialog__field--wide">
                  <span className="notice-dialog__label">블록 편집</span>
                  <div className="notice-editor-toolbar" aria-label="에디터 도구">
                    <button type="button" className="notice-editor-toolbar__button" onClick={() => appendBlock(createTextBlock())}>
                      텍스트 블록 추가
                    </button>
                    <button type="button" className="notice-editor-toolbar__button" onClick={() => fileInputRef.current?.click()}>
                      이미지 / 파일 추가
                    </button>
                  </div>

                  <input
                    ref={fileInputRef}
                    type="file"
                    multiple
                    accept="image/*,.pdf,.doc,.docx,.ppt,.pptx,.xls,.xlsx,.hwp,.txt"
                    className="notice-file-input"
                    onChange={(event) => {
                      handleFileChange(event.target.files);
                      event.target.value = '';
                    }}
                  />

                  <div className="notice-editor__blocks" aria-label="에디터 입력 내용">
                    {draft.blocks.map((block, index) => (
                      <div key={block.id} className={`notice-editor__block notice-editor__block--${block.kind}`}>
                        <div className="notice-editor__block-header">
                          <span className="notice-editor__block-tag">{block.kind === 'text' ? '텍스트' : block.kind === 'image' ? '이미지' : '파일'}</span>
                          <div className="notice-editor__block-actions">
                            <button
                              type="button"
                              className="notice-editor__block-action"
                              onClick={() => moveBlock(block.id, -1)}
                              disabled={index === 0}
                            >
                              위로
                            </button>
                            <button
                              type="button"
                              className="notice-editor__block-action"
                              onClick={() => moveBlock(block.id, 1)}
                              disabled={index === draft.blocks.length - 1}
                            >
                              아래로
                            </button>
                            <button type="button" className="notice-editor__block-action notice-editor__block-action--danger" onClick={() => removeBlock(block.id)}>
                              삭제
                            </button>
                          </div>
                        </div>

                        {block.kind === 'text' ? (
                          <textarea
                            className="notice-editor__block-textarea"
                            value={block.text}
                            onChange={(event) => updateBlock(block.id, { text: event.target.value })}
                            placeholder="텍스트 블록을 입력하세요"
                          />
                        ) : block.attachment ? (
                          <div className="notice-editor__block-media">
                            {block.kind === 'image' || block.attachment.isImage ? (
                              <>
                                <img src={block.attachment.url} alt={block.attachment.name} style={{ width: `${block.width ?? block.attachment.width}px` }} />
                                <label className="notice-editor__block-range">
                                  <span>이미지 너비</span>
                                  <input
                                    type="range"
                                    min="160"
                                    max="960"
                                    step="10"
                                    value={block.width ?? block.attachment.width}
                                    onChange={(event) => updateBlock(block.id, { width: Number(event.target.value) })}
                                  />
                                </label>
                              </>
                            ) : (
                              <div className="notice-editor__block-file">
                                <strong>{block.attachment.name}</strong>
                                <span>{block.attachment.sizeLabel}</span>
                              </div>
                            )}
                          </div>
                        ) : null}
                      </div>
                    ))}
                  </div>
                </div>
              </div>

              <div className="notice-dialog__preview">
                <div className="notice-dialog__preview-head">
                  <span className="notice-dialog__label">미리보기</span>
                </div>
                <div className="notice-preview">
                  {renderNoticeBlocksPreview(draft.blocks)}
                </div>
              </div>
            </div>

            <div className="notice-dialog__actions">
              <button type="button" className="notice-dialog__button notice-dialog__button--secondary" onClick={closeRegisterDialog}>
                취소
              </button>
              <button type="button" className="notice-dialog__button notice-dialog__button--primary" onClick={saveNotice}>
                {editingNoticeId ? '저장' : '등록'}
              </button>
            </div>
          </div>
        </div>
      ) : null}
    </section>
  );
}

function extractNoticeExcerpt(content: string) {
  return content
    .replace(/^#{1,3}\s+/gm, '')
    .replace(/!\[[^\]]*\]\(attachment:[^)]+\)/g, '')
    .replace(/\[file:[^\]]+\]\(attachment:[^)]+\)/g, '')
    .replace(/\n+/g, ' ')
    .trim()
    .slice(0, 120);
}

function formatNoticeDate(value: string) {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return value;

  const year = date.getFullYear();
  const month = `${date.getMonth() + 1}`.padStart(2, '0');
  const day = `${date.getDate()}`.padStart(2, '0');
  return `${year}.${month}.${day}`;
}

function formatFileSize(bytes: number) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function renderNoticePreview(content: string, attachments: NoticeAttachment[]) {
  const attachmentMap = new Map(attachments.map((attachment) => [attachment.id, attachment]));
  const lines = content.split('\n');

  return (
    <div className="notice-preview__content">
      {lines.map((line, index) => {
        const heading3 = line.match(/^###\s+(.*)$/);
        if (heading3) {
          return (
            <h3 key={`${index}-${line}`} className="notice-preview__heading notice-preview__heading--h3">
              {heading3[1]}
            </h3>
          );
        }

        const heading2 = line.match(/^##\s+(.*)$/);
        if (heading2) {
          return (
            <h2 key={`${index}-${line}`} className="notice-preview__heading notice-preview__heading--h2">
              {heading2[1]}
            </h2>
          );
        }

        const heading1 = line.match(/^#\s+(.*)$/);
        if (heading1) {
          return (
            <h1 key={`${index}-${line}`} className="notice-preview__heading notice-preview__heading--h1">
              {heading1[1]}
            </h1>
          );
        }

        const bullet = line.match(/^-+\s+(.*)$/);
        if (bullet) {
          return (
            <div key={`${index}-${line}`} className="notice-preview__bullet">
              <span aria-hidden="true">•</span>
              <span>{bullet[1]}</span>
            </div>
          );
        }

        const numbered = line.match(/^(\d+)\.\s+(.*)$/);
        if (numbered) {
          return (
            <div key={`${index}-${line}`} className="notice-preview__numbered">
              <span aria-hidden="true">{`${numbered[1]}.`}</span>
              <span>{numbered[2]}</span>
            </div>
          );
        }

        const imageMatch = line.match(/!\[([^\]]*)\]\(attachment:([^)]+)\)/);
        if (imageMatch) {
          const attachment = attachmentMap.get(imageMatch[2]);
          if (!attachment) return null;

          return (
            <figure key={`${index}-${line}`} className="notice-preview__figure">
              <img src={attachment.url} alt={imageMatch[1] || attachment.name} style={{ width: `${attachment.width}px` }} />
              <figcaption>{attachment.name}</figcaption>
            </figure>
          );
        }

        const fileMatch = line.match(/^\[file:([^\]]+)\]\(attachment:([^)]+)\)$/);
        if (fileMatch) {
          const attachment = attachmentMap.get(fileMatch[2]);
          if (!attachment) return null;

          return (
            <div key={`${index}-${line}`} className="notice-preview__file">
              <div className="notice-preview__file-copy">
                <strong>{fileMatch[1] || attachment.name}</strong>
                <span>{attachment.sizeLabel}</span>
              </div>
            </div>
          );
        }

        if (!line.trim()) {
          return <div key={`${index}-${line}`} className="notice-preview__spacer" aria-hidden="true" />;
        }

        return (
          <p key={`${index}-${line}`} className="notice-preview__paragraph">
            {line}
          </p>
        );
      })}
    </div>
  );
}

import { useEffect, useMemo, useRef, useState } from 'react';

import { PaginationControls } from './PaginationControls';
import { useInfiniteScroll } from '../hooks/useInfiniteScroll';
import { getSupabaseClient, isSupabaseConfigured } from '../lib/supabase';

type FeedbackAttachment = {
  id: string;
  name: string;
  type: string;
  url: string;
  sizeLabel: string;
  width: number;
  isImage: boolean;
};

type FeedbackBlock = {
  id: string;
  kind: 'text' | 'image' | 'file';
  text: string;
  attachment?: FeedbackAttachment;
  width?: number;
};

type FeedbackRecord = {
  id: string;
  created_at: string;
  content: string;
  author: string;
  handled: boolean;
  attachments: FeedbackAttachment[];
  blocks?: FeedbackBlock[];
};

type FeedbackDbRow = {
  id: string;
  created_at: string;
  content: string;
  author: string;
  handled: boolean;
  attachments?: unknown;
};

type FeedbackDraft = {
  blocks: FeedbackBlock[];
};

const STORAGE_KEY = 'crm-feedbacks-v1';

const INITIAL_FEEDBACKS: FeedbackRecord[] = [
  {
    id: 'feedback-1',
    created_at: '2026-07-03T02:10:00.000Z',
    content: '대시보드 상단에서 필터 초기화 버튼이 더 잘 보이면 좋겠습니다.',
    author: '오민진',
    handled: false,
    attachments: [],
  },
  {
    id: 'feedback-2',
    created_at: '2026-07-02T08:25:00.000Z',
    content: '회원 상세 화면에서 복사 완료 토스트의 표시 시간이 조금 더 길었으면 합니다.',
    author: '김하늘',
    handled: true,
    attachments: [],
  },
];

function createFeedbackId(prefix: string) {
  return typeof crypto !== 'undefined' && 'randomUUID' in crypto ? crypto.randomUUID() : `${prefix}-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

function formatDateLabel(value: string) {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return '-';
  return new Intl.DateTimeFormat('ko-KR', {
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
  }).format(date);
}

function formatFileSize(size: number) {
  if (size < 1024) return `${size}B`;
  const kb = size / 1024;
  if (kb < 1024) return `${kb.toFixed(1)}KB`;
  return `${(kb / 1024).toFixed(1)}MB`;
}

function createTextBlock(text = ''): FeedbackBlock {
  return {
    id: createFeedbackId('feedback-block'),
    kind: 'text',
    text,
  };
}

function normalizeFeedbackAttachments(value: unknown): FeedbackAttachment[] {
  if (!Array.isArray(value)) return [];

  return value
    .map((item) => {
      if (!item || typeof item !== 'object') return null;
      const record = item as Partial<FeedbackAttachment>;
      const url = typeof record.url === 'string' ? record.url : '';
      const name = typeof record.name === 'string' ? record.name : '';
      if (!url || !name) return null;

      return {
        id: typeof record.id === 'string' ? record.id : createFeedbackId('feedback-attachment'),
        name,
        type: typeof record.type === 'string' ? record.type : '',
        url,
        sizeLabel: typeof record.sizeLabel === 'string' ? record.sizeLabel : '',
        width: typeof record.width === 'number' ? record.width : 320,
        isImage: Boolean(record.isImage),
      };
    })
    .filter((item): item is FeedbackAttachment => Boolean(item));
}

function createBlockFromAttachment(attachment: FeedbackAttachment): FeedbackBlock {
  return {
    id: createFeedbackId('feedback-block'),
    kind: attachment.isImage ? 'image' : 'file',
    text: '',
    attachment,
    width: attachment.isImage ? attachment.width : undefined,
  };
}

function createAttachmentFromFile(file: File): Promise<FeedbackAttachment> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      resolve({
        id: createFeedbackId('feedback-attachment'),
        name: file.name,
        type: file.type,
        url: typeof reader.result === 'string' ? reader.result : '',
        sizeLabel: formatFileSize(file.size),
        width: 320,
        isImage: file.type.startsWith('image/'),
      });
    };
    reader.onerror = () => reject(new Error('파일을 읽지 못했습니다.'));
    reader.readAsDataURL(file);
  });
}

function normalizeFeedbackBlock(block: FeedbackBlock): FeedbackBlock {
  if (block.kind === 'text') {
    return {
      id: block.id || createFeedbackId('feedback-block'),
      kind: 'text',
      text: block.text ?? '',
    };
  }

  if (!block.attachment) {
    return createTextBlock();
  }

  return {
    id: block.id || createFeedbackId('feedback-block'),
    kind: block.kind,
    text: '',
    attachment: block.attachment,
    width: block.kind === 'image' ? block.width ?? block.attachment.width : undefined,
  };
}

function hydrateFeedbackBlocks(content: string, existingBlocks?: FeedbackBlock[]) {
  if (Array.isArray(existingBlocks) && existingBlocks.length) {
    return existingBlocks.map((block) => normalizeFeedbackBlock(block));
  }

  const lines = content.split('\n');
  const blocks: FeedbackBlock[] = [];
  const textBuffer: string[] = [];

  const flushTextBuffer = () => {
    if (!textBuffer.length) return;
    blocks.push(createTextBlock(textBuffer.join('\n')));
    textBuffer.length = 0;
  };

  lines.forEach((line) => {
    const imageMatch = line.match(/!\[([^\]]*)\]\((data:[^)]+)\)/);
    if (imageMatch) {
      flushTextBuffer();
      blocks.push({
        id: createFeedbackId('feedback-block'),
        kind: 'image',
        text: '',
        attachment: {
          id: createFeedbackId('feedback-attachment'),
          name: imageMatch[1] || '이미지',
          type: 'image',
          url: imageMatch[2],
          sizeLabel: '이미지',
          width: 320,
          isImage: true,
        },
        width: 320,
      });
      return;
    }

    const fileMatch = line.match(/^\[file:([^\]]+)\]\((data:[^)]+)\)$/);
    if (fileMatch) {
      flushTextBuffer();
      blocks.push({
        id: createFeedbackId('feedback-block'),
        kind: 'file',
        text: '',
        attachment: {
          id: createFeedbackId('feedback-attachment'),
          name: fileMatch[1],
          type: 'file',
          url: fileMatch[2],
          sizeLabel: '첨부파일',
          width: 320,
          isImage: false,
        },
      });
      return;
    }

    if (!line.trim()) {
      flushTextBuffer();
      return;
    }

    textBuffer.push(line);
  });

  flushTextBuffer();
  return blocks.length ? blocks : [createTextBlock()];
}

function hydrateFeedbackBlocksFromContentAndAttachments(content: string, attachments: FeedbackAttachment[]) {
  const textBlocks = hydrateFeedbackBlocks(content);
  if (!attachments.length) return textBlocks;

  return [...textBlocks, ...attachments.map((attachment) => createBlockFromAttachment(attachment))];
}

function serializeFeedbackBlocks(blocks: FeedbackBlock[]) {
  return blocks
    .map((block) => {
      if (block.kind === 'text') return block.text.trim();
      if (!block.attachment) return '';
      if (block.kind === 'image' || block.attachment.isImage) {
        return `![${block.attachment.name}](${block.attachment.url})`;
      }
      return `[file:${block.attachment.name}](${block.attachment.url})`;
    })
    .filter(Boolean)
    .join('\n\n');
}

function extractFeedbackExcerpt(content: string) {
  const cleaned = content
    .replace(/!\[[^\]]*\]\((?:data:[^)]+)\)/g, '')
    .replace(/^\[file:[^\]]+\]\((?:data:[^)]+)\)$/gm, '')
    .replace(/\n{2,}/g, ' ')
    .trim();

  return cleaned || '내용 미리보기 없음';
}

function renderFeedbackBlocksPreview(blocks: FeedbackBlock[]) {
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

function loadStoredFeedbacks() {
  if (typeof window === 'undefined') return INITIAL_FEEDBACKS;

  const storedValue = window.sessionStorage.getItem(STORAGE_KEY);
  if (!storedValue) return INITIAL_FEEDBACKS;

  try {
    const parsed = JSON.parse(storedValue) as FeedbackRecord[];
    if (!Array.isArray(parsed)) return INITIAL_FEEDBACKS;
    return parsed.map((feedback) => ({
      ...feedback,
      handled: Boolean(feedback.handled),
      attachments: normalizeFeedbackAttachments(feedback.attachments),
      blocks: hydrateFeedbackBlocksFromContentAndAttachments(feedback.content ?? '', normalizeFeedbackAttachments(feedback.attachments)),
    }));
  } catch {
    return INITIAL_FEEDBACKS;
  }
}

export function FeedbackManagementPage({
  currentUser,
  onShowToast,
}: {
  currentUser?: {
    id: string;
    name: string;
    role: string;
    brand: string | null;
    organization: string | null;
  } | null;
  onShowToast?: (message: string, tone?: 'success' | 'error') => void;
}) {
  const [feedbacks, setFeedbacks] = useState<FeedbackRecord[]>([]);
  const [selectedFeedbackId, setSelectedFeedbackId] = useState<string | null>(null);
  const [isRegisterOpen, setIsRegisterOpen] = useState(false);
  const [draft, setDraft] = useState<FeedbackDraft>({ blocks: [createTextBlock()] });
  const [feedbackDialogError, setFeedbackDialogError] = useState<string | null>(null);
  const [isSubmitting, setIsSubmitting] = useState(false);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const authorName = currentUser?.name ?? '관리자';

  const sortedFeedbacks = useMemo(
    () => [...feedbacks].sort((left, right) => new Date(right.created_at).getTime() - new Date(left.created_at).getTime()),
    [feedbacks],
  );

  const {
    visibleItems: visibleFeedbackRows,
    pageSize: feedbackPageSize,
    setPageSize: setFeedbackPageSize,
    currentPage: feedbackCurrentPage,
    pageCount: feedbackPageCount,
    startIndex: feedbackStartIndex,
    endIndex: feedbackEndIndex,
    hasPreviousPage: hasPreviousFeedbackPage,
    hasNextPage: hasNextFeedbackPage,
    goToPreviousPage: goToPreviousFeedbackPage,
    goToNextPage: goToNextFeedbackPage,
  } = useInfiniteScroll(sortedFeedbacks, {
    initialCount: 20,
    step: 20,
    resetKey: sortedFeedbacks.map((item) => item.id).join(','),
  });

  const selectedFeedback = useMemo(
    () => feedbacks.find((feedback) => feedback.id === selectedFeedbackId) ?? null,
    [feedbacks, selectedFeedbackId],
  );

  useEffect(() => {
    if (typeof window === 'undefined' || isSupabaseConfigured) return;
    window.sessionStorage.setItem(STORAGE_KEY, JSON.stringify(feedbacks));
  }, [feedbacks]);

  useEffect(() => {
    let cancelled = false;

    const load = async () => {
      if (!isSupabaseConfigured) return;

      try {
        const client = getSupabaseClient();
        const feedbackTable = client.from('feedbacks') as any;
        const { data, error } = await feedbackTable.select('*').order('created_at', { ascending: false });
        if (error) throw error;
        if (cancelled) return;

        const rows = (data ?? []) as FeedbackDbRow[];
        setFeedbacks(
          rows.map((row) => {
            const attachments = normalizeFeedbackAttachments(row.attachments);
            return {
              id: row.id,
              created_at: row.created_at,
              content: row.content,
              author: row.author,
              handled: Boolean(row.handled),
              attachments,
              blocks: hydrateFeedbackBlocksFromContentAndAttachments(row.content, attachments),
            };
          }),
        );
      } catch {
        if (cancelled) return;
        setFeedbacks([]);
      }
    };

    void load();

    return () => {
      cancelled = true;
    };
  }, []);

  const openRegisterDialog = () => {
    setDraft({ blocks: [createTextBlock()] });
    setFeedbackDialogError(null);
    setIsRegisterOpen(true);
  };

  const closeRegisterDialog = () => {
    setIsRegisterOpen(false);
    setFeedbackDialogError(null);
    setDraft({ blocks: [createTextBlock()] });
  };

  const updateBlock = (blockId: string, patch: Partial<FeedbackBlock>) => {
    setDraft((current) => ({
      ...current,
      blocks: current.blocks.map((block) => (block.id === blockId ? { ...block, ...patch } : block)),
    }));
  };

  const appendBlock = (block: FeedbackBlock) => {
    setDraft((current) => ({ ...current, blocks: [...current.blocks, block] }));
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
      const nextIndex = index + direction;
      if (index < 0 || nextIndex < 0 || nextIndex >= current.blocks.length) {
        return current;
      }

      const nextBlocks = [...current.blocks];
      const [movedBlock] = nextBlocks.splice(index, 1);
      nextBlocks.splice(nextIndex, 0, movedBlock);
      return { ...current, blocks: nextBlocks };
    });
  };

  const handleFileChange = async (files: FileList | null) => {
    if (!files?.length) return;
    const attachments = await Promise.all(Array.from(files).map((file) => createAttachmentFromFile(file)));
    setDraft((current) => ({
      ...current,
      blocks: [...current.blocks, ...attachments.map((attachment) => createBlockFromAttachment(attachment))],
    }));
  };

  const saveFeedback = async () => {
    const content = draft.blocks
      .filter((block) => block.kind === 'text')
      .map((block) => block.text.trim())
      .filter(Boolean)
      .join('\n\n');
    const attachments = draft.blocks
      .filter((block) => block.kind === 'image' || block.kind === 'file')
      .map((block) => block.attachment)
      .filter((attachment): attachment is FeedbackAttachment => Boolean(attachment));
    if (!content) {
      setFeedbackDialogError('건의사항 내용을 입력해 주세요.');
      return;
    }

    setIsSubmitting(true);
    setFeedbackDialogError(null);

    try {
      const payload = {
        content,
        author: authorName,
        handled: false,
        attachments,
      };

      const client = isSupabaseConfigured ? getSupabaseClient() : null;
      if (client) {
        const feedbackTable = client.from('feedbacks') as any;
        const { data, error } = await feedbackTable.insert(payload).select('*').single();
        if (error || !data) throw error ?? new Error('건의사항 등록에 실패했습니다.');
        const inserted = data as unknown as FeedbackRecord;
        const insertedAttachments = normalizeFeedbackAttachments((inserted as FeedbackDbRow).attachments ?? attachments);

        setFeedbacks((current) => [
          {
            id: inserted.id,
            created_at: inserted.created_at,
            content: inserted.content,
            author: inserted.author,
            handled: inserted.handled,
            attachments: insertedAttachments,
            blocks: hydrateFeedbackBlocksFromContentAndAttachments(inserted.content, insertedAttachments),
          },
          ...current,
        ]);
        setSelectedFeedbackId(inserted.id);
      } else {
        const nextFeedback: FeedbackRecord = {
          id: createFeedbackId('feedback'),
          created_at: new Date().toISOString(),
          content,
          author: authorName,
          handled: false,
          attachments,
          blocks: hydrateFeedbackBlocksFromContentAndAttachments(content, attachments),
        };
        setFeedbacks((current) => [nextFeedback, ...current]);
        setSelectedFeedbackId(nextFeedback.id);
      }

      closeRegisterDialog();
      onShowToast?.('등록되었습니다.', 'success');
    } catch (error) {
      setFeedbackDialogError(error instanceof Error ? error.message : '건의사항 등록에 실패했습니다.');
      onShowToast?.('건의사항 등록에 실패했습니다.', 'error');
    } finally {
      setIsSubmitting(false);
    }
  };

  const updateHandled = async (feedbackId: string, nextHandled: boolean) => {
    if (!currentUser || currentUser.role !== 'MASTER') return;

    const previous = feedbacks.find((item) => item.id === feedbackId) ?? null;
    setFeedbacks((current) => current.map((item) => (item.id === feedbackId ? { ...item, handled: nextHandled } : item)));

    if (!isSupabaseConfigured) return;

    try {
      const client = getSupabaseClient();
      const feedbackTable = client.from('feedbacks') as any;
      const { error } = await feedbackTable.update({ handled: nextHandled }).eq('id', feedbackId);
      if (error) throw error;
    } catch {
      if (previous) {
        setFeedbacks((current) => current.map((item) => (item.id === feedbackId ? previous : item)));
      }
      onShowToast?.('상태 변경에 실패했습니다.', 'error');
    }
  };

  return (
    <section className="notice-page feedback-page" aria-label="건의사항">
      <div className="notice-page__hero">
        <div className="notice-page__hero-copy">
          <p className="notice-page__eyebrow">의견 접수</p>
          <h1 className="notice-page__title">건의사항</h1>
          <p className="notice-page__description">현업에서 필요한 개선점을 등록하고, 해결 여부를 한 눈에 확인할 수 있습니다.</p>
        </div>

        <div className="notice-page__hero-actions">
          <div className="notice-page__summary">
            <article className="notice-page__summary-card">
              <span className="notice-page__summary-label">전체 건의</span>
              <strong className="notice-page__summary-value">{feedbacks.length}</strong>
            </article>
            <article className="notice-page__summary-card">
              <span className="notice-page__summary-label">미해결</span>
              <strong className="notice-page__summary-value">{feedbacks.filter((feedback) => !feedback.handled).length}</strong>
            </article>
          </div>
          <button type="button" className="notice-page__register-button" onClick={openRegisterDialog}>
            건의사항 등록
          </button>
        </div>
      </div>

      <div className="notice-table-wrap" aria-label="건의사항 목록">
        {sortedFeedbacks.length ? (
          <>
            <PaginationControls
              totalCount={sortedFeedbacks.length}
              pageSize={feedbackPageSize}
              currentPage={feedbackCurrentPage}
              pageCount={feedbackPageCount}
              startIndex={feedbackStartIndex}
              endIndex={feedbackEndIndex}
              hasPreviousPage={hasPreviousFeedbackPage}
              hasNextPage={hasNextFeedbackPage}
              onPageSizeChange={setFeedbackPageSize}
              onPreviousPage={goToPreviousFeedbackPage}
              onNextPage={goToNextFeedbackPage}
              label="건의사항 페이지네이션"
              className="notice-page__pagination"
            />
            <table className="notice-table">
              <colgroup>
                <col className="notice-table__col notice-table__col--date" />
                <col className="notice-table__col notice-table__col--author" />
                <col className="notice-table__col notice-table__col--title" />
                <col className="notice-table__col notice-table__col--attachment" />
              </colgroup>
              <thead>
                <tr>
                  <th scope="col">등록일자</th>
                  <th scope="col">등록자</th>
                  <th scope="col">내용</th>
                  <th scope="col">해결 여부</th>
                </tr>
              </thead>
              <tbody>
                {visibleFeedbackRows.map((feedback) => (
                  <tr
                    key={feedback.id}
                    role="button"
                    tabIndex={0}
                    onClick={() => setSelectedFeedbackId(feedback.id)}
                    onKeyDown={(event) => {
                      if (event.key === 'Enter' || event.key === ' ') {
                        event.preventDefault();
                        setSelectedFeedbackId(feedback.id);
                      }
                    }}
                  >
                    <td>{formatDateLabel(feedback.created_at)}</td>
                    <td>{feedback.author}</td>
                    <td>
                      <div className="notice-table__title-cell">
                        <strong>{extractFeedbackExcerpt(feedback.content)}</strong>
                        <span>{feedback.content}</span>
                      </div>
                    </td>
                    <td>
                      {currentUser?.role === 'MASTER' ? (
                        <button
                          type="button"
                          className={`notice-page__handled-switch ${feedback.handled ? 'notice-page__handled-switch--on' : ''}`}
                          aria-pressed={feedback.handled}
                          onClick={(event) => {
                            event.stopPropagation();
                            void updateHandled(feedback.id, !feedback.handled);
                          }}
                        >
                          <span className="notice-page__handled-switch-label">{feedback.handled ? '해결' : '미해결'}</span>
                        </button>
                      ) : (
                        <span className={`notice-table__category ${feedback.handled ? 'notice-table__category--done' : ''}`}>
                          {feedback.handled ? '해결' : '미해결'}
                        </span>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </>
        ) : (
          <div className="notice-page__empty">등록된 건의사항이 없습니다.</div>
        )}
      </div>

      {selectedFeedback ? (
        <div
          className="notice-modal"
          role="presentation"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) {
              setSelectedFeedbackId(null);
            }
          }}
        >
          <article className="notice-modal__panel" role="dialog" aria-modal="true" aria-labelledby="feedback-detail-title">
            <div className="notice-modal__header">
              <div className="notice-modal__header-copy">
                <div className="notice-modal__badge-row">
                  <span className="notice-modal__category">{selectedFeedback.handled ? '해결' : '미해결'}</span>
                </div>
                <h2 id="feedback-detail-title" className="notice-modal__title">
                  건의사항 상세
                </h2>
                <div className="notice-modal__meta">
                  <span>{selectedFeedback.author}</span>
                  <span>{formatDateLabel(selectedFeedback.created_at)}</span>
                </div>
              </div>
              <button type="button" className="notice-modal__close" aria-label="건의사항 상세 닫기" onClick={() => setSelectedFeedbackId(null)}>
                ×
              </button>
            </div>

            <div className="notice-modal__body">
              <div className="notice-modal__content notice-preview">
                {selectedFeedback.blocks?.length
                  ? renderFeedbackBlocksPreview(selectedFeedback.blocks)
                  : renderFeedbackBlocksPreview(hydrateFeedbackBlocksFromContentAndAttachments(selectedFeedback.content, selectedFeedback.attachments))}
              </div>
              {selectedFeedback.attachments.length ? (
                <div className="notice-modal__attachments">
                  <div className="notice-modal__section-title">첨부파일</div>
                  <div className="notice-modal__attachment-list">
                    {selectedFeedback.attachments.map((attachment) => (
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
          <div className="notice-dialog__panel" role="dialog" aria-modal="true" aria-labelledby="feedback-register-title">
            <div className="notice-dialog__header">
              <div>
                <div className="notice-dialog__eyebrow">건의사항 등록</div>
                <h2 id="feedback-register-title" className="notice-dialog__title">
                  건의사항 작성
                </h2>
              </div>
              <button type="button" className="notice-dialog__close" aria-label="건의사항 작성 닫기" onClick={closeRegisterDialog}>
                ×
              </button>
            </div>

            <div className="notice-dialog__body">
              <div className="notice-dialog__editor">
                <div className="notice-dialog__field notice-dialog__field--wide">
                  <span className="notice-dialog__label">내용</span>
                  <div className="notice-editor-toolbar" aria-label="에디터 도구">
                    <button type="button" className="notice-editor-toolbar__button" onClick={() => appendBlock(createTextBlock())}>
                      텍스트 블록 추가
                    </button>
                    <button type="button" className="notice-editor-toolbar__button" onClick={() => fileInputRef.current?.click()}>
                      이미지 추가
                    </button>
                  </div>

                  <input
                    ref={fileInputRef}
                    type="file"
                    multiple
                    accept="image/*"
                    className="notice-file-input"
                    onChange={(event) => {
                      void handleFileChange(event.target.files);
                      event.target.value = '';
                    }}
                  />

                  <div className="notice-editor__blocks" aria-label="에디터 입력 내용">
                    {draft.blocks.map((block, index) => (
                      <div key={block.id} className={`notice-editor__block notice-editor__block--${block.kind}`}>
                        <div className="notice-editor__block-header">
                          <span className="notice-editor__block-tag">{block.kind === 'text' ? '텍스트' : block.kind === 'image' ? '이미지' : '파일'}</span>
                          <div className="notice-editor__block-actions">
                            <button type="button" className="notice-editor__block-action" onClick={() => moveBlock(block.id, -1)} disabled={index === 0}>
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
                            placeholder="건의사항 내용을 입력하세요"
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

                {feedbackDialogError ? <div className="notice-dialog__error">{feedbackDialogError}</div> : null}
              </div>

                <div className="notice-dialog__preview">
                  <div className="notice-dialog__preview-head">
                    <span className="notice-dialog__label">미리보기</span>
                  </div>
                  <div className="notice-preview">{renderFeedbackBlocksPreview(draft.blocks)}</div>
                </div>
            </div>

            <div className="notice-dialog__actions">
              <button type="button" className="notice-dialog__button notice-dialog__button--secondary" onClick={closeRegisterDialog} disabled={isSubmitting}>
                취소
              </button>
              <button type="button" className="notice-dialog__button notice-dialog__button--primary" onClick={saveFeedback} disabled={isSubmitting}>
                {isSubmitting ? '등록 중...' : '등록하기'}
              </button>
            </div>
          </div>
        </div>
      ) : null}
    </section>
  );
}

import { createPortal } from 'react-dom';
import { useEffect, useMemo, useState } from 'react';

import { DropdownSelect } from './DropdownSelect';
import { getSupabaseClient, isSupabaseConfigured } from '../lib/supabase';

type CurrentUserLike = {
  name?: string | null;
  organization?: string | null;
};

type FaqCategoryRecord = {
  id: string;
  brand: string;
  name: string;
  type: string | null;
  sort_order: number | null;
  faq_id: string | null;
  created_at?: string | null;
  updated_at?: string | null;
  author_name?: string | null;
  author_team?: string | null;
};

type FaqItemRecord = {
  id: string;
  order: number;
  question: string;
  answer: string;
  category_id: string;
  is_hidden: boolean;
  updated_at?: string;
  author_name?: string;
  author_team?: string;
};

type FaqAnswerBlock = {
  id: string;
  text: string;
};

type FaqRow = FaqItemRecord & {
  categoryName: string;
  categoryOrder: number;
};

type FaqManagementPageProps = {
  workspace: '스팩' | '인사';
  currentUser: CurrentUserLike | null;
  onShowToast?: (message: string) => void;
};

type FaqDialogState =
  | { mode: 'add' }
  | { mode: 'edit'; itemId: string }
  | { mode: 'duplicate'; itemId: string }
  | null;

type CategoryDialogState = {
  open: boolean;
  editCategoryId?: string | null;
};

type CategoryDeleteState = {
  id: string;
  name: string;
} | null;

type FaqDeleteState = {
  id: string;
  question: string;
} | null;

const createId = (prefix: string) => `${prefix}-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
const createUuid = () =>
  (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
    ? crypto.randomUUID()
    : `${Date.now()}-${Math.random().toString(36).slice(2, 10)}`);
const createAnswerBlock = (text = ''): FaqAnswerBlock => ({ id: createUuid(), text });

const MOCK_MAIN_FAQ_ID = 'mock-main-faq';
const MOCK_CATEGORIES: FaqCategoryRecord[] = [
  { id: 'faq-cat-1', brand: 'SNIPERFACTORY', name: '프로그램 안내', type: 'main', sort_order: 1, faq_id: MOCK_MAIN_FAQ_ID },
  { id: 'faq-cat-2', brand: 'SNIPERFACTORY', name: '참여 자격', type: 'main', sort_order: 2, faq_id: MOCK_MAIN_FAQ_ID },
  { id: 'faq-cat-3', brand: 'SNIPERFACTORY', name: '지원 및 수당', type: 'main', sort_order: 3, faq_id: MOCK_MAIN_FAQ_ID },
  { id: 'faq-cat-4', brand: 'INSIDEOUT', name: '기업 안내', type: 'main', sort_order: 1, faq_id: MOCK_MAIN_FAQ_ID },
];

const MOCK_ITEMS: FaqItemRecord[] = [
  {
    id: 'faq-item-1',
    order: 1,
    question: '일경험 프로그램 참여 기간 동안 근로자로 간주되나요?',
    answer:
      '<p>아닙니다. 일경험 참여청년은 근로기준법상 근로자와 구별되는 <strong>수련생 신분</strong>입니다.</p><p>근로자가 아니기 때문에 기업과 근로계약을 체결하지 않으며 고용보험 등 4대보험에 가입되지 않습니다.</p>',
    category_id: 'faq-cat-2',
    is_hidden: false,
    updated_at: '2026-03-30T04:52:10.911Z',
    author_name: '이지훈',
    author_team: '교육마케팅팀',
  },
  {
    id: 'faq-item-2',
    order: 1,
    question: '모든 교육이 무료로 진행되는 게 맞나요?',
    answer:
      '<p>네 맞습니다. 과정 내에서 진행되는 모든 교육 및 인턴십은 무료로 진행됩니다.</p><p>교육에 대한 비용은 운영기관에서 부담합니다. 단, 교통비와 식대는 본인 부담입니다.</p>',
    category_id: 'faq-cat-3',
    is_hidden: false,
    updated_at: '2026-03-30T04:52:10.911Z',
    author_name: '이지훈',
    author_team: '교육마케팅팀',
  },
  {
    id: 'faq-item-3',
    order: 2,
    question: '온라인으로 참여가 가능한가요?',
    answer:
      '<p>[사전직무교육]</p><ul><li>서울권에서 진행되므로 비수도권 거주자에 한해 온라인 참여가 가능합니다.</li><li>일부 인원은 거리 기준에 따라 온라인 참여가 가능합니다.</li></ul><p>[인턴기간] 인턴 기간은 예외 없이 오프라인 근무가 필수입니다.</p>',
    category_id: 'faq-cat-2',
    is_hidden: false,
    updated_at: '2026-03-30T07:00:39.728Z',
    author_name: '이지훈',
    author_team: '교육마케팅팀',
  },
];

const stripHtml = (value: string) =>
  value
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

const formatUpdatedAt = (value?: string | null) => {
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

const getSnippet = (answer: string) => {
  const text = stripHtml(answer);
  return text.length > 72 ? `${text.slice(0, 72)}...` : text || '-';
};

const escapeHtml = (value: string) =>
  value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');

const htmlToPlainText = (value: string) =>
  value
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/p>\s*<p>/gi, '\n\n')
    .replace(/<\/?(p|div|span|strong|b|u|em|i|h1|h2|h3|h4|h5|h6|ul|ol|li)[^>]*>/gi, '')
    .replace(/&nbsp;/gi, ' ')
    .replace(/\r\n/g, '\n')
    .trim();

const splitAnswerBlocks = (value: string) => {
  const normalized = htmlToPlainText(value);
  const parts = normalized
    .split(/\n{2,}/)
    .map((part) => part.trim())
    .filter(Boolean);
  return parts.length ? parts.map((part) => createAnswerBlock(part)) : [createAnswerBlock('')];
};

const serializeAnswerBlocks = (blocks: FaqAnswerBlock[]) =>
  blocks
    .map((block) => block.text.trim())
    .filter(Boolean)
    .map((text) => `<p>${escapeHtml(text).replace(/\n/g, '<br />')}</p>`)
    .join('') || '<p><br /></p>';

const getPersonLabel = (value?: string | null) => value?.trim() || '-';

export function FaqManagementPage({ workspace, currentUser, onShowToast }: FaqManagementPageProps) {
  const brand = getBrandValue(workspace);
  const [faqRows, setFaqRows] = useState<FaqItemRecord[]>(MOCK_ITEMS.filter((item) => item.question));
  const [categories, setCategories] = useState<FaqCategoryRecord[]>(MOCK_CATEGORIES.filter((category) => category.brand === brand));
  const [mainFaqId, setMainFaqId] = useState<string>(MOCK_MAIN_FAQ_ID);
  const [isLoading, setIsLoading] = useState(true);
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedCategoryIds, setSelectedCategoryIds] = useState<string[]>([]);
  const [dialogState, setDialogState] = useState<FaqDialogState>(null);
  const [categoryDialogState, setCategoryDialogState] = useState<CategoryDialogState>({ open: false });
  const [answerBlocks, setAnswerBlocks] = useState<FaqAnswerBlock[]>([createAnswerBlock('')]);
  const [questionDraft, setQuestionDraft] = useState('');
  const [categoryDraftId, setCategoryDraftId] = useState<string>('');
  const [isHiddenDraft, setIsHiddenDraft] = useState(false);
  const [actionMenuId, setActionMenuId] = useState<string | null>(null);
  const [draggingItemId, setDraggingItemId] = useState<string | null>(null);
  const [categoryNameDraft, setCategoryNameDraft] = useState('');
  const [categoryDrafts, setCategoryDrafts] = useState<FaqCategoryRecord[]>([]);
  const [pendingCategoryDelete, setPendingCategoryDelete] = useState<CategoryDeleteState>(null);
  const [pendingFaqDelete, setPendingFaqDelete] = useState<FaqDeleteState>(null);
  const [draggingCategoryId, setDraggingCategoryId] = useState<string | null>(null);

  const categoryOptions = useMemo(
    () =>
      categories
        .slice()
        .sort((a, b) => (a.sort_order ?? 0) - (b.sort_order ?? 0))
        .map((category) => ({ label: `${category.sort_order ?? 0}. ${category.name}`, value: category.id })),
    [categories],
  );

  const faqRowsWithCategory = useMemo<FaqRow[]>(
    () =>
      faqRows
        .map((item) => {
          const category = categories.find((entry) => entry.id === item.category_id);
          return {
            ...item,
            categoryName: category?.name ?? '미분류',
            categoryOrder: category?.sort_order ?? item.order,
          };
        })
        .filter((row) => row.question.trim())
        .filter((row) => !selectedCategoryIds.length || selectedCategoryIds.includes(row.category_id))
        .filter((row) => {
          const query = searchQuery.trim().toLowerCase();
          if (!query) return true;
          return [row.categoryName, row.question, stripHtml(row.answer)].some((value) => value.toLowerCase().includes(query));
        })
        .sort((a, b) => a.categoryOrder - b.categoryOrder || a.order - b.order || a.question.localeCompare(b.question, 'ko-KR')),
    [categories, faqRows, searchQuery, selectedCategoryIds],
  );

  const activeDialogItem = useMemo(() => {
    if (!dialogState) return null;
    if (dialogState.mode === 'add') return null;
    const item = faqRows.find((entry) => entry.id === dialogState.itemId) ?? null;
    return item;
  }, [dialogState, faqRows]);

  const resolveMainFaqId = async () => {
    if (!isSupabaseConfigured) return mainFaqId;

    const client = getSupabaseClient();
    const { data, error } = await client.from('faqs').select('id').eq('brand', brand).eq('type', 'main').eq('is_archived', false).limit(1).maybeSingle();
    if (error) throw error;
    if (data?.id) {
      setMainFaqId(data.id);
      return data.id;
    }

    const { data: createdFaq, error: createError } = await client
      .from('faqs')
      .insert({
        brand,
        type: 'main',
        name: '메인 FAQ',
        items: [],
        is_hidden: false,
        is_archived: false,
      })
      .select('id')
      .single();
    if (createError) throw createError;
    if (!createdFaq?.id) throw new Error('메인 FAQ를 찾을 수 없습니다.');
    setMainFaqId(createdFaq.id);
    return createdFaq.id;
  };

  useEffect(() => {
    let cancelled = false;

    const run = async () => {
      setIsLoading(true);
      try {
        if (!isSupabaseConfigured) {
          setFaqRows(MOCK_ITEMS);
          setCategories(MOCK_CATEGORIES.filter((category) => category.brand === brand));
          setMainFaqId(MOCK_MAIN_FAQ_ID);
          return;
        }

        const client = getSupabaseClient();
        const [{ data: faqData, error: faqError }, { data: categoryData, error: categoryError }] = await Promise.all([
          client.from('faqs').select('id,brand,type,name,items,updated_at,is_hidden,is_archived,author_name,author_team').eq('brand', brand).eq('type', 'main').eq('is_archived', false).limit(1),
          client
            .from('faq_categories')
            .select('id,brand,name,type,sort_order,faq_id,created_at,updated_at,author_name,author_team')
            .eq('brand', brand)
            .eq('type', 'main')
            .order('sort_order', { ascending: true }),
        ]);

        if (cancelled) return;
        if (faqError) throw faqError;
        if (categoryError) throw categoryError;

        let faqRow = faqData?.[0] ?? null;
        if (!faqRow && isSupabaseConfigured) {
          const client = getSupabaseClient();
          const { data: createdFaq, error: createError } = await client
            .from('faqs')
            .insert({
              brand,
              type: 'main',
              name: '메인 FAQ',
              items: [],
              is_hidden: false,
              is_archived: false,
            })
            .select('id,brand,type,name,items,updated_at,is_hidden,is_archived,author_name,author_team')
            .single();
          if (createError) throw createError;
          faqRow = createdFaq ?? null;
        }

        setMainFaqId(faqRow?.id ?? MOCK_MAIN_FAQ_ID);
        setCategories((categoryData as FaqCategoryRecord[] | null)?.length ? (categoryData as FaqCategoryRecord[]) : []);

        const items = Array.isArray(faqRow?.items)
          ? (faqRow?.items as Array<Record<string, unknown>>).map((item, index) => ({
              id: String(item.id ?? createId('faq-item')),
              order: Number(item.order ?? index + 1),
              question: String(item.question ?? ''),
              answer: String(item.answer ?? ''),
              category_id: String(item.category_id ?? ''),
              is_hidden: Boolean(item.is_hidden ?? false),
              updated_at: String(item.updated_at ?? faqRow.updated_at ?? new Date().toISOString()),
              author_name: String(item.author_name ?? faqRow.author_name ?? ''),
              author_team: String(item.author_team ?? faqRow.author_team ?? ''),
            }))
          : [];
        setFaqRows(items.length ? items : MOCK_ITEMS.filter((item) => item.question));
      } catch {
        if (!cancelled) {
          setFaqRows(MOCK_ITEMS.filter((item) => item.question));
          setCategories(MOCK_CATEGORIES.filter((category) => category.brand === brand));
          setMainFaqId(MOCK_MAIN_FAQ_ID);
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

  useEffect(() => {
    if (dialogState?.mode === 'add') {
      setQuestionDraft('');
      setAnswerBlocks([createAnswerBlock('')]);
      setCategoryDraftId(categories[0]?.id ?? '');
      setIsHiddenDraft(false);
    }
    if (dialogState?.mode === 'edit' || dialogState?.mode === 'duplicate') {
      const item = activeDialogItem;
      setQuestionDraft(item?.question ?? '');
      setAnswerBlocks(item ? splitAnswerBlocks(item.answer) : [createAnswerBlock('')]);
      setCategoryDraftId(item?.category_id ?? categories[0]?.id ?? '');
      setIsHiddenDraft(item?.is_hidden ?? false);
    }
  }, [activeDialogItem, categories, dialogState]);

  useEffect(() => {
    if (!categoryDialogState.open) return;
    setCategoryDrafts(categories);
    const editingCategory = categoryDialogState.editCategoryId
      ? categories.find((category) => category.id === categoryDialogState.editCategoryId) ?? null
      : null;
    setCategoryNameDraft(editingCategory?.name ?? '');
  }, [categoryDialogState.editCategoryId, categoryDialogState.open, categories]);

  useEffect(() => {
    const onPointerDown = (event: PointerEvent) => {
      const target = event.target;
      if (!(target instanceof HTMLElement)) return;
      if (target.closest('.faq-page__more-menu') || target.closest('.faq-page__more-button')) return;
      setActionMenuId(null);
    };

    document.addEventListener('pointerdown', onPointerDown);
    return () => document.removeEventListener('pointerdown', onPointerDown);
  }, []);

  const persistFaqRows = async (nextRows: FaqItemRecord[]) => {
    setFaqRows(nextRows);
    if (!isSupabaseConfigured) return;

    const client = getSupabaseClient();
    const payload = nextRows.map((row) => ({
      id: row.id,
      order: row.order,
      question: row.question,
      answer: row.answer,
      category_id: row.category_id,
      is_hidden: row.is_hidden,
      updated_at: new Date().toISOString(),
      author_name: row.author_name ?? currentUser?.name ?? '',
      author_team: row.author_team ?? currentUser?.organization ?? '',
    }));
    await client.from('faqs').update({ items: payload, updated_at: new Date().toISOString(), brand, type: 'main' }).eq('id', mainFaqId);
  };

  const persistCategories = async (nextCategories: FaqCategoryRecord[]) => {
    setCategories(nextCategories);
    if (!isSupabaseConfigured) return;
    const client = getSupabaseClient();
    const currentMainFaqId = await resolveMainFaqId();
    const removedCategoryIds = categories.filter((category) => !nextCategories.some((item) => item.id === category.id)).map((category) => category.id);
    if (removedCategoryIds.length) {
      await client.from('faq_categories').delete().eq('brand', brand).eq('type', 'main').in('id', removedCategoryIds);
    }
    for (const category of nextCategories) {
      await client.from('faq_categories').upsert({
        id: category.id,
        brand,
        name: category.name,
        type: 'main',
        sort_order: category.sort_order,
        faq_id: currentMainFaqId,
        created_at: category.created_at ?? new Date().toISOString(),
        updated_at: new Date().toISOString(),
        author_name: category.author_name ?? currentUser?.name ?? null,
        author_team: category.author_team ?? currentUser?.organization ?? null,
      });
    }
  };

  const handleAddCategoryDraft = () => {
    const name = categoryNameDraft.trim();
    if (!name) return;
    const editingCategoryId = categoryDialogState.open ? categoryDialogState.editCategoryId ?? null : null;
    const duplicated = categoryDrafts.some((category) => category.name.trim() === name && category.id !== editingCategoryId);
    if (duplicated) {
      onShowToast?.('이미 등록된 카테고리입니다.');
      return;
    }
    if (editingCategoryId) {
      setCategoryDrafts((current) =>
        current.map((category) =>
          category.id === editingCategoryId
            ? {
                ...category,
                name,
                updated_at: new Date().toISOString(),
                author_name: currentUser?.name ?? category.author_name ?? '',
                author_team: currentUser?.organization ?? category.author_team ?? '',
              }
            : category,
        ),
      );
      setCategoryDialogState((current) => (current.open ? { ...current, editCategoryId: null } : current));
      setCategoryNameDraft('');
      onShowToast?.('카테고리가 수정되었습니다.');
      return;
    }
    const nextCategory: FaqCategoryRecord = {
      id: createUuid(),
      brand,
      name,
      type: 'main',
      sort_order: (categoryDrafts.reduce((max, item) => Math.max(max, item.sort_order ?? 0), 0) || 0) + 1,
      faq_id: mainFaqId,
      created_at: new Date().toISOString(),
      updated_at: new Date().toISOString(),
      author_name: currentUser?.name ?? '',
      author_team: currentUser?.organization ?? '',
    };
    setCategoryDrafts((current) => [...current, nextCategory]);
    setCategoryNameDraft('');
    onShowToast?.('카테고리가 추가되었습니다.');
  };

  const reorderCategoryDrafts = (draggedId: string, targetId: string) => {
    if (draggedId === targetId) return;
    setCategoryDrafts((current) => {
      const next = current.slice();
      const draggedIndex = next.findIndex((item) => item.id === draggedId);
      const targetIndex = next.findIndex((item) => item.id === targetId);
      if (draggedIndex < 0 || targetIndex < 0) return current;
      const [draggedItem] = next.splice(draggedIndex, 1);
      next.splice(targetIndex, 0, draggedItem);
      return next.map((item, index) => ({ ...item, sort_order: index + 1 }));
    });
  };

  const handleSaveCategory = async () => {
    if (!categoryDialogState.open) return;
    const currentMainFaqId = await resolveMainFaqId();
    const nextCategories = categoryDrafts.map((category) => ({
      ...category,
      faq_id: currentMainFaqId,
      updated_at: new Date().toISOString(),
      author_name: category.author_name ?? currentUser?.name ?? null,
      author_team: category.author_team ?? currentUser?.organization ?? null,
    }));
    await persistCategories(nextCategories);
    setCategoryDialogState({ open: false });
    setCategoryNameDraft('');
    onShowToast?.('저장되었습니다.');
  };

  const handleSaveFaq = async () => {
    const question = questionDraft.trim();
    const hasAnswerText = answerBlocks.some((block) => block.text.trim());
    const answer = serializeAnswerBlocks(answerBlocks);
    if (!question || !hasAnswerText || !categoryDraftId) return;

    const timestamp = new Date().toISOString();
    if (dialogState?.mode === 'edit' && activeDialogItem) {
      const nextRows = faqRows.map((item) =>
        item.id === activeDialogItem.id
          ? {
              ...item,
              question,
              answer,
              category_id: categoryDraftId,
              is_hidden: isHiddenDraft,
              updated_at: timestamp,
              author_name: currentUser?.name ?? item.author_name,
              author_team: currentUser?.organization ?? item.author_team,
            }
          : item,
      );
      await persistFaqRows(nextRows);
      setDialogState(null);
      onShowToast?.('수정되었습니다.');
      return;
    }

    const baseItem = dialogState?.mode === 'duplicate' && activeDialogItem ? activeDialogItem : null;
    const nextItem: FaqItemRecord = {
      id: createId('faq-item'),
      order: Math.max(0, ...faqRows.filter((item) => item.category_id === categoryDraftId).map((item) => item.order)) + 1,
      question: baseItem ? `${question} (복제)` : question,
      answer,
      category_id: categoryDraftId,
      is_hidden: isHiddenDraft,
      updated_at: timestamp,
      author_name: currentUser?.name ?? '',
      author_team: currentUser?.organization ?? '',
    };
    await persistFaqRows([...faqRows, nextItem]);
    setDialogState(null);
    onShowToast?.('추가되었습니다.');
  };

  const handleDeleteFaq = async (itemId: string) => {
    const nextRows = faqRows.filter((item) => item.id !== itemId);
    await persistFaqRows(nextRows);
    setActionMenuId(null);
    onShowToast?.('삭제되었습니다.');
  };

  const openFaqDeleteConfirm = (item: FaqItemRecord) => {
    setActionMenuId(null);
    setPendingFaqDelete({ id: item.id, question: item.question });
  };

  const handleConfirmFaqDelete = async () => {
    if (!pendingFaqDelete) return;
    await handleDeleteFaq(pendingFaqDelete.id);
    setPendingFaqDelete(null);
  };

  const openFaqEditDialog = (itemId: string, mode: Exclude<FaqDialogState, null>['mode'] = 'edit') => {
    setDialogState({ mode, itemId });
    setActionMenuId(null);
  };

  const openCategoryDeleteConfirm = (category: FaqCategoryRecord) => {
    const linkedFaqCount = faqRows.filter((row) => row.category_id === category.id).length;
    if (linkedFaqCount > 0) {
      onShowToast?.('해당 카테고리에 연결된 FAQ가 있어 삭제할 수 없습니다.');
      return;
    }
    setPendingCategoryDelete({ id: category.id, name: category.name });
  };

  const handleConfirmCategoryDelete = async () => {
    if (!pendingCategoryDelete) return;
    const nextCategories = categories.filter((category) => category.id !== pendingCategoryDelete.id);
    await persistCategories(nextCategories);
    setSelectedCategoryIds((current) => current.filter((id) => id !== pendingCategoryDelete.id));
    setPendingCategoryDelete(null);
    onShowToast?.('삭제되었습니다.');
  };

  const handleToggleHidden = async (itemId: string) => {
    const target = faqRows.find((item) => item.id === itemId);
    if (!target) return;
    const nextHidden = !target.is_hidden;
    const nextRows = faqRows.map((item) => (item.id === itemId ? { ...item, is_hidden: nextHidden } : item));
    await persistFaqRows(nextRows);
    onShowToast?.(nextHidden ? '비공개 상태로 변경되었습니다.' : '공개 상태로 변경되었습니다.');
  };

  const handleDragStart = (itemId: string) => setDraggingItemId(itemId);
  const handleDrop = async (targetId: string) => {
    if (!draggingItemId || draggingItemId === targetId) return;
    const nextRows = faqRows.slice();
    const sourceIndex = nextRows.findIndex((item) => item.id === draggingItemId);
    const targetIndex = nextRows.findIndex((item) => item.id === targetId);
    if (sourceIndex < 0 || targetIndex < 0) return;
    const [sourceItem] = nextRows.splice(sourceIndex, 1);
    nextRows.splice(targetIndex, 0, sourceItem);
    const normalized = nextRows.map((item, index) => ({ ...item, order: index + 1 }));
    await persistFaqRows(normalized);
    setDraggingItemId(null);
  };

  const handleCategoryDragStart = (itemId: string) => setDraggingCategoryId(itemId);
  const handleCategoryDrop = (targetId: string) => {
    if (!draggingCategoryId || draggingCategoryId === targetId) return;
    reorderCategoryDrafts(draggingCategoryId, targetId);
    setDraggingCategoryId(null);
  };

  const updateAnswerBlock = (blockId: string, text: string) => {
    setAnswerBlocks((current) => current.map((block) => (block.id === blockId ? { ...block, text } : block)));
  };

  const appendAnswerBlock = () => {
    setAnswerBlocks((current) => [...current, createAnswerBlock('')]);
  };

  const removeAnswerBlock = (blockId: string) => {
    setAnswerBlocks((current) => (current.length === 1 ? [createAnswerBlock('')] : current.filter((block) => block.id !== blockId)));
  };

  const moveAnswerBlock = (blockId: string, direction: -1 | 1) => {
    setAnswerBlocks((current) => {
      const index = current.findIndex((block) => block.id === blockId);
      if (index < 0) return current;
      const nextIndex = index + direction;
      if (nextIndex < 0 || nextIndex >= current.length) return current;
      const next = current.slice();
      const [item] = next.splice(index, 1);
      next.splice(nextIndex, 0, item);
      return next;
    });
  };

  const openAddDialog = () => setDialogState({ mode: 'add' });

  return (
    <div className="faq-page">
      <div className="faq-page__header">
        <div>
          <div className="faq-page__eyebrow">웹사이트 관리</div>
          <h1 className="faq-page__title">메인 FAQ</h1>
          <p className="faq-page__subtitle">브랜드별 메인 FAQ를 표 형태로 관리합니다.</p>
        </div>
        <div className="faq-page__actions">
          <button type="button" className="faq-page__secondary" onClick={() => setCategoryDialogState({ open: true })}>
            카테고리 추가 및 관리
          </button>
          <button type="button" className="faq-page__primary" onClick={openAddDialog}>
            FAQ 추가
          </button>
        </div>
      </div>

      <div className="faq-page__filters">
        <label className="faq-page__search">
          <img src="/assets/search.svg" alt="" aria-hidden="true" />
          <input value={searchQuery} onChange={(event) => setSearchQuery(event.target.value)} placeholder="질문, 답변, 카테고리 검색" />
        </label>
        <div className="faq-page__chips">
          <button type="button" className={`faq-page__chip ${!selectedCategoryIds.length ? 'faq-page__chip--active' : ''}`} onClick={() => setSelectedCategoryIds([])}>
            전체
          </button>
          {categories.map((category) => {
            const selected = selectedCategoryIds.includes(category.id);
            return (
              <button
                key={category.id}
                type="button"
                className={`faq-page__chip ${selected ? 'faq-page__chip--active' : ''}`}
                onClick={() =>
                  setSelectedCategoryIds((current) =>
                    current.includes(category.id) ? current.filter((id) => id !== category.id) : [...current, category.id],
                  )
                }
              >
                {category.name}
              </button>
            );
          })}
        </div>
      </div>

      <div className="faq-page__table-wrap">
        <table className="faq-page__table">
          <thead>
            <tr>
              <th className="faq-page__col--check">
                <input
                  type="checkbox"
                  checked={faqRowsWithCategory.length > 0 && faqRowsWithCategory.length === faqRows.length}
                  onChange={() => undefined}
                  aria-label="전체 선택"
                />
              </th>
              <th className="faq-page__col--drag" />
              <th className="faq-page__col--order">카테고리 순서</th>
              <th>카테고리</th>
              <th>질문</th>
              <th>답변 일부</th>
              <th>공개 여부</th>
              <th className="faq-page__col--actions">더보기</th>
            </tr>
          </thead>
          <tbody>
            {isLoading ? (
              <tr>
                <td colSpan={8}>
                  <div className="faq-page__empty">불러오는 중입니다.</div>
                </td>
              </tr>
            ) : faqRowsWithCategory.length ? (
              faqRowsWithCategory.map((row) => (
                  <tr
                  key={row.id}
                  draggable
                  role="button"
                  tabIndex={0}
                  className="faq-page__row"
                  onClick={() => openFaqEditDialog(row.id, 'edit')}
                  onDragStart={() => handleDragStart(row.id)}
                  onDragOver={(event) => event.preventDefault()}
                  onDrop={() => void handleDrop(row.id)}
                  onKeyDown={(event) => {
                    if (event.key === 'Enter' || event.key === ' ') {
                      event.preventDefault();
                      openFaqEditDialog(row.id, 'edit');
                    }
                  }}
                >
                  <td onClick={(event) => event.stopPropagation()}>
                    <input type="checkbox" aria-label={`${row.question} 선택`} />
                  </td>
                  <td onClick={(event) => event.stopPropagation()}>
                    <button type="button" className="faq-page__drag-handle" aria-label="순서 이동">
                      <span />
                      <span />
                      <span />
                    </button>
                  </td>
                  <td>{row.order}</td>
                  <td>{row.categoryName}</td>
                  <td>
                    <div className="faq-page__question">{row.question}</div>
                  </td>
                  <td>
                    <div className="faq-page__answer">{getSnippet(row.answer)}</div>
                  </td>
                  <td onClick={(event) => event.stopPropagation()}>
                    <button
                      type="button"
                      className={`faq-page__visibility-switch ${row.is_hidden ? '' : 'faq-page__visibility-switch--active'}`}
                      aria-pressed={!row.is_hidden}
                      aria-label={`FAQ ${row.is_hidden ? '비공개' : '공개'} 전환`}
                      onClick={(event) => {
                        event.stopPropagation();
                        void handleToggleHidden(row.id);
                      }}
                    >
                      <span className="faq-page__visibility-switch-copy">
                        <span className="faq-page__visibility-switch-title">공개 여부</span>
                        <span className="faq-page__visibility-switch-state">{row.is_hidden ? '비공개' : '공개'}</span>
                      </span>
                      <span className="faq-page__visibility-switch-track" aria-hidden="true">
                        <span className="faq-page__visibility-switch-thumb" />
                      </span>
                    </button>
                  </td>
                  <td onClick={(event) => event.stopPropagation()}>
                    <div className="faq-page__more">
                      <button
                        type="button"
                        className="faq-page__more-button"
                        onClick={(event) => {
                          event.stopPropagation();
                          setActionMenuId((current) => (current === row.id ? null : row.id));
                        }}
                      >
                        더보기
                      </button>
                      {actionMenuId === row.id ? (
                        <div className="faq-page__more-menu" onClick={(event) => event.stopPropagation()} onMouseDown={(event) => event.stopPropagation()}>
                          <button
                            type="button"
                            onClick={() => {
                              openFaqEditDialog(row.id, 'edit');
                            }}
                          >
                            정보 편집
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              openFaqEditDialog(row.id, 'duplicate');
                            }}
                          >
                            복제
                          </button>
                          <button type="button" className="faq-page__more-menu--danger" onClick={() => openFaqDeleteConfirm(row)}>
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
                <td colSpan={8}>
                  <div className="faq-page__empty">표시할 FAQ가 없습니다.</div>
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>

      {categoryDialogState.open ? (
        <div className="faq-dialog faq-dialog--category" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && setCategoryDialogState({ open: false })}>
          <div className="faq-dialog__panel" role="dialog" aria-modal="true" aria-label="카테고리 추가 및 관리">
            <div className="faq-dialog__header">
              <div>
                <div className="faq-dialog__eyebrow">카테고리 추가 및 관리</div>
                <h2 className="faq-dialog__title">메인 FAQ 카테고리</h2>
              </div>
              <button type="button" className="faq-dialog__close" onClick={() => setCategoryDialogState({ open: false })}>
                ×
              </button>
            </div>
            <div className="faq-dialog__body">
              <div className="faq-dialog__category-create-row faq-dialog__category-create-row--input">
                <label className="faq-dialog__field faq-dialog__field--grow">
                  <span>카테고리명</span>
                  <input value={categoryNameDraft} onChange={(event) => setCategoryNameDraft(event.target.value)} placeholder="카테고리명을 입력하세요" />
                </label>
                <button type="button" className="faq-dialog__inline-button faq-dialog__inline-button--add" onClick={handleAddCategoryDraft}>
                  {categoryDialogState.editCategoryId ? '수정' : '추가'}
                </button>
              </div>
              <div className="faq-dialog__category-list">
                {categoryDrafts.map((category) => (
                  <div
                    key={category.id}
                    className="faq-dialog__category-item"
                    draggable
                    onDragStart={() => handleCategoryDragStart(category.id)}
                    onDragOver={(event) => event.preventDefault()}
                    onDrop={() => handleCategoryDrop(category.id)}
                    onDragEnd={() => setDraggingCategoryId(null)}
                  >
                    <div className="faq-dialog__category-item-head">
                      <div className="faq-dialog__category-item-head-copy">
                        <button type="button" className="faq-dialog__category-drag" aria-label="카테고리 순서 이동" draggable onDragStart={() => handleCategoryDragStart(category.id)}>
                          <img src="/assets/order.svg" alt="" aria-hidden="true" />
                        </button>
                        <strong>
                          {category.sort_order ?? 0}. {category.name}
                        </strong>
                      </div>
                      <button
                        type="button"
                        className="faq-dialog__category-delete"
                        onClick={() => setCategoryDrafts((current) => current.filter((item) => item.id !== category.id))}
                      >
                        삭제
                      </button>
                      <button
                        type="button"
                        className="faq-dialog__category-edit"
                        onClick={() => {
                          setCategoryDialogState({ open: true, editCategoryId: category.id });
                          setCategoryNameDraft(category.name);
                        }}
                      >
                        수정
                      </button>
                    </div>
                    <div className="faq-dialog__category-meta-text">
                      <span>등록일자 {formatUpdatedAt(category.created_at)}</span>
                      <span>등록한 사람 {getPersonLabel(category.author_name)}</span>
                      <span>업데이트일자 {formatUpdatedAt(category.updated_at ?? category.created_at)}</span>
                      <span>업데이트한 사람 {getPersonLabel(category.author_name)}</span>
                    </div>
                  </div>
                ))}
              </div>
            </div>
            <div className="faq-dialog__actions">
              <button type="button" className="faq-dialog__secondary" onClick={() => setCategoryDialogState({ open: false })}>
                취소
              </button>
              <button type="button" className="faq-dialog__primary" onClick={() => void handleSaveCategory()}>
                저장
              </button>
            </div>
          </div>
        </div>
      ) : null}

      {dialogState ? (
        <div className="faq-dialog faq-dialog--faq" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && setDialogState(null)}>
          <div className="faq-dialog__panel faq-dialog__panel--large" role="dialog" aria-modal="true" aria-label="FAQ 추가 및 수정">
            <div className="faq-dialog__header">
              <div>
                <div className="faq-dialog__eyebrow">FAQ {dialogState.mode === 'edit' ? '수정' : dialogState.mode === 'duplicate' ? '복제' : '추가'}</div>
                <h2 className="faq-dialog__title">메인 FAQ 항목</h2>
              </div>
              <button type="button" className="faq-dialog__close" onClick={() => setDialogState(null)}>
                ×
              </button>
            </div>
            <div className="faq-dialog__body faq-dialog__body--grid">
              <div className="faq-dialog__left">
                <label className="faq-dialog__field">
                  <span>카테고리</span>
                  <div className="faq-dialog__category-picker">
                    <DropdownSelect
                      label="FAQ 카테고리"
                      value={categoryDraftId}
                      placeholder="카테고리 선택"
                      options={categoryOptions}
                      onChange={setCategoryDraftId}
                      searchable
                    />
                    <button type="button" className="faq-dialog__inline-button" onClick={() => setCategoryDialogState({ open: true })}>
                      카테고리 추가 및 관리
                    </button>
                  </div>
                </label>
                <label className="faq-dialog__field">
                  <span>질문</span>
                  <input value={questionDraft} onChange={(event) => setQuestionDraft(event.target.value)} placeholder="질문을 입력하세요" />
                </label>
                <label className="faq-dialog__field">
                  <span>답변</span>
                  <div className="faq-dialog__editor-shell">
                    <div className="notice-editor-toolbar" aria-label="에디터 도구">
                      <button type="button" className="notice-editor-toolbar__button" onClick={appendAnswerBlock}>
                        텍스트 블록 추가
                      </button>
                      <button
                        type="button"
                        className="notice-editor-toolbar__button"
                        onClick={() => setAnswerBlocks([createAnswerBlock('')])}
                      >
                        초기화
                      </button>
                    </div>
                    <div className="notice-editor__blocks" aria-label="에디터 입력 내용">
                      {answerBlocks.map((block, index) => (
                        <div key={block.id} className="notice-editor__block notice-editor__block--text">
                          <div className="notice-editor__block-header">
                            <span className="notice-editor__block-tag">텍스트</span>
                            <div className="notice-editor__block-actions">
                              <button type="button" className="notice-editor__block-action" onClick={() => moveAnswerBlock(block.id, -1)} disabled={index === 0}>
                                위로
                              </button>
                              <button type="button" className="notice-editor__block-action" onClick={() => moveAnswerBlock(block.id, 1)} disabled={index === answerBlocks.length - 1}>
                                아래로
                              </button>
                              <button type="button" className="notice-editor__block-action notice-editor__block-action--danger" onClick={() => removeAnswerBlock(block.id)}>
                                삭제
                              </button>
                            </div>
                          </div>
                          <textarea
                            className="notice-editor__block-textarea"
                            value={block.text}
                            onChange={(event) => updateAnswerBlock(block.id, event.target.value)}
                            placeholder="답변을 입력하세요"
                          />
                        </div>
                      ))}
                    </div>
                  </div>
                </label>
              </div>
              <div className="faq-dialog__right">
                <button
                  type="button"
                  className={`business-course-dialog__switch ${!isHiddenDraft ? 'business-course-dialog__switch--active' : ''}`}
                  onClick={() => setIsHiddenDraft((current) => !current)}
                  aria-pressed={!isHiddenDraft}
                >
                  <span className="business-course-dialog__switch-copy">
                    <span className="business-course-dialog__switch-title">FAQ 공개</span>
                    <span className="business-course-dialog__switch-state">{isHiddenDraft ? '비공개' : '공개'}</span>
                  </span>
                  <span className="business-course-dialog__switch-track" aria-hidden="true">
                    <span className="business-course-dialog__switch-thumb" />
                  </span>
                </button>
                <div className="faq-dialog__helper">
                  질문, 답변, 공개 여부를 설정한 뒤 저장합니다.
                </div>
                <div className="faq-dialog__preview">
                  <div className="faq-dialog__preview-title">미리보기</div>
                  <strong>{questionDraft || '질문이 표시됩니다.'}</strong>
                  <div dangerouslySetInnerHTML={{ __html: serializeAnswerBlocks(answerBlocks) || '<p>답변이 표시됩니다.</p>' }} />
                </div>
              </div>
            </div>
            <div className="faq-dialog__actions">
              <button type="button" className="faq-dialog__secondary" onClick={() => setDialogState(null)}>
                취소
              </button>
              <button type="button" className="faq-dialog__primary" onClick={() => void handleSaveFaq()}>
                저장
              </button>
            </div>
          </div>
        </div>
      ) : null}

      {pendingCategoryDelete
        ? createPortal(
            <div className="faq-confirm-dialog faq-confirm-dialog--category-delete" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && setPendingCategoryDelete(null)}>
              <div className="faq-confirm-dialog__panel" role="dialog" aria-modal="true" aria-label="카테고리 삭제 확인">
                <div className="faq-confirm-dialog__title">삭제하시겠습니까?</div>
                <div className="faq-confirm-dialog__description">
                  <strong>{pendingCategoryDelete.name}</strong> 카테고리를 삭제합니다.
                  <br />
                  연결된 FAQ가 있으면 삭제할 수 없습니다.
                </div>
                <div className="faq-confirm-dialog__actions">
                  <button type="button" className="faq-confirm-dialog__button faq-confirm-dialog__button--secondary" onClick={() => setPendingCategoryDelete(null)}>
                    취소
                  </button>
                  <button type="button" className="faq-confirm-dialog__button faq-confirm-dialog__button--danger" onClick={() => void handleConfirmCategoryDelete()}>
                    삭제
                  </button>
                </div>
              </div>
            </div>,
            document.body,
          )
        : null}

      {pendingFaqDelete
        ? createPortal(
            <div className="faq-confirm-dialog faq-confirm-dialog--faq-delete" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && setPendingFaqDelete(null)}>
              <div className="faq-confirm-dialog__panel" role="dialog" aria-modal="true" aria-label="FAQ 삭제 확인">
                <div className="faq-confirm-dialog__title">삭제하시겠습니까?</div>
                <div className="faq-confirm-dialog__description">
                  <strong>{pendingFaqDelete.question}</strong> FAQ를 삭제합니다.
                  <br />
                  삭제한 내용은 되돌릴 수 없습니다.
                </div>
                <div className="faq-confirm-dialog__actions">
                  <button type="button" className="faq-confirm-dialog__button faq-confirm-dialog__button--secondary" onClick={() => setPendingFaqDelete(null)}>
                    취소
                  </button>
                  <button type="button" className="faq-confirm-dialog__button faq-confirm-dialog__button--danger" onClick={() => void handleConfirmFaqDelete()}>
                    삭제
                  </button>
                </div>
              </div>
            </div>,
            document.body,
          )
        : null}
    </div>
  );
}

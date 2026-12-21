import { useState, useMemo } from 'react';
import { Search, ArrowLeft, Bookmark, BookmarkCheck, Star } from 'lucide-react';
import type {
  DifficultyLevel,
  ExcelFormula,
  FormulaCategory,
  LearningStatus,
  ProgressRecord,
} from '../types/academy';
import { DIFFICULTY_LABELS, STATUS_LABELS, STATUS_ORDER } from '../types/academy';
import { smartSearchFormulas } from '../utils/smartSearch';
import { FormulaStatusTile } from './FormulaStatusTile';

interface LibraryViewProps {
  mode: 'priority' | 'all';
  formulas: ExcelFormula[];
  categories: FormulaCategory[];
  initialCategory?: string;
  progress: Record<string, ProgressRecord>;
  savedFormulaNames: Set<string>;
  onOpenFormula: (id: string) => void;
  onQuickSave: (f: ExcelFormula) => void;
}

const LEVELS: ('all' | DifficultyLevel)[] = ['all', 'beginner', 'intermediate', 'advanced', 'pro'];

const STATUS_TEXT_COLOR: Record<LearningStatus, string> = {
  need_learn: 'text-slate-600 dark:text-slate-300',
  need_video: 'text-purple-700 dark:text-purple-400',
  practicing: 'text-amber-700 dark:text-amber-400',
  understood: 'text-sky-700 dark:text-sky-400',
  mastered: 'text-emerald-700 dark:text-emerald-400',
};

export function LibraryView({
  mode,
  formulas,
  categories,
  initialCategory = 'all',
  progress,
  savedFormulaNames,
  onOpenFormula,
  onQuickSave,
}: LibraryViewProps) {
  const [query, setQuery] = useState('');
  const [categoryId, setCategoryId] = useState<string>(initialCategory);
  const [level, setLevel] = useState<'all' | DifficultyLevel>('all');
  const [statusFilter, setStatusFilter] = useState<'all' | LearningStatus>('all');

  const scopedFormulas = useMemo(
    () => (mode === 'priority' ? formulas.filter((f) => f.isPriority) : formulas),
    [formulas, mode]
  );

  const availableCategories = useMemo(() => {
    const ids = new Set(scopedFormulas.map((f) => f.categoryId));
    return categories.filter((c) => ids.has(c.id));
  }, [scopedFormulas, categories]);

  const catNameMap = useMemo(
    () => Object.fromEntries(categories.map((c) => [c.id, c.name])),
    [categories]
  );

  const statusCounts = useMemo(() => {
    const counts: Record<LearningStatus, number> = {
      need_learn: 0,
      need_video: 0,
      practicing: 0,
      understood: 0,
      mastered: 0,
    };
    for (const f of scopedFormulas) {
      const st = progress[f.id]?.status;
      if (st && st in counts) counts[st] += 1;
    }
    return counts;
  }, [scopedFormulas, progress]);

  const filtered = useMemo(() => {
    let base = scopedFormulas;
    if (query.trim()) {
      const smart = smartSearchFormulas(query, scopedFormulas);
      base = smart.map((m) => m.formula);
    }
    return base.filter((f) => {
      if (categoryId !== 'all' && f.categoryId !== categoryId) return false;
      if (level !== 'all' && f.difficulty !== level) return false;
      if (statusFilter !== 'all' && progress[f.id]?.status !== statusFilter) return false;
      return true;
    });
  }, [scopedFormulas, query, categoryId, level, statusFilter, progress]);

  return (
    <div className="space-y-6">
      {/* Header */}
      <div className="flex flex-col md:flex-row md:items-end justify-between gap-4 border-b border-slate-200 dark:border-slate-800 pb-5">
        <div className="space-y-1.5">
          <div className="flex items-center gap-2 text-xs font-semibold text-emerald-700 dark:text-emerald-400">
            {mode === 'priority' && <Star className="w-3.5 h-3.5" />}
            <span>{mode === 'priority' ? 'قسم التركيز الأساسي' : 'كل الدوال والتصنيفات'}</span>
          </div>
          <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">
            {mode === 'priority' ? 'المعادلات المطلوبة والصعبة' : 'مكتبة معادلات Excel الشاملة'}
          </h1>
          <p className="text-sm text-slate-600 dark:text-slate-300 max-w-2xl">
            {mode === 'priority'
              ? `مجموعة مركزة تضم ${scopedFormulas.length} معادلة مطلوبة بالاسم من أول XMATCH وFILTER وSUMIFS لحد دوال قواعد البيانات والتواريخ المعقدة — كل معادلة معاها 50 مثال عملي!`
              : 'كل معادلات الأكاديمية مرتبة حسب الوظيفة ومستوى الصعوبة مع شرح تفصيلي بالعامية المصرية وتجربة عملية.'}
          </p>
        </div>
        <p className="text-sm font-medium text-slate-500 dark:text-slate-400 tabular-nums shrink-0">
          النتائج: {filtered.length} من {scopedFormulas.length}
        </p>
      </div>

      {/* Filters Toolbar */}
      <div className="space-y-4">
        <div className="flex flex-col lg:flex-row gap-3">
          <div className="flex-1 flex items-center gap-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3.5 py-2 focus-within:border-emerald-600">
            <Search className="w-4 h-4 text-slate-400 shrink-0" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="دوّر باسم المعادلة أو باللي عايز تعمله بالمصري..."
              className="w-full bg-transparent text-sm text-slate-900 dark:text-white placeholder:text-slate-400 focus:outline-none"
            />
          </div>

          <select
            value={categoryId}
            onChange={(e) => setCategoryId(e.target.value)}
            aria-label="تصفية حسب التصنيف"
            className="rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3.5 py-2 text-sm text-slate-800 dark:text-slate-100 focus:outline-none focus:border-emerald-600"
          >
            <option value="all">كل التصنيفات ({scopedFormulas.length})</option>
            {availableCategories.map((c) => (
              <option key={c.id} value={c.id}>
                {c.name}
              </option>
            ))}
          </select>
        </div>

        {/* Segmented Difficulty Filter */}
        <div className="flex flex-wrap items-center gap-1.5">
          {LEVELS.map((lv) => {
            const active = level === lv;
            return (
              <button
                key={lv}
                type="button"
                onClick={() => setLevel(lv)}
                className={`px-3.5 py-1.5 text-xs font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  active
                    ? 'bg-[#0F7652] text-white'
                    : 'bg-slate-100 dark:bg-[#172320] text-slate-600 dark:text-slate-300 hover:bg-slate-200 dark:hover:bg-slate-800'
                }`}
              >
                {lv === 'all' ? 'كل المستويات' : DIFFICULTY_LABELS[lv]}
              </button>
            );
          })}
          {(categoryId !== 'all' || level !== 'all' || statusFilter !== 'all' || query) && (
            <button
              type="button"
              onClick={() => {
                setCategoryId('all');
                setLevel('all');
                setStatusFilter('all');
                setQuery('');
              }}
              className="px-3 py-1.5 text-xs font-medium text-slate-500 hover:text-emerald-700 dark:hover:text-emerald-400 underline cursor-pointer"
            >
              إعادة تعيين
            </button>
          )}
        </div>

        {/* Separate Learning Status Filter */}
        <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-3.5 flex flex-wrap items-center gap-2">
          <span className="text-xs font-bold text-slate-700 dark:text-slate-200 ml-1 whitespace-nowrap">
            فلتر حالتك مع المعادلة:
          </span>
          <button
            type="button"
            onClick={() => setStatusFilter('all')}
            className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              statusFilter === 'all'
                ? 'bg-[#0F7652] text-white'
                : 'bg-slate-100 dark:bg-[#172320] text-slate-600 dark:text-slate-300 hover:bg-slate-200 dark:hover:bg-slate-800'
            }`}
          >
            كل الحالات <span className="tabular-nums opacity-80">({scopedFormulas.length})</span>
          </button>
          {STATUS_ORDER.map((st) => {
            const active = statusFilter === st;
            return (
              <button
                key={st}
                type="button"
                onClick={() => setStatusFilter(st)}
                className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  active
                    ? 'bg-[#0F7652] text-white'
                    : 'bg-slate-100 dark:bg-[#172320] text-slate-600 dark:text-slate-300 hover:bg-slate-200 dark:hover:bg-slate-800'
                }`}
              >
                {STATUS_LABELS[st]} <span className="tabular-nums opacity-80">({statusCounts[st]})</span>
              </button>
            );
          })}
          {statusFilter !== 'all' && (
            <button
              type="button"
              onClick={() => setStatusFilter('all')}
              className="px-2.5 py-1 text-xs font-medium text-slate-500 hover:text-emerald-700 dark:hover:text-emerald-400 underline cursor-pointer"
            >
              إلغاء فلتر الحالة
            </button>
          )}
        </div>
      </div>

      {/* Formulas Grid */}
      {filtered.length === 0 ? (
        <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-10 text-center space-y-2">
          <p className="text-base font-bold text-slate-900 dark:text-white">
            مفيش معادلات مطابقة للبحث ده دلوقتي
          </p>
          <p className="text-sm text-slate-500 dark:text-slate-400">
            جرب تمسح الفلاتر أو تغير كلمة البحث.
          </p>
        </div>
      ) : mode === 'priority' ? (
        <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-2.5">
          {filtered.map((f) => (
            <FormulaStatusTile
              key={f.id}
              formula={f}
              status={progress[f.id]?.status}
              onOpen={onOpenFormula}
            />
          ))}
        </div>
      ) : (
        <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
          {filtered.map((f) => {
            const isSaved = savedFormulaNames.has(f.name);
            const prog = progress[f.id];
            return (
              <div
                key={f.id}
                className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 flex flex-col justify-between gap-4 hover:border-emerald-600/70 transition-colors"
              >
                <div className="space-y-2.5">
                  <div className="flex items-start justify-between gap-2">
                    <button
                      type="button"
                      onClick={() => onOpenFormula(f.id)}
                      className="formula-ltr text-lg font-bold text-emerald-700 dark:text-emerald-400 hover:underline cursor-pointer"
                    >
                      {f.name}
                    </button>
                    <button
                      type="button"
                      onClick={() => onQuickSave(f)}
                      aria-label={isSaved ? `محفوظة ${f.name}` : `حفظ ${f.name} في معادلاتي`}
                      className={`p-1.5 rounded-md transition-colors cursor-pointer ${
                        isSaved
                          ? 'text-emerald-700 dark:text-emerald-400 bg-emerald-50 dark:bg-emerald-950/40'
                          : 'text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800'
                      }`}
                    >
                      {isSaved ? <BookmarkCheck className="w-4 h-4" /> : <Bookmark className="w-4 h-4" />}
                    </button>
                  </div>

                  {/* Clean unboxed metadata (zero-pill rule!) */}
                  <div className="flex flex-wrap items-center gap-1.5 text-xs text-slate-500 dark:text-slate-400">
                    <span>{catNameMap[f.categoryId] || f.categoryId}</span>
                    <span aria-hidden="true">·</span>
                    <span>{DIFFICULTY_LABELS[f.difficulty]}</span>
                    {prog && (
                      <>
                        <span aria-hidden="true">·</span>
                        <span className={`font-medium ${STATUS_TEXT_COLOR[prog.status]}`}>
                          {STATUS_LABELS[prog.status]}
                        </span>
                      </>
                    )}
                  </div>

                  <p className="text-sm text-slate-700 dark:text-slate-300 leading-relaxed line-clamp-2">
                    {f.shortDesc}
                  </p>
                </div>

                <div className="pt-3 border-t border-slate-100 dark:border-slate-800 flex items-center justify-between gap-2">
                  <span className="text-[11px] text-slate-400 dark:text-slate-500 truncate">
                    {f.versions}
                  </span>
                  <button
                    type="button"
                    onClick={() => onOpenFormula(f.id)}
                    className="inline-flex items-center gap-1 text-xs font-semibold text-emerald-700 dark:text-emerald-400 hover:underline whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    <span>افتح الشرح والـ 50 مثال</span>
                    <ArrowLeft className="w-3.5 h-3.5" />
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

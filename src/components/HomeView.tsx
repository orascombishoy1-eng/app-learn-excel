import { useState, useMemo } from 'react';
import {
  Search,
  ArrowLeft,
  Star,
  FlaskConical,
  Bookmark,
  BookOpen,
} from 'lucide-react';
import type { ExcelFormula, FormulaCategory, NavSection, ProgressRecord } from '../types/academy';
import { DIFFICULTY_LABELS } from '../types/academy';
import { smartSearchFormulas } from '../utils/smartSearch';
import heroBanner from '../assets/images/excel_academy_hero_1797853511359.jpg';

interface HomeViewProps {
  formulas: ExcelFormula[];
  categories: FormulaCategory[];
  progress: Record<string, ProgressRecord>;
  notebookCount: number;
  onNavigate: (section: NavSection) => void;
  onOpenFormula: (id: string) => void;
  onSelectCategory: (catId: string) => void;
  onLogSearch: (q: string) => void;
}

const SAMPLE_PROMPTS = [
  'عايز أجمع المبيعات حسب اسم الموظف',
  'أيام عمل جمعة وسبت أجازات',
  'جلب سعر المنتج بالكود بدون أخطاء',
  'استخرج آخر صف ظهر فيه اسم موظف',
  'فلتر الجدول بشرطين مع بعض',
];

function formatFormulaCount(n: number): string {
  if (n === 1) return 'معادلة واحدة';
  if (n === 2) return 'معادلتين';
  if (n >= 3 && n <= 10) return `${n} معادلات`;
  return `${n} معادلة`;
}

export function HomeView({
  formulas,
  categories,
  progress,
  notebookCount,
  onNavigate,
  onOpenFormula,
  onSelectCategory,
  onLogSearch,
}: HomeViewProps) {
  const [query, setQuery] = useState('');

  const priorityCount = useMemo(
    () => formulas.filter((f) => f.isPriority).length,
    [formulas]
  );

  const masteredCount = useMemo(
    () => Object.values(progress).filter((p) => p.status === 'mastered').length,
    [progress]
  );

  const searchResults = useMemo(
    () => (query.trim() ? smartSearchFormulas(query, formulas).slice(0, 6) : []),
    [query, formulas]
  );

  const handleSearchSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (query.trim()) {
      onLogSearch(query.trim());
    }
  };

  return (
    <div className="space-y-10">
      {/* Hero Split — Balanced 2 columns */}
      <section className="grid grid-cols-1 lg:grid-cols-12 gap-8 items-stretch">
        <div className="lg:col-span-7 flex flex-col justify-center space-y-6">
          <div className="space-y-3">
            <p className="text-xs font-semibold text-emerald-700 dark:text-emerald-400">
              أكاديمية تفاعلية · بالعامية المصرية البسيطة
            </p>
            <h1 className="text-3xl sm:text-4xl lg:text-[2.75rem] font-extrabold leading-[1.28] text-slate-900 dark:text-white text-balance">
              افهم معادلات Excel ببساطة وجرّبها عملي على جداول حقيقية
            </h1>
            <p className="text-base text-slate-600 dark:text-slate-300 leading-relaxed max-w-2xl">
              مكتبة كاملة فيها كل المعادلات الأساسية والصعبة مع شرح بالعامية المصرية، ومحرك حسابات حقيقي يخليك تجرب المعادلة وتشوف نتيجتها وتصحيحها في لحظتها.
            </p>
          </div>

          {/* Smart Intent Search Bar */}
          <form onSubmit={handleSearchSubmit} className="relative space-y-2.5">
            <div className="flex items-center gap-2 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-4 py-2.5 focus-within:border-emerald-600 focus-within:ring-2 focus-within:ring-emerald-600/20 transition-all">
              <Search className="w-5 h-5 text-slate-400 shrink-0" />
              <input
                type="text"
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder='ابحث باسم المعادلة أو أوصف اللي عايزه (مثلاً: عايز أجمع المبيعات حسب اسم الموظف)'
                className="w-full bg-transparent text-sm text-slate-900 dark:text-white placeholder:text-slate-400 focus:outline-none"
              />
              {query && (
                <button
                  type="button"
                  onClick={() => setQuery('')}
                  className="text-xs text-slate-500 hover:text-slate-800 dark:hover:text-slate-200 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  مسح
                </button>
              )}
            </div>

            <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 dark:text-slate-400">
              <span>جرّب:</span>
              {SAMPLE_PROMPTS.slice(0, 3).map((sp) => (
                <button
                  key={sp}
                  type="button"
                  onClick={() => {
                    setQuery(sp);
                    onLogSearch(sp);
                  }}
                  className="underline decoration-slate-300 dark:decoration-slate-600 hover:text-emerald-700 dark:hover:text-emerald-400 cursor-pointer"
                >
                  {sp}
                </button>
              ))}
            </div>

            {/* Live Smart Recommendations */}
            {query.trim() && (
              <div className="rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-[#121C19] p-4 space-y-3 shadow-lg">
                <div className="flex items-center justify-between text-xs text-slate-500 dark:text-slate-400 border-b border-slate-100 dark:border-slate-800 pb-2">
                  <span>اقتراحات محلية لطلبك ({searchResults.length})</span>
                  <button
                    type="button"
                    onClick={() => onNavigate('library')}
                    className="text-emerald-700 dark:text-emerald-400 font-medium hover:underline cursor-pointer"
                  >
                    تصفح كل المعادلات
                  </button>
                </div>
                {searchResults.length === 0 ? (
                  <p className="text-sm text-slate-500 dark:text-slate-400 py-2">
                    ملقيناش معادلة مطابقة للكلمة دي. جرب تكتب اسم المعادلة بالإنجليزي أو وصف أبسط زي «جمع بشرط» أو «بحث بالاسم».
                  </p>
                ) : (
                  <div className="divide-y divide-slate-100 dark:divide-slate-800">
                    {searchResults.map((match, idx) => (
                      <button
                        key={match.formula.id}
                        type="button"
                        onClick={() => onOpenFormula(match.formula.id)}
                        className="w-full text-right py-3 flex items-start justify-between gap-4 hover:bg-slate-50 dark:hover:bg-slate-800/40 px-2 rounded-lg transition-colors cursor-pointer"
                      >
                        <div className="space-y-1">
                          <div className="flex items-center gap-2 text-sm">
                            <span className="font-mono font-semibold text-emerald-700 dark:text-emerald-400">
                              {match.formula.name}
                            </span>
                            <span className="text-slate-300 dark:text-slate-600">·</span>
                            <span className="text-xs text-slate-500 dark:text-slate-400">
                              {idx === 0 ? 'أنسب اختيار' : 'بديل مقترح'} · {DIFFICULTY_LABELS[match.formula.difficulty]}
                            </span>
                          </div>
                          <p className="text-xs text-slate-600 dark:text-slate-300 leading-relaxed">
                            {match.reason}
                          </p>
                        </div>
                        <ArrowLeft className="w-4 h-4 text-slate-400 shrink-0 mt-1" />
                      </button>
                    ))}
                  </div>
                )}
              </div>
            )}
          </form>

          {/* Primary Actions */}
          <div className="flex flex-col sm:flex-row sm:flex-wrap items-stretch sm:items-center gap-3 pt-1">
            <button
              type="button"
              onClick={() => onNavigate('priority')}
              className="inline-flex items-center justify-center gap-2 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] text-white px-5 py-2.5 text-sm font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Star className="w-4 h-4" />
              <span>ابدأ بالمعادلات المطلوبة والصعبة</span>
            </button>
            <button
              type="button"
              onClick={() => onNavigate('lab')}
              className="inline-flex items-center justify-center gap-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] hover:border-emerald-600 text-slate-800 dark:text-slate-100 px-5 py-2.5 text-sm font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <FlaskConical className="w-4 h-4 text-emerald-700 dark:text-emerald-400" />
              <span>جرّب في معمل المعادلات</span>
            </button>
          </div>
        </div>

        {/* Hero Visual Panel */}
        <div className="lg:col-span-5">
          <div className="h-full min-h-[260px] rounded-2xl overflow-hidden border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] relative">
            <img
              src={heroBanner}
              alt="مخططات وجداول Excel تفاعلية"
              referrerPolicy="no-referrer"
              className="w-full h-full object-cover"
            />
          </div>
        </div>
      </section>

      {/* Summary Strip */}
      <section className="grid grid-cols-2 lg:grid-cols-4 gap-4 border-y border-slate-200 dark:border-slate-800 py-6">
        <div className="space-y-1">
          <p className="text-xs text-slate-500 dark:text-slate-400">إجمالي المعادلات المتاحة</p>
          <p className="text-2xl font-display font-bold text-slate-900 dark:text-white tabular-nums">
            {formulas.length} معادلة
          </p>
        </div>
        <div className="space-y-1">
          <p className="text-xs text-slate-500 dark:text-slate-400">المعادلات المطلوبة والصعبة</p>
          <p className="text-2xl font-display font-bold text-emerald-700 dark:text-emerald-400 tabular-nums">
            {priorityCount} معادلة
          </p>
        </div>
        <div className="space-y-1">
          <p className="text-xs text-slate-500 dark:text-slate-400">بنك الأمثلة لكل معادلة</p>
          <p className="text-2xl font-display font-bold text-slate-900 dark:text-white tabular-nums">
            50+ مثال
          </p>
        </div>
        <div className="space-y-1">
          <p className="text-xs text-slate-500 dark:text-slate-400">تقدمك / معادلاتي المهمة</p>
          <p className="text-2xl font-display font-bold text-slate-900 dark:text-white tabular-nums">
            {masteredCount} متقن · {notebookCount} محفوظ
          </p>
        </div>
      </section>

      {/* Quick Feature Highlights */}
      <section className="grid grid-cols-1 md:grid-cols-3 gap-5">
        <button
          type="button"
          onClick={() => onNavigate('lab')}
          className="text-right rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-6 hover:border-emerald-600/70 transition-colors space-y-2 cursor-pointer"
        >
          <FlaskConical className="w-5 h-5 text-emerald-700 dark:text-emerald-400" />
          <h3 className="text-base font-bold text-slate-900 dark:text-white">معمل المعادلات أوفلاين</h3>
          <p className="text-sm text-slate-600 dark:text-slate-300 leading-relaxed">
            اكتب المعادلة وعدّل الجدول وشوف النتيجة الفعلية واكتشف الأخطاء في لحظتها — كل ده محلي ومن غير أي إنترنت.
          </p>
        </button>

        <button
          type="button"
          onClick={() => onNavigate('notebook')}
          className="text-right rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-6 hover:border-emerald-600/70 transition-colors space-y-2 cursor-pointer"
        >
          <Bookmark className="w-5 h-5 text-emerald-700 dark:text-emerald-400" />
          <h3 className="text-base font-bold text-slate-900 dark:text-white">دفتر معادلاتي المهمة</h3>
          <p className="text-sm text-slate-600 dark:text-slate-300 leading-relaxed">
            احفظ المعادلات اللي بتحتاجها، قسمها في مجلدات، اكتب ملاحظاتك، وصدّر دفترك لملف Excel أو PDF.
          </p>
        </button>

        <button
          type="button"
          onClick={() => onNavigate('nested')}
          className="text-right rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-6 hover:border-emerald-600/70 transition-colors space-y-2 cursor-pointer"
        >
          <BookOpen className="w-5 h-5 text-emerald-700 dark:text-emerald-400" />
          <h3 className="text-base font-bold text-slate-900 dark:text-white">تفكيك المعادلات المركبة</h3>
          <p className="text-sm text-slate-600 dark:text-slate-300 leading-relaxed">
            افهم تركيب المعادلات الكبيرة زي{' '}
            <span dir="ltr" className="inline-block font-mono font-medium text-emerald-700 dark:text-emerald-400">
              INDEX + XMATCH + IFNA
            </span>{' '}
            طبقة طبقة ومن غير ما تتوه في الأقواس.
          </p>
        </button>
      </section>

      {/* All 13 Categories Grid */}
      <section className="space-y-5">
        <div className="flex items-end justify-between gap-4">
          <div>
            <h2 className="text-2xl font-bold text-slate-900 dark:text-white">تصنيفات معادلات Excel</h2>
            <p className="text-sm text-slate-500 dark:text-slate-400 mt-1">
              اختار أي قسم عشان تستكشف كل المعادلات اللي جواه حسب مستوى الصعوبة.
            </p>
          </div>
          <button
            type="button"
            onClick={() => onNavigate('library')}
            className="text-sm font-semibold text-emerald-700 dark:text-emerald-400 hover:underline whitespace-nowrap shrink-0 cursor-pointer"
          >
            عرض كل المعادلات
          </button>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
          {categories.map((cat) => {
            const count = formulas.filter((f) => f.categoryId === cat.id).length;
            return (
              <button
                key={cat.id}
                type="button"
                onClick={() => onSelectCategory(cat.id)}
                className="text-right rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 hover:border-emerald-600/70 transition-colors flex flex-col justify-between gap-3 cursor-pointer"
              >
                <div className="space-y-1.5">
                  <div className="flex items-center justify-between gap-2">
                    <h3 className="text-sm font-bold text-slate-900 dark:text-white">{cat.name}</h3>
                    <span className="text-xs text-slate-500 dark:text-slate-400 tabular-nums shrink-0">
                      {formatFormulaCount(count)}
                    </span>
                  </div>
                  <p className="text-xs text-slate-600 dark:text-slate-300 leading-relaxed">
                    {cat.description}
                  </p>
                </div>
                <span className="text-xs font-medium text-emerald-700 dark:text-emerald-400 inline-flex items-center gap-1">
                  افتح القسم
                  <ArrowLeft className="w-3.5 h-3.5" />
                </span>
              </button>
            );
          })}
        </div>
      </section>
    </div>
  );
}

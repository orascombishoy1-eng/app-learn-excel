import { useState, useMemo } from 'react';
import {
  ArrowRight,
  Bookmark,
  BookmarkCheck,
  FlaskConical,
  Search,
  AlertTriangle,
  Lightbulb,
  CheckCircle2,
  GitCompare,
  FolderOpen,
  FolderPlus,
  Check,
  X,
} from 'lucide-react';
import type {
  DifficultyLevel,
  ExcelFormula,
  FormulaCategory,
  FormulaExample,
  LearningStatus,
  NotebookFolder,
} from '../types/academy';
import { DIFFICULTY_LABELS, STATUS_LABELS, STATUS_ORDER } from '../types/academy';
import { DATASET_BY_ID } from '../data/datasets';
import { getFormulaExampleBank } from '../data/exampleBank';
import { FormulaCode, FormulaText } from './FormulaCode';
import { hasArabicText } from '../utils/formulaBidi';
import { SpreadsheetTable } from './SpreadsheetTable';

interface FormulaDetailViewProps {
  formula: ExcelFormula;
  category?: FormulaCategory;
  customExamples: FormulaExample[];
  isSaved: boolean;
  currentStatus?: LearningStatus;
  onBack: () => void;
  onSaveToNotebook: (formula: ExcelFormula) => void;
  onUpdateStatus: (formulaId: string, status: LearningStatus) => void;
  onTryInLab: (formulaStr: string, datasetId?: string) => void;
  onOpenFormulaByName: (name: string) => void;
  folders: NotebookFolder[];
  linkedFolderIds: string[];
  onToggleFormulaFolder: (folderId: string, formulaId: string) => void;
  onCreateAndLinkFolder: (name: string, formulaId: string) => void;
  onOpenFoldersPage: () => void;
}

export function FormulaDetailView({
  formula,
  category,
  customExamples,
  isSaved,
  currentStatus,
  onBack,
  onSaveToNotebook,
  onUpdateStatus,
  onTryInLab,
  onOpenFormulaByName,
  folders,
  linkedFolderIds,
  onToggleFormulaFolder,
  onCreateAndLinkFolder,
  onOpenFoldersPage,
}: FormulaDetailViewProps) {
  const [exQuery, setExQuery] = useState('');
  const [exLevel, setExLevel] = useState<'all' | DifficultyLevel>('all');
  const [exDomain, setExDomain] = useState<string>('all');
  const [visibleCount, setVisibleCount] = useState(12);
  const [folderQuery, setFolderQuery] = useState('');

  const matchingFolders = useMemo(() => {
    const q = folderQuery.trim().toLowerCase();
    if (!q) return folders;
    return folders.filter((fld) => fld.name.toLowerCase().includes(q));
  }, [folders, folderQuery]);

  const exactFolderExists = useMemo(() => {
    const q = folderQuery.trim().toLowerCase();
    if (!q) return true;
    return folders.some((fld) => fld.name.trim().toLowerCase() === q);
  }, [folders, folderQuery]);

  const allExamples = useMemo(
    () => getFormulaExampleBank(formula, customExamples),
    [formula, customExamples]
  );

  const domains = useMemo(() => {
    const s = new Set(allExamples.map((e) => e.domain));
    return Array.from(s);
  }, [allExamples]);

  const filteredExamples = useMemo(() => {
    return allExamples.filter((ex) => {
      if (exLevel !== 'all' && ex.level !== exLevel) return false;
      if (exDomain !== 'all' && ex.domain !== exDomain) return false;
      if (exQuery.trim()) {
        const q = exQuery.trim().toLowerCase();
        const blob = `${ex.title} ${ex.formula} ${ex.explanation} ${ex.domain}`.toLowerCase();
        if (!blob.includes(q)) return false;
      }
      return true;
    });
  }, [allExamples, exLevel, exDomain, exQuery]);

  const defaultDataset = DATASET_BY_ID[formula.defaultDatasetId] || DATASET_BY_ID.sales;

  return (
    <div className="space-y-8">
      {/* Top Breadcrumb & Back */}
      <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 dark:border-slate-800 pb-4">
        <button
          type="button"
          onClick={onBack}
          className="inline-flex items-center gap-1.5 text-sm font-medium text-slate-600 dark:text-slate-300 hover:text-emerald-700 dark:hover:text-emerald-400 cursor-pointer"
        >
          <ArrowRight className="w-4 h-4" />
          <span>رجوع للقائمة</span>
        </button>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() =>
              onTryInLab(
                formula.flagshipExamples[0]?.formula || `=${formula.name}()`,
                formula.defaultDatasetId
              )
            }
            className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] text-white px-4 py-2 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <FlaskConical className="w-3.5 h-3.5" />
            <span>جرّبها في المعمل</span>
          </button>
          <button
            type="button"
            onClick={() => onSaveToNotebook(formula)}
            className={`inline-flex items-center gap-1.5 rounded-lg border px-4 py-2 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
              isSaved
                ? 'border-emerald-600 bg-emerald-50 dark:bg-emerald-950/40 text-emerald-700 dark:text-emerald-400'
                : 'border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] text-slate-700 dark:text-slate-200 hover:border-emerald-600'
            }`}
          >
            {isSaved ? <BookmarkCheck className="w-3.5 h-3.5" /> : <Bookmark className="w-3.5 h-3.5" />}
            <span>{isSaved ? 'متضافة في معادلاتي' : 'ضيفها لدفتر معادلاتي'}</span>
          </button>
        </div>
      </div>

      {/* Hero Title Block */}
      <section className="space-y-4">
        <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 dark:text-slate-400">
          <span>{category?.name || formula.categoryId}</span>
          <span aria-hidden="true">·</span>
          <span>المستوى: {DIFFICULTY_LABELS[formula.difficulty]}</span>
          <span aria-hidden="true">·</span>
          <span>الإصدارات المدعومة: {formula.versions}</span>
          {formula.isPriority && (
            <>
              <span aria-hidden="true">·</span>
              <span className="font-semibold text-emerald-700 dark:text-emerald-400">
                من المعادلات المطلوبة والصعبة
              </span>
            </>
          )}
        </div>

        <h1 className="text-3xl sm:text-4xl font-bold text-slate-900 dark:text-white tracking-tight text-right">
          <span dir="ltr" className="inline-block font-mono">
            {formula.name}
          </span>
        </h1>
        <p className="text-lg text-slate-700 dark:text-slate-200 leading-relaxed max-w-3xl">
          {formula.shortDesc}
        </p>

        {formula.versionNote && (
          <div className="rounded-lg border border-amber-300/70 dark:border-amber-800/70 bg-amber-50/70 dark:bg-amber-950/30 p-3.5 flex items-start gap-2.5 text-sm text-amber-900 dark:text-amber-200">
            <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5 text-amber-600 dark:text-amber-400" />
            <span>{formula.versionNote}</span>
          </div>
        )}

        {/* Learning Status Switcher */}
        <div className="pt-2 flex flex-wrap items-center gap-2">
          <span className="text-xs font-medium text-slate-500 dark:text-slate-400">حالتك مع المعادلة:</span>
          {STATUS_ORDER.map((st) => {
            const active = currentStatus === st;
            return (
              <button
                key={st}
                type="button"
                onClick={() => onUpdateStatus(formula.id, st)}
                className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-colors cursor-pointer ${
                  active
                    ? 'bg-emerald-700 text-white'
                    : 'bg-slate-100 dark:bg-[#172320] text-slate-600 dark:text-slate-300 hover:bg-slate-200 dark:hover:bg-slate-800'
                }`}
              >
                {STATUS_LABELS[st]}
              </button>
            );
          })}
        </div>

        {/* Search & Link to Folders */}
        <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-4 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2 text-xs font-bold text-slate-800 dark:text-slate-100">
              <FolderOpen className="w-4 h-4 text-[#0F7652] dark:text-emerald-400 shrink-0" />
              <span>ربط المعادلة بمجلداتك ({linkedFolderIds.length})</span>
            </div>
            <button
              type="button"
              onClick={onOpenFoldersPage}
              className="text-xs font-semibold text-emerald-700 dark:text-emerald-400 hover:underline cursor-pointer"
            >
              إدارة وإنشاء المجلدات
            </button>
          </div>

          <div className="flex items-center gap-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50/70 dark:bg-[#0E1714] px-3 py-2 focus-within:border-emerald-600">
            <Search className="w-4 h-4 text-slate-400 shrink-0" />
            <input
              type="text"
              value={folderQuery}
              onChange={(e) => setFolderQuery(e.target.value)}
              placeholder="ابحث باسم المجلد لربط المعادلة بيه أو اكتب اسم مجلد جديد..."
              aria-label="بحث في المجلدات لربط المعادلة"
              className="w-full bg-transparent text-xs sm:text-sm text-slate-900 dark:text-white placeholder:text-slate-400 focus:outline-none"
            />
            {folderQuery && (
              <button
                type="button"
                onClick={() => setFolderQuery('')}
                aria-label="مسح بحث المجلدات"
                className="text-slate-400 hover:text-slate-700 dark:hover:text-white cursor-pointer"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {matchingFolders.map((fld) => {
              const linked = linkedFolderIds.includes(fld.id);
              return (
                <button
                  key={fld.id}
                  type="button"
                  onClick={() => onToggleFormulaFolder(fld.id, formula.id)}
                  className={`inline-flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-semibold transition-colors cursor-pointer ${
                    linked
                      ? 'border-emerald-600 bg-emerald-50 dark:bg-emerald-950/50 text-[#0F7652] dark:text-emerald-300'
                      : 'border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#172320] text-slate-700 dark:text-slate-300 hover:border-emerald-600'
                  }`}
                >
                  <span
                    className="w-2.5 h-2.5 rounded-sm shrink-0"
                    style={{ backgroundColor: fld.color || '#0F7652' }}
                  />
                  <span>{fld.name}</span>
                  {linked ? <Check className="w-3.5 h-3.5 shrink-0" /> : <FolderPlus className="w-3.5 h-3.5 opacity-60 shrink-0" />}
                </button>
              );
            })}

            {folderQuery.trim() && !exactFolderExists && (
              <button
                type="button"
                onClick={() => {
                  onCreateAndLinkFolder(folderQuery.trim(), formula.id);
                  setFolderQuery('');
                }}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] text-white px-3 py-1.5 text-xs font-semibold transition-colors cursor-pointer"
              >
                <FolderPlus className="w-3.5 h-3.5 shrink-0" />
                <span>إنشاء "{folderQuery.trim()}" وربط المعادلة</span>
              </button>
            )}

            {matchingFolders.length === 0 && !folderQuery.trim() && (
              <p className="text-xs text-slate-500 dark:text-slate-400">
                لسه مفيش مجلدات — اكتب اسم مجلد في المربع فوق عشان تنشئه وتربط المعادلة بيه فوراً.
              </p>
            )}
          </div>
        </div>
      </section>

      {/* Syntax & Detailed Explanation */}
      <section className="grid grid-cols-1 lg:grid-cols-12 gap-6">
        <div className="lg:col-span-7 space-y-5">
          <div className="space-y-2">
            <h2 className="text-lg font-bold text-slate-900 dark:text-white">الصيغة الأساسية (Syntax)</h2>
            <FormulaCode formula={`=${formula.syntax}`} />
          </div>

          {formula.alternateSyntaxes && formula.alternateSyntaxes.length > 0 && (
            <div className="space-y-3 pt-1">
              <div className="space-y-0.5">
                <h3 className="text-sm font-bold text-slate-900 dark:text-white">
                  صيغ إضافية للمعادلة ({formula.alternateSyntaxes.length})
                </h3>
                <p className="text-xs text-slate-500 dark:text-slate-400">
                  المعادلة دي ليها أكتر من صيغة كتابة في Excel حسب نوع الاستخدام — اختار الصيغة الأنسب لحالتك:
                </p>
              </div>
              <div className="space-y-3">
                {formula.alternateSyntaxes.map((variant, idx) => (
                  <div
                    key={idx}
                    className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-4 space-y-2.5"
                  >
                    <p className="text-xs font-bold text-emerald-700 dark:text-emerald-400">
                      {variant.label}
                    </p>
                    <FormulaCode formula={`=${variant.syntax}`} compact />
                    <p className="text-xs sm:text-sm text-slate-600 dark:text-slate-300 leading-relaxed">
                      {variant.description}
                    </p>
                    {variant.example && (
                      <div className="flex flex-wrap items-center justify-between gap-2 pt-1.5 border-t border-slate-100 dark:border-slate-800">
                        <code className="formula-ltr text-xs text-slate-700 dark:text-slate-200 bg-slate-50 dark:bg-[#0D1613] px-2 py-1 rounded max-w-full overflow-x-auto">
                          <FormulaText formula={variant.example} colored={false} />
                        </code>
                        <button
                          type="button"
                          onClick={() => onTryInLab(variant.example!, formula.defaultDatasetId)}
                          className="text-xs font-semibold text-emerald-700 dark:text-emerald-400 hover:underline whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          جرّبها في المعمل
                        </button>
                      </div>
                    )}
                  </div>
                ))}
              </div>
            </div>
          )}

          <div className="space-y-2">
            <h2 className="text-lg font-bold text-slate-900 dark:text-white">الشرح بالتفصيل بالمصري</h2>
            <p className="text-sm sm:text-base text-slate-700 dark:text-slate-300 leading-8">
              {formula.detailedDesc}
            </p>
          </div>
        </div>

        <div className="lg:col-span-5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-3">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">أشهر الاستخدامات العملية</h2>
          <ul className="space-y-2 text-sm text-slate-700 dark:text-slate-300">
            {formula.useCases.map((u, idx) => (
              <li key={idx} className="flex items-start gap-2">
                <CheckCircle2 className="w-4 h-4 text-emerald-600 dark:text-emerald-400 shrink-0 mt-1" />
                <span>{u}</span>
              </li>
            ))}
          </ul>
        </div>
      </section>

      {/* Parameters Table */}
      <section className="space-y-3">
        <h2 className="text-xl font-bold text-slate-900 dark:text-white">شرح معاملات المعادلة</h2>
        {formula.parameters.length === 0 ? (
          <p className="text-sm text-slate-600 dark:text-slate-400">
            المعادلة دي مش بتاخد أي معاملات جوه القوسين — بتتكتب فاضية كده: <code className="formula-ltr font-semibold">={formula.name}()</code>
          </p>
        ) : (
          <div className="overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19]">
            <table className="w-full text-right text-sm">
              <thead className="bg-slate-50 dark:bg-[#172320] text-slate-600 dark:text-slate-300 text-xs">
                <tr>
                  <th className="px-4 py-3 font-semibold">المعامل</th>
                  <th className="px-4 py-3 font-semibold">الحالة</th>
                  <th className="px-4 py-3 font-semibold">بيعمل إيه بالمصري</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                {formula.parameters.map((p) => (
                  <tr key={p.name}>
                    <td className="px-4 py-3 font-mono text-emerald-700 dark:text-emerald-400 font-semibold whitespace-nowrap" dir="ltr">
                      {p.name}
                    </td>
                    <td className="px-4 py-3 text-xs text-slate-500 dark:text-slate-400 whitespace-nowrap">
                      {p.required ? 'إجباري' : 'اختياري'}
                    </td>
                    <td className="px-4 py-3 text-slate-700 dark:text-slate-300 leading-relaxed">
                      {p.description}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>

      {/* Default Sample Dataset */}
      <section className="space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="text-xl font-bold text-slate-900 dark:text-white">
              جدول بيانات تطبيقي: {defaultDataset.title}
            </h2>
            <p className="text-sm text-slate-500 dark:text-slate-400">{defaultDataset.description}</p>
          </div>
        </div>
        <SpreadsheetTable rows={defaultDataset.rows} compact />
      </section>

      {/* Tips, Common Errors & Alternatives */}
      <section className="grid grid-cols-1 lg:grid-cols-3 gap-5">
        <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-3">
          <div className="flex items-center gap-2 text-emerald-700 dark:text-emerald-400 font-bold text-base">
            <Lightbulb className="w-4 h-4" />
            <span>نصائح تهمك</span>
          </div>
          <ul className="space-y-2.5 text-sm text-slate-700 dark:text-slate-300 leading-relaxed">
            {formula.tips.map((t, i) => (
              <li key={i} className="border-b border-slate-100 dark:border-slate-800 last:border-b-0 pb-2 last:pb-0">
                {t}
              </li>
            ))}
          </ul>
        </div>

        <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-3">
          <div className="flex items-center gap-2 text-red-600 dark:text-red-400 font-bold text-base">
            <AlertTriangle className="w-4 h-4" />
            <span>الأخطاء الشائعة وحلها</span>
          </div>
          <div className="space-y-3 text-sm">
            {formula.commonErrors.map((err, i) => (
              <div key={i} className="space-y-1 border-b border-slate-100 dark:border-slate-800 last:border-b-0 pb-2.5 last:pb-0">
                <p className="font-mono font-bold text-red-600 dark:text-red-400 text-xs" dir="ltr">
                  {err.code}
                </p>
                <p className="text-slate-700 dark:text-slate-300">السبب: {err.reason}</p>
                <p className="text-emerald-700 dark:text-emerald-400 text-xs font-medium">الحل: {err.fix}</p>
              </div>
            ))}
          </div>
        </div>

        <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-3">
          <div className="flex items-center gap-2 text-sky-700 dark:text-sky-400 font-bold text-base">
            <GitCompare className="w-4 h-4" />
            <span>المعادلات البديلة والفرق بينها</span>
          </div>
          <div className="space-y-3 text-sm">
            {formula.alternatives.map((alt, i) => (
              <div key={i} className="space-y-1 border-b border-slate-100 dark:border-slate-800 last:border-b-0 pb-2.5 last:pb-0">
                <button
                  type="button"
                  onClick={() => onOpenFormulaByName(alt.name.split(' ')[0])}
                  className="font-mono font-bold text-sky-700 dark:text-sky-400 hover:underline cursor-pointer"
                  dir="ltr"
                >
                  {alt.name}
                </button>
                <p className="text-slate-600 dark:text-slate-300 text-xs leading-relaxed">{alt.diff}</p>
              </div>
            ))}
          </div>
        </div>
      </section>

      {/* 50+ Diverse Example Bank */}
      <section className="space-y-5 pt-4 border-t border-slate-200 dark:border-slate-800">
        <div className="flex flex-col md:flex-row md:items-end justify-between gap-4">
          <div className="space-y-1">
            <h2 className="text-2xl font-bold text-slate-900 dark:text-white">
              بنك الأمثلة المتنوعة ({allExamples.length} مثال حقيقي)
            </h2>
            <p className="text-sm text-slate-500 dark:text-slate-400">
              كل نتيجة هنا محسوبة فعلياً بمحرك معادلات حقيقي على بيانات مختلفة من مجالات شغل متنوعة.
            </p>
          </div>
          <p className="text-xs font-medium text-slate-500 dark:text-slate-400 tabular-nums">
            المعروض: {Math.min(visibleCount, filteredExamples.length)} من {filteredExamples.length}
          </p>
        </div>

        {/* Example Bank Filters */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
          <div className="flex items-center gap-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2">
            <Search className="w-4 h-4 text-slate-400 shrink-0" />
            <input
              type="text"
              value={exQuery}
              onChange={(e) => {
                setExQuery(e.target.value);
                setVisibleCount(12);
              }}
              placeholder="ابحث جوه الأمثلة..."
              className="w-full bg-transparent text-sm text-slate-900 dark:text-white focus:outline-none"
            />
          </div>

          <select
            value={exDomain}
            onChange={(e) => {
              setExDomain(e.target.value);
              setVisibleCount(12);
            }}
            aria-label="تصفية الأمثلة حسب المجال"
            className="rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2 text-sm text-slate-800 dark:text-slate-100 focus:outline-none"
          >
            <option value="all">كل المجالات ({domains.length})</option>
            {domains.map((d) => (
              <option key={d} value={d}>
                {d}
              </option>
            ))}
          </select>

          <select
            value={exLevel}
            onChange={(e) => {
              setExLevel(e.target.value as 'all' | DifficultyLevel);
              setVisibleCount(12);
            }}
            aria-label="تصفية الأمثلة حسب الصعوبة"
            className="rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2 text-sm text-slate-800 dark:text-slate-100 focus:outline-none"
          >
            <option value="all">كل المستويات</option>
            <option value="beginner">مبتدئ</option>
            <option value="intermediate">متوسط</option>
            <option value="advanced">متقدم</option>
            <option value="pro">محترف</option>
          </select>
        </div>

        {/* Example Cards */}
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
          {filteredExamples.slice(0, visibleCount).map((ex, idx) => (
            <div
              key={ex.id}
              className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-3 flex flex-col justify-between"
            >
              <div className="space-y-3">
                <div className="flex items-start justify-between gap-3">
                  <div className="space-y-1">
                    <p className="text-xs text-slate-500 dark:text-slate-400">
                      مثال {idx + 1} · {ex.domain} · {DIFFICULTY_LABELS[ex.level]}
                    </p>
                    <h3 className="text-sm font-bold text-slate-900 dark:text-white leading-snug">
                      {ex.title}
                    </h3>
                  </div>
                  <button
                    type="button"
                    onClick={() => onTryInLab(ex.formula, ex.datasetId || formula.defaultDatasetId)}
                    className="text-xs font-semibold text-emerald-700 dark:text-emerald-400 hover:underline whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    جرّبه
                  </button>
                </div>

                <FormulaCode formula={ex.formula} compact />

                {ex.inlineTable && <SpreadsheetTable rows={ex.inlineTable} compact />}

                <div className="flex flex-wrap items-center gap-2 text-xs">
                  <span className="text-slate-500 dark:text-slate-400 font-medium">النتيجة الفعلية:</span>
                  {hasArabicText(ex.expectedResult) ? (
                    <bdi
                      dir="auto"
                      className="font-bold text-emerald-700 dark:text-emerald-400 bg-emerald-50 dark:bg-emerald-950/40 px-2 py-0.5 rounded max-w-full overflow-x-auto whitespace-pre-wrap"
                    >
                      {ex.expectedResult}
                    </bdi>
                  ) : (
                    <code className="formula-ltr font-bold text-emerald-700 dark:text-emerald-400 bg-emerald-50 dark:bg-emerald-950/40 px-2 py-0.5 rounded max-w-full overflow-x-auto whitespace-pre-wrap">
                      {ex.expectedResult}
                    </code>
                  )}
                </div>

                <p className="text-xs text-slate-600 dark:text-slate-300 leading-relaxed">
                  {ex.explanation}
                </p>

                {ex.steps.length > 0 && (
                  <ol className="text-xs text-slate-500 dark:text-slate-400 space-y-1 list-decimal list-inside">
                    {ex.steps.map((s, sIdx) => (
                      <li key={sIdx}>{s}</li>
                    ))}
                  </ol>
                )}
              </div>
            </div>
          ))}
        </div>

        {visibleCount < filteredExamples.length && (
          <div className="flex justify-center gap-3 pt-2">
            <button
              type="button"
              onClick={() => setVisibleCount((c) => Math.min(filteredExamples.length, c + 15))}
              className="rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] hover:border-emerald-600 px-5 py-2.5 text-sm font-semibold text-slate-800 dark:text-slate-100 cursor-pointer"
            >
              اعرض أمثلة أكتر ({filteredExamples.length - visibleCount} متبقي)
            </button>
            <button
              type="button"
              onClick={() => setVisibleCount(filteredExamples.length)}
              className="rounded-lg px-4 py-2.5 text-sm font-medium text-emerald-700 dark:text-emerald-400 hover:underline cursor-pointer"
            >
              اعرض الـ {filteredExamples.length} مثال كلهم
            </button>
          </div>
        )}
      </section>
    </div>
  );
}

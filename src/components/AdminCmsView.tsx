import { useState } from 'react';
import { Plus, Trash2, Download, Upload, RotateCcw, Check } from 'lucide-react';
import type {
  AcademyDatabaseState,
  DifficultyLevel,
  ExcelFormula,
  FormulaCategory,
  FormulaExample,
} from '../types/academy';
import { DIFFICULTY_LABELS } from '../types/academy';
import { buildFullBackupJsonBlob, exportFullBackupJson } from '../utils/excelExport';
import { GoogleDriveExportButton } from './GoogleDriveExportButton';
import { InlineFormulaInput } from './InlineFormulaInput';

interface AdminCmsViewProps {
  formulas: ExcelFormula[];
  categories: FormulaCategory[];
  dbState: AcademyDatabaseState;
  onAddFormula: (f: ExcelFormula) => void;
  onDeleteFormula: (id: string) => void;
  onAddExample: (formulaId: string, ex: FormulaExample) => void;
  onAddCategory: (cat: FormulaCategory) => void;
  onImportState: (next: AcademyDatabaseState) => void;
  onResetAll: () => void;
}

export function AdminCmsView({
  formulas,
  categories,
  dbState,
  onAddFormula,
  onDeleteFormula,
  onAddExample,
  onAddCategory,
  onImportState,
  onResetAll,
}: AdminCmsViewProps) {
  const [tab, setTab] = useState<'formulas' | 'examples' | 'categories' | 'backup'>('formulas');
  const [notice, setNotice] = useState('');

  // New formula form
  const [name, setName] = useState('');
  const [catId, setCatId] = useState(categories[0]?.id || 'math');
  const [difficulty, setDifficulty] = useState<DifficultyLevel>('intermediate');
  const [isPriority, setIsPriority] = useState(false);
  const [versions, setVersions] = useState('Excel 365 / 2021 / 2019');
  const [syntax, setSyntax] = useState('');
  const [shortDesc, setShortDesc] = useState('');
  const [detailedDesc, setDetailedDesc] = useState('');

  // New example form
  const [targetFormulaId, setTargetFormulaId] = useState(formulas[0]?.id || 'SUMIFS');
  const [exTitle, setExTitle] = useState('');
  const [exDomain, setExDomain] = useState('مبيعات');
  const [exLevel, setExLevel] = useState<DifficultyLevel>('intermediate');
  const [exFormula, setExFormula] = useState('=');
  const [exResult, setExResult] = useState('');
  const [exExpl, setExExpl] = useState('');

  // New category form
  const [newCatName, setNewCatName] = useState('');
  const [newCatDesc, setNewCatDesc] = useState('');

  const flash = (msg: string) => {
    setNotice(msg);
    setTimeout(() => setNotice(''), 2800);
  };

  const handleCreateFormula = (e: React.FormEvent) => {
    e.preventDefault();
    if (!name.trim() || !shortDesc.trim()) return;
    const id = name.trim().toUpperCase();
    const f: ExcelFormula = {
      id,
      name: id,
      categoryId: catId,
      isPriority,
      difficulty,
      versions: versions.trim() || 'كل إصدارات Excel',
      shortDesc: shortDesc.trim(),
      detailedDesc: detailedDesc.trim() || shortDesc.trim(),
      syntax: syntax.trim() || `${id}(value)`,
      parameters: [{ name: 'value', required: true, description: 'القيمة أو النطاق المطلوب.' }],
      useCases: [shortDesc.trim()],
      tips: ['راجع توافق إصدار Excel قبل مشاركة الملف.'],
      commonErrors: [{ code: '#VALUE!', reason: 'نوع البيانات غير مناسب.', fix: 'راجع المدخلات.' }],
      alternatives: [],
      keywords: [id.toLowerCase(), shortDesc.trim()],
      defaultDatasetId: 'sales',
      flagshipExamples: [],
      isCustom: true,
    };
    onAddFormula(f);
    setName('');
    setSyntax('');
    setShortDesc('');
    setDetailedDesc('');
    flash(`تم إضافة المعادلة ${id} بنجاح!`);
  };

  const handleCreateExample = (e: React.FormEvent) => {
    e.preventDefault();
    if (!exTitle.trim() || !exFormula.trim()) return;
    const ex: FormulaExample = {
      id: `cex-${Date.now()}`,
      title: exTitle.trim(),
      domain: exDomain.trim() || 'عام',
      level: exLevel,
      formula: exFormula.trim(),
      expectedResult: exResult.trim() || '—',
      steps: ['افتح المعادلة في المعمل عشان تتأكد من الحساب الفعلي.'],
      explanation: exExpl.trim() || exTitle.trim(),
      isCustom: true,
    };
    onAddExample(targetFormulaId, ex);
    setExTitle('');
    setExFormula('=');
    setExResult('');
    setExExpl('');
    flash(`اتضاف المثال الجديد لصفحة ${targetFormulaId}!`);
  };

  const handleCreateCategory = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newCatName.trim()) return;
    const cat: FormulaCategory = {
      id: `cat-${Date.now()}`,
      name: newCatName.trim(),
      description: newCatDesc.trim() || 'تصنيف مخصص أضفته من لوحة التحكم.',
      iconName: 'Folder',
    };
    onAddCategory(cat);
    setNewCatName('');
    setNewCatDesc('');
    flash(`تم إنشاء تصنيف "${cat.name}"!`);
  };

  const handleImportJson = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text) as AcademyDatabaseState;
      onImportState(parsed);
      flash('تم استيراد النسخة الاحتياطية بنجاح!');
    } catch {
      flash('الملف ده مش نسخة احتياطية JSON سليمة.');
    }
  };

  return (
    <div className="space-y-6">
      <div className="border-b border-slate-200 dark:border-slate-800 pb-4 space-y-1">
        <p className="text-xs font-semibold text-emerald-700 dark:text-emerald-400">
          إدارة المحتوى وقاعدة البيانات
        </p>
        <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">لوحة التحكم</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300">
          ضيف وعدّل واحذف المعادلات والأمثلة والتصنيفات بسهولة ومن غير ما تلمس الكود، مع حفظ تلقائي ونسخ احتياطي.
        </p>
      </div>

      {notice && (
        <div className="rounded-lg border border-emerald-300 dark:border-emerald-800 bg-emerald-50 dark:bg-emerald-950/40 px-4 py-2.5 text-sm font-medium text-emerald-800 dark:text-emerald-200 flex items-center gap-2">
          <Check className="w-4 h-4" />
          <span>{notice}</span>
        </div>
      )}

      {/* Tabs */}
      <div className="flex flex-wrap items-center gap-1.5">
        {[
          { id: 'formulas', label: `المعادلات (${formulas.length})` },
          { id: 'examples', label: 'إضافة أمثلة' },
          { id: 'categories', label: `التصنيفات (${categories.length})` },
          { id: 'backup', label: 'استيراد وتصدير' },
        ].map((t) => (
          <button
            key={t.id}
            type="button"
            onClick={() => setTab(t.id as typeof tab)}
            className={`px-4 py-2 rounded-lg text-xs font-semibold cursor-pointer whitespace-nowrap ${
              tab === t.id
                ? 'bg-[#0F7652] text-white'
                : 'bg-slate-100 dark:bg-[#172320] text-slate-700 dark:text-slate-300'
            }`}
          >
            {t.label}
          </button>
        ))}
      </div>

      {tab === 'formulas' && (
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
          <form
            onSubmit={handleCreateFormula}
            className="lg:col-span-5 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-3 h-fit"
          >
            <h2 className="text-base font-bold text-slate-900 dark:text-white flex items-center gap-1.5">
              <Plus className="w-4 h-4 text-emerald-700" />
              <span>إضافة معادلة جديدة</span>
            </h2>

            <input
              type="text"
              dir="ltr"
              required
              value={name}
              onChange={(e) => setName(e.target.value)}
              placeholder="اسم الدالة بالإنجليزي (مثلاً TEXTSPLIT)"
              className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm"
            />
            <div className="flex items-center rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 focus-within:border-emerald-600">
              <InlineFormulaInput
                value={syntax}
                onChange={setSyntax}
                placeholder="الصيغة الأساسية TEXTSPLIT(text, col_delimiter)"
                ariaLabel="الصيغة الأساسية للمعادلة"
                className="text-xs"
              />
            </div>
            <div className="grid grid-cols-2 gap-2">
              <select
                value={catId}
                onChange={(e) => setCatId(e.target.value)}
                className="rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-2.5 py-2 text-xs"
              >
                {categories.map((c) => (
                  <option key={c.id} value={c.id}>
                    {c.name}
                  </option>
                ))}
              </select>
              <select
                value={difficulty}
                onChange={(e) => setDifficulty(e.target.value as DifficultyLevel)}
                className="rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-2.5 py-2 text-xs"
              >
                <option value="beginner">مبتدئ</option>
                <option value="intermediate">متوسط</option>
                <option value="advanced">متقدم</option>
                <option value="pro">محترف</option>
              </select>
            </div>
            <input
              type="text"
              value={versions}
              onChange={(e) => setVersions(e.target.value)}
              placeholder="إصدارات Excel المدعومة"
              className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-xs"
            />
            <input
              type="text"
              required
              value={shortDesc}
              onChange={(e) => setShortDesc(e.target.value)}
              placeholder="وصف مختصر بالعامية المصرية *"
              className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm"
            />
            <textarea
              rows={3}
              value={detailedDesc}
              onChange={(e) => setDetailedDesc(e.target.value)}
              placeholder="الشرح التفصيلي بالعامية المصرية..."
              className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm"
            />
            <label className="flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300 cursor-pointer">
              <input
                type="checkbox"
                checked={isPriority}
                onChange={(e) => setIsPriority(e.target.checked)}
                className="rounded accent-emerald-700"
              />
              <span>حطها جوه قسم "المعادلات المطلوبة والصعبة"</span>
            </label>
            <button
              type="submit"
              className="w-full rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] py-2.5 text-sm font-semibold text-white cursor-pointer"
            >
              إضافة المعادلة للمكتبة
            </button>
          </form>

          <div className="lg:col-span-7 rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] overflow-hidden">
            <div className="max-h-[540px] overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800">
              {formulas.slice(0, 120).map((f) => (
                <div key={f.id} className="flex items-center justify-between gap-3 px-4 py-3 text-sm">
                  <div className="min-w-0">
                    <div className="flex items-center gap-2">
                      <span className="font-mono font-bold text-emerald-700 dark:text-emerald-400" dir="ltr">
                        {f.name}
                      </span>
                      <span className="text-xs text-slate-400">
                        · {DIFFICULTY_LABELS[f.difficulty]} {f.isCustom ? '· مضافة' : ''}
                      </span>
                    </div>
                    <p className="text-xs text-slate-600 dark:text-slate-400 truncate">{f.shortDesc}</p>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      onDeleteFormula(f.id);
                      flash(`تم حذف ${f.name}`);
                    }}
                    aria-label={`حذف ${f.name}`}
                    className="p-1.5 rounded-md text-slate-400 hover:text-red-600 hover:bg-red-50 dark:hover:bg-red-950/40 shrink-0 cursor-pointer"
                  >
                    <Trash2 className="w-4 h-4" />
                  </button>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {tab === 'examples' && (
        <form
          onSubmit={handleCreateExample}
          className="max-w-xl rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-6 space-y-3"
        >
          <h2 className="text-base font-bold text-slate-900 dark:text-white">إضافة مثال مخصص لأي معادلة</h2>
          <select
            value={targetFormulaId}
            onChange={(e) => setTargetFormulaId(e.target.value)}
            className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2 text-sm"
          >
            {formulas.map((f) => (
              <option key={f.id} value={f.id}>
                {f.name}
              </option>
            ))}
          </select>
          <input
            type="text"
            required
            value={exTitle}
            onChange={(e) => setExTitle(e.target.value)}
            placeholder="عنوان المثال بالمصري *"
            className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm"
          />
          <div className="grid grid-cols-2 gap-2">
            <input
              type="text"
              value={exDomain}
              onChange={(e) => setExDomain(e.target.value)}
              placeholder="المجال (مثلاً مقاولات)"
              className="rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm"
            />
            <select
              value={exLevel}
              onChange={(e) => setExLevel(e.target.value as DifficultyLevel)}
              className="rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2 text-sm"
            >
              <option value="beginner">مبتدئ</option>
              <option value="intermediate">متوسط</option>
              <option value="advanced">متقدم</option>
              <option value="pro">محترف</option>
            </select>
          </div>
          <div className="flex items-center rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-[#0D1613] px-3 py-2 focus-within:border-emerald-600">
            <InlineFormulaInput
              value={exFormula}
              onChange={setExFormula}
              placeholder="=SUMIFS(...)"
              required
              ariaLabel="صيغة المثال المخصص"
              className="text-sm"
            />
          </div>
          <input
            type="text"
            value={exResult}
            onChange={(e) => setExResult(e.target.value)}
            placeholder="النتيجة المتوقعة"
            className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm"
          />
          <textarea
            rows={2}
            value={exExpl}
            onChange={(e) => setExExpl(e.target.value)}
            placeholder="شرح مختصر للنتيجة..."
            className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm"
          />
          <button
            type="submit"
            className="rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] px-5 py-2.5 text-sm font-semibold text-white cursor-pointer"
          >
            إضافة المثال لبنك الأمثلة
          </button>
        </form>
      )}

      {tab === 'categories' && (
        <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
          <form
            onSubmit={handleCreateCategory}
            className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-3 h-fit"
          >
            <h2 className="text-base font-bold text-slate-900 dark:text-white">تصنيف جديد</h2>
            <input
              type="text"
              required
              value={newCatName}
              onChange={(e) => setNewCatName(e.target.value)}
              placeholder="اسم التصنيف"
              className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm"
            />
            <textarea
              rows={2}
              value={newCatDesc}
              onChange={(e) => setNewCatDesc(e.target.value)}
              placeholder="وصف التصنيف"
              className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm"
            />
            <button
              type="submit"
              className="rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] px-4 py-2 text-sm font-semibold text-white cursor-pointer"
            >
              إضافة التصنيف
            </button>
          </form>

          <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] divide-y divide-slate-100 dark:divide-slate-800">
            {categories.map((c) => (
              <div key={c.id} className="px-4 py-3 flex items-center justify-between text-sm">
                <div>
                  <p className="font-bold text-slate-900 dark:text-white">{c.name}</p>
                  <p className="text-xs text-slate-500 dark:text-slate-400">{c.description}</p>
                </div>
                <span className="text-xs text-slate-400 tabular-nums shrink-0">
                  {formulas.filter((f) => f.categoryId === c.id).length}
                </span>
              </div>
            ))}
          </div>
        </div>
      )}

      {tab === 'backup' && (
        <div className="max-w-xl rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-6 space-y-5">
          <div className="space-y-2">
            <h2 className="text-base font-bold text-slate-900 dark:text-white">تصدير واستيراد نسخة احتياطية كاملة</h2>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              بيشمل معادلاتك المضافة، الأمثلة، الملاحظات، المجلدات، وسجل التقدم.
            </p>
          </div>
          <div className="flex flex-wrap gap-3">
            <button
              type="button"
              onClick={() => exportFullBackupJson(dbState)}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] px-4 py-2.5 text-xs font-semibold text-white cursor-pointer"
            >
              <Download className="w-4 h-4" />
              <span>تحميل نسخة JSON</span>
            </button>
            <GoogleDriveExportButton
              label="رفع نسخة لـ Google Drive"
              fileName={`excel_academy_backup_${new Date().toISOString().slice(0, 10)}.json`}
              mimeType="application/json"
              getBlob={() => buildFullBackupJsonBlob(dbState)}
              description="سيتم رفع نسخة احتياطية كاملة (المعادلات، المجلدات، الملاحظات، وسجل التقدم) بصيغة JSON إلى Google Drive."
              className="py-2.5"
            />
            <label className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 dark:border-slate-700 px-4 py-2.5 text-xs font-semibold cursor-pointer hover:border-emerald-600">
              <Upload className="w-4 h-4" />
              <span>استيراد نسخة JSON</span>
              <input type="file" accept=".json" onChange={handleImportJson} className="hidden" />
            </label>
            <button
              type="button"
              onClick={() => {
                onResetAll();
                flash('رجعت قاعدة البيانات للوضع الافتراضي.');
              }}
              className="inline-flex items-center gap-1.5 rounded-lg border border-red-300 dark:border-red-800 text-red-600 dark:text-red-400 px-4 py-2.5 text-xs font-semibold cursor-pointer"
            >
              <RotateCcw className="w-4 h-4" />
              <span>إعادة ضبط المصنع</span>
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

import { useState, useMemo, useRef } from 'react';
import {
  Play,
  Download,
  Upload,
  RotateCcw,
  Wrench,
  AlertCircle,
  CheckCircle2,
  Bookmark,
  ArrowRight,
  Copy,
  Check,
} from 'lucide-react';
import type { CellPrimitive, ExcelFormula } from '../types/academy';
import { SAMPLE_DATASETS, DATASET_BY_ID } from '../data/datasets';
import labBanner from '../assets/images/formula_lab_banner_1797853511189.jpg';
import {
  evaluateFormula,
  detectActiveFunctionCall,
  suggestFormulaFix,
} from '../engine/formulaEngine';
import { exportSheetToXlsx, importXlsxToRows } from '../utils/excelExport';
import {
  convertFormulaToSemicolon,
  hasArabicText,
  hasOutsideQuoteComma,
  parseOuterFormulaCall,
} from '../utils/formulaBidi';
import { FormulaText } from './FormulaCode';
import {
  InlineFormulaInput,
  type InlineFormulaInputHandle,
} from './InlineFormulaInput';
import { SpreadsheetTable } from './SpreadsheetTable';

interface FormulaLabViewProps {
  formulas: ExcelFormula[];
  initialFormula?: string;
  initialDatasetId?: string;
  returnFormulaName?: string;
  onReturnToFormula?: () => void;
  onSaveCustomToNotebook: (formulaStr: string, title: string) => void;
  onLogLabRun: (formulaStr: string) => void;
}

export function FormulaLabView({
  formulas,
  initialFormula,
  initialDatasetId,
  returnFormulaName,
  onReturnToFormula,
  onSaveCustomToNotebook,
  onLogLabRun,
}: FormulaLabViewProps) {
  const startDs = DATASET_BY_ID[initialDatasetId || 'sales'] || SAMPLE_DATASETS[0];
  const [datasetId, setDatasetId] = useState(startDs.id);
  const [rows, setRows] = useState<CellPrimitive[][]>(() =>
    startDs.rows.map((r) => [...r])
  );
  const [formulaInput, setFormulaInput] = useState(
    initialFormula || startDs.suggestedFormulas?.[0] || '=SUMIF(A2:A9,"أحمد علي",D2:D9)'
  );
  const [cursorPos, setCursorPos] = useState(formulaInput.length);
  const [copiedMode, setCopiedMode] = useState<'comma' | 'semi' | null>(null);
  const [fixNotes, setFixNotes] = useState<string[]>([]);
  const [uploadError, setUploadError] = useState('');
  const inputRef = useRef<InlineFormulaInputHandle>(null);
  const fileRef = useRef<HTMLInputElement>(null);

  const evalResult = useMemo(
    () => evaluateFormula(formulaInput, rows),
    [formulaInput, rows]
  );

  const activeCall = useMemo(
    () => detectActiveFunctionCall(formulaInput, cursorPos),
    [formulaInput, cursorPos]
  );

  const activeFormulaDoc = useMemo(() => {
    if (!activeCall) return null;
    return formulas.find((f) => f.name === activeCall.name) || null;
  }, [activeCall, formulas]);

  const outerCall = useMemo(
    () => parseOuterFormulaCall(formulaInput),
    [formulaInput]
  );

  const outerFormulaDoc = useMemo(() => {
    if (!outerCall) return null;
    return formulas.find((f) => f.name.toUpperCase() === outerCall.fnName) || null;
  }, [outerCall, formulas]);

  const showArabicOrderBreakdown =
    hasArabicText(formulaInput) && Boolean(outerCall && outerCall.args.length >= 2);
  const canCopySemi = hasOutsideQuoteComma(formulaInput);

  const handleCopyLabFormula = (mode: 'comma' | 'semi') => {
    const payload = mode === 'semi' ? convertFormulaToSemicolon(formulaInput) : formulaInput;
    navigator.clipboard?.writeText(payload).catch(() => {});
    setCopiedMode(mode);
    setTimeout(() => setCopiedMode(null), 1600);
  };

  // Autocomplete suggestion for current word being typed
  const autocompleteSuggestions = useMemo(() => {
    const beforeCursor = formulaInput.slice(0, cursorPos);
    const m = beforeCursor.match(/([A-Za-z.]{2,})$/);
    if (!m) return [];
    const prefix = m[1].toUpperCase();
    return formulas.filter((f) => f.name.startsWith(prefix) && f.name !== prefix).slice(0, 6);
  }, [formulaInput, cursorPos, formulas]);

  const handleSelectDataset = (id: string) => {
    const ds = DATASET_BY_ID[id];
    if (!ds) return;
    setDatasetId(id);
    setRows(ds.rows.map((r) => [...r]));
    if (ds.suggestedFormulas?.[0]) setFormulaInput(ds.suggestedFormulas[0]);
    setFixNotes([]);
    setUploadError('');
  };

  const handleCellChange = (rIdx: number, cIdx: number, val: CellPrimitive) => {
    setRows((prev) => {
      const next = prev.map((r) => [...r]);
      next[rIdx][cIdx] = val;
      return next;
    });
  };

  const handleApplySuggestion = (fnName: string) => {
    const before = formulaInput.slice(0, cursorPos).replace(/([A-Za-z.]+)$/, '');
    const after = formulaInput.slice(cursorPos);
    const next = `${before}${fnName}(${after}`;
    const nextCursor = (before + fnName + '(').length;
    setFormulaInput(next);
    setCursorPos(nextCursor);
    requestAnimationFrame(() => {
      inputRef.current?.focusAtOffset(nextCursor);
    });
  };

  const handleAutoFix = () => {
    const { fixed, notes } = suggestFormulaFix(formulaInput);
    setFormulaInput(fixed);
    setFixNotes(notes.length > 0 ? notes : ['المعادلة شكلها مظبوط! لو لسه في غلطة راجع أسماء الخلايا والنطاقات.']);
  };

  const handleImportExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setUploadError('');
    try {
      const imported = await importXlsxToRows(file);
      if (imported.length === 0) {
        setUploadError('الملف فاضي أو مفيهوش بيانات مفهومة.');
        return;
      }
      setRows(imported);
    } catch {
      setUploadError('مش قادرين نقرأ الملف ده. اتأكد إنه بصيغة .xlsx أو .csv سليمة.');
    }
  };

  const activeDs = DATASET_BY_ID[datasetId] || SAMPLE_DATASETS[0];

  return (
    <div className="space-y-6">
      {returnFormulaName && onReturnToFormula && (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-emerald-700/25 dark:border-emerald-500/30 bg-emerald-50/80 dark:bg-emerald-950/35 px-4 py-3">
          <button
            type="button"
            onClick={onReturnToFormula}
            className="inline-flex items-center gap-2 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] text-white px-4 py-2 text-xs sm:text-sm font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <ArrowRight className="w-4 h-4 shrink-0" />
            <span>رجوع لمعادلة</span>
            <span dir="ltr" className="font-mono font-bold">
              {returnFormulaName}
            </span>
            <span>واستكمال التعلم</span>
          </button>
          <span className="text-xs text-emerald-900/80 dark:text-emerald-200/80">
            خلصت تجربة؟ ارجع لنفس المعادلة وكمّل الشرح والأمثلة.
          </span>
        </div>
      )}

      {/* Banner Header */}
      <div className="relative overflow-hidden rounded-2xl border border-slate-200 dark:border-slate-800 bg-[#0F1B17] text-white p-6 sm:p-8">
        <img
          src={labBanner}
          alt="خلفية معمل معادلات Excel"
          referrerPolicy="no-referrer"
          className="absolute inset-0 w-full h-full object-cover opacity-35"
        />
        <div className="relative z-10 flex flex-col lg:flex-row lg:items-end justify-between gap-4">
          <div className="space-y-2 max-w-2xl">
            <p className="text-xs font-semibold text-emerald-300">محرك حسابات حقيقي · نتائج فورية</p>
            <h1 className="text-2xl sm:text-3xl font-bold">معمل كتابة وتجربة المعادلات</h1>
            <p className="text-sm text-slate-200 leading-relaxed">
              اكتب أي معادلة Excel بنفسك، عدّل أي رقم في الجدول، وهتشوف النتيجة الحقيقية بتتحسب فوراً مع تلوين المعادلة وشرح المعاملات وتصحيح الأخطاء!
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => exportSheetToXlsx(rows, `${activeDs.id}_training.xlsx`, activeDs.title)}
              className="inline-flex items-center gap-1.5 rounded-lg bg-white/15 hover:bg-white/25 backdrop-blur px-3.5 py-2 text-xs font-semibold text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              <span>تحميل Excel</span>
            </button>
            <button
              type="button"
              onClick={() => fileRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-lg bg-white/15 hover:bg-white/25 backdrop-blur px-3.5 py-2 text-xs font-semibold text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>رفع ملف Excel</span>
            </button>
            <input
              ref={fileRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleImportExcel}
              className="hidden"
            />
          </div>
        </div>
      </div>

      {uploadError && (
        <div className="rounded-lg border border-red-300 dark:border-red-800 bg-red-50 dark:bg-red-950/30 p-3 text-sm text-red-700 dark:text-red-300">
          {uploadError}
        </div>
      )}

      {/* Dataset Picker + Suggested Formulas */}
      <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          <label htmlFor="ds-select" className="text-xs font-semibold text-slate-600 dark:text-slate-300">
            جدول التدريب:
          </label>
          <select
            id="ds-select"
            value={datasetId}
            onChange={(e) => handleSelectDataset(e.target.value)}
            className="rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2 text-sm text-slate-900 dark:text-white focus:outline-none focus:border-emerald-600"
          >
            {SAMPLE_DATASETS.map((ds) => (
              <option key={ds.id} value={ds.id}>
                {ds.title}
              </option>
            ))}
          </select>
          <button
            type="button"
            onClick={() => handleSelectDataset(datasetId)}
            aria-label="إعادة ضبط الجدول"
            className="inline-flex items-center gap-1 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2 text-xs font-medium text-slate-600 dark:text-slate-300 hover:border-emerald-600 cursor-pointer"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            <span>إعادة ضبط</span>
          </button>
        </div>

        {activeDs.suggestedFormulas && (
          <div className="flex flex-wrap items-center gap-1.5 text-xs">
            <span className="text-slate-500 dark:text-slate-400">معادلات جاهزة:</span>
            {activeDs.suggestedFormulas.slice(0, 4).map((sf) => (
              <button
                key={sf}
                type="button"
                onClick={() => {
                  setFormulaInput(sf);
                  setFixNotes([]);
                  onLogLabRun(sf);
                }}
                className="formula-ltr rounded-md bg-slate-100 dark:bg-[#172320] hover:bg-emerald-50 dark:hover:bg-emerald-950/40 px-2 py-1 text-[11px] font-medium text-slate-700 dark:text-slate-200 cursor-pointer"
              >
                {sf.split('(')[0].replace('=', '')}
              </button>
            ))}
          </div>
        )}
      </div>

      {/* Formula Bar & Syntax Highlighted Editor */}
      <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <label htmlFor="lab-formula-input" className="text-sm font-bold text-slate-900 dark:text-white">
            شريط المعادلة (fx)
          </label>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={handleAutoFix}
              className="inline-flex items-center gap-1 rounded-md border border-slate-300 dark:border-slate-700 px-3 py-1.5 text-xs font-medium text-slate-700 dark:text-slate-200 hover:border-amber-500 cursor-pointer"
            >
              <Wrench className="w-3.5 h-3.5" />
              <span>اقترح تصحيح</span>
            </button>
            <button
              type="button"
              onClick={() => onSaveCustomToNotebook(formulaInput, `معادلة من المعمل (${activeDs.title})`)}
              className="inline-flex items-center gap-1 rounded-md bg-[#0F7652] hover:bg-[#0B5D40] px-3 py-1.5 text-xs font-semibold text-white cursor-pointer"
            >
              <Bookmark className="w-3.5 h-3.5" />
              <span>احفظها في دفتري</span>
            </button>
          </div>
        </div>

        <div className="flex items-center gap-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-[#0D1613] px-3.5 py-2.5 focus-within:border-emerald-600 focus-within:ring-2 focus-within:ring-emerald-600/20">
          <span className="font-mono font-bold text-emerald-700 dark:text-emerald-400 select-none shrink-0">fx</span>
          <InlineFormulaInput
            ref={inputRef}
            id="lab-formula-input"
            value={formulaInput}
            onChange={(next) => {
              setFormulaInput(next);
              setFixNotes([]);
            }}
            onCursorChange={setCursorPos}
            onSubmit={() => onLogLabRun(formulaInput)}
            placeholder='=SUMIFS(D2:D9,B2:B9,"القاهرة")'
            ariaLabel="شريط المعادلة"
            className="text-sm py-0.5"
          />
          <div className="flex items-center gap-1 shrink-0">
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => handleCopyLabFormula('comma')}
              aria-label="نسخ المعادلة من المعمل"
              title="نسخ المعادلة"
              className="p-1.5 rounded-md text-slate-500 dark:text-slate-400 hover:bg-slate-200/70 dark:hover:bg-slate-800 hover:text-emerald-700 dark:hover:text-emerald-400 cursor-pointer"
            >
              {copiedMode === 'comma' ? (
                <Check className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
              ) : (
                <Copy className="w-3.5 h-3.5" />
              )}
            </button>
            {canCopySemi && (
              <button
                type="button"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => handleCopyLabFormula('semi')}
                aria-label="نسخ المعادلة بفاصلة منقوطة"
                title="نسخ بفاصلة منقوطة (;) لإعدادات Excel العربية أو الأوروبية"
                className="hidden sm:inline-flex items-center rounded-md border border-slate-200 dark:border-slate-700 px-2 py-1 text-[11px] font-medium text-slate-500 dark:text-slate-400 hover:text-emerald-700 dark:hover:text-emerald-400 hover:border-emerald-500/60 cursor-pointer whitespace-nowrap"
              >
                {copiedMode === 'semi' ? 'اتنسخت (;)' : 'نسخ (;)'}
              </button>
            )}
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => onLogLabRun(formulaInput)}
              aria-label="احسب المعادلة"
              className="inline-flex items-center gap-1 rounded-md bg-[#0F7652] hover:bg-[#0B5D40] px-3 py-1 text-xs font-semibold text-white shrink-0 cursor-pointer"
            >
              <Play className="w-3 h-3" />
              <span>احسب</span>
            </button>
          </div>
        </div>

        {/* Ordered Argument Breakdown for formulas containing Arabic text */}
        {showArabicOrderBreakdown && outerCall && (
          <div className="rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-[#0D1613] p-3 space-y-2 text-xs">
            <p className="font-bold text-slate-700 dark:text-slate-200">
              ترتيب معاملات الدالة <bdi dir="ltr" className="font-mono text-emerald-700 dark:text-emerald-400">{outerCall.fnName}</bdi>:
            </p>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2">
              {outerCall.args.map((arg, idx) => {
                const param = outerFormulaDoc?.parameters[idx];
                return (
                  <div
                    key={idx}
                    className="rounded-md border border-slate-200 dark:border-slate-700/80 bg-white dark:bg-[#121C19] px-2.5 py-2 space-y-1 min-w-0"
                  >
                    <div className="flex items-center gap-1.5 text-[11px] text-slate-500 dark:text-slate-400">
                      <span className="inline-flex items-center justify-center w-4 h-4 rounded bg-emerald-100 dark:bg-emerald-950/60 text-emerald-800 dark:text-emerald-300 font-bold tabular-nums shrink-0">
                        {idx + 1}
                      </span>
                      <span dir="ltr" className="font-mono truncate">
                        {param ? param.name : `المعامل ${idx + 1}`}
                      </span>
                    </div>
                    <div dir="ltr" className="overflow-x-auto whitespace-nowrap text-left text-xs font-medium">
                      <FormulaText formula={arg} />
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {/* Autocomplete Bar */}
        {autocompleteSuggestions.length > 0 && (
          <div className="flex flex-wrap items-center gap-2 border-t border-slate-100 dark:border-slate-800 pt-3">
            <span className="text-xs text-slate-500 dark:text-slate-400">اقتراحات الدوال:</span>
            {autocompleteSuggestions.map((s) => (
              <button
                key={s.id}
                type="button"
                onClick={() => handleApplySuggestion(s.name)}
                className="formula-ltr rounded-md border border-emerald-200 dark:border-emerald-800 bg-emerald-50 dark:bg-emerald-950/40 px-2.5 py-1 text-xs font-semibold text-emerald-700 dark:text-emerald-300 hover:bg-emerald-100 cursor-pointer"
              >
                {s.name}
              </button>
            ))}
          </div>
        )}

        {/* Active Parameter Live Help */}
        {activeFormulaDoc && activeCall && (
          <div className="rounded-lg border border-sky-200 dark:border-sky-900/70 bg-sky-50/70 dark:bg-sky-950/30 p-3 text-xs space-y-1">
            <div className="font-semibold text-sky-900 dark:text-sky-200">
              <FormulaText formula={activeFormulaDoc.syntax} colored={false} />
            </div>
            <p className="text-sky-800 dark:text-sky-300">
              {activeFormulaDoc.parameters[activeCall.argIndex]
                ? `المعامل الحالي (${activeFormulaDoc.parameters[activeCall.argIndex].name}): ${activeFormulaDoc.parameters[activeCall.argIndex].description}`
                : activeFormulaDoc.shortDesc}
            </p>
          </div>
        )}

        {fixNotes.length > 0 && (
          <div className="rounded-lg border border-amber-200 dark:border-amber-800/70 bg-amber-50/70 dark:bg-amber-950/30 p-3 text-xs space-y-1 text-amber-900 dark:text-amber-200">
            <p className="font-bold">تعديلات التصحيح التلقائي:</p>
            <ul className="list-disc list-inside space-y-0.5">
              {fixNotes.map((n, i) => (
                <li key={i}>{n}</li>
              ))}
            </ul>
          </div>
        )}

        {/* Live Result Panel */}
        <div
          className={`rounded-xl border p-4 ${
            evalResult.error
              ? 'border-red-300 dark:border-red-800/80 bg-red-50/70 dark:bg-red-950/25'
              : 'border-emerald-200 dark:border-emerald-800/70 bg-emerald-50/60 dark:bg-emerald-950/25'
          }`}
        >
          <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
            <div className="flex items-center gap-2 text-xs font-bold">
              {evalResult.error ? (
                <>
                  <AlertCircle className="w-4 h-4 text-red-600 dark:text-red-400" />
                  <span className="text-red-700 dark:text-red-300">خطأ في الحساب ({evalResult.error.code})</span>
                </>
              ) : (
                <>
                  <CheckCircle2 className="w-4 h-4 text-emerald-700 dark:text-emerald-400" />
                  <span className="text-emerald-800 dark:text-emerald-300">
                    {evalResult.isArray ? 'نتيجة مصفوفة ديناميكية (Spill Array)' : 'النتيجة الفعلية المحسوبة'}
                  </span>
                </>
              )}
            </div>
            {evalResult.usedFunctions.length > 0 && (
              <span className="text-[11px] text-slate-500 dark:text-slate-400">
                الدوال المستخدمة: {evalResult.usedFunctions.join(' · ')}
              </span>
            )}
          </div>

          {evalResult.isArray && evalResult.arrayRows ? (
            <SpreadsheetTable rows={evalResult.arrayRows as CellPrimitive[][]} highlightHeader={false} compact />
          ) : (
            <div
              dir={hasArabicText(evalResult.displayValue || '') ? 'auto' : 'ltr'}
              className={`${
                hasArabicText(evalResult.displayValue || '') ? 'font-sans' : 'formula-ltr'
              } text-2xl font-bold ${
                evalResult.error ? 'text-red-600 dark:text-red-400' : 'text-slate-900 dark:text-white'
              }`}
            >
              {evalResult.displayValue || '—'}
            </div>
          )}

          {evalResult.errorAdvice && (
            <p className="mt-2 text-xs text-red-800 dark:text-red-200 leading-relaxed">
              {evalResult.errorAdvice}
            </p>
          )}
        </div>
      </div>

      {/* Editable Data Table */}
      <div className="space-y-2.5">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">
            جدول البيانات (اضغط على أي خلية وعدّل الرقم وشوف النتيجة تتغير فوراً)
          </h2>
          <span className="text-xs text-slate-500 dark:text-slate-400">
            {rows.length} صف × {Math.max(...rows.map((r) => r.length))} عمود
          </span>
        </div>
        <SpreadsheetTable rows={rows} editable onChangeCell={handleCellChange} />
      </div>
    </div>
  );
}

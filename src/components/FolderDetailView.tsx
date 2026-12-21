import { useState, useMemo } from 'react';
import {
  ArrowRight,
  FolderOpen,
  Link2,
  Search,
  Trash2,
  Edit3,
  Check,
  X,
  Palette,
  Pipette,
  Plus,
  AlertCircle,
  CheckCircle2,
} from 'lucide-react';
import type {
  ExcelFormula,
  FormulaCategory,
  NotebookFolder,
  ProgressRecord,
} from '../types/academy';
import { parseBulkFormulaLines } from '../utils/bulkFormulaLink';
import { FormulaStatusTile } from './FormulaStatusTile';
import { GoogleDriveExportButton } from './GoogleDriveExportButton';
import { buildSingleFolderXlsxBlob } from '../utils/excelExport';

export const FOLDER_COLOR_PRESETS = [
  { hex: '#0F7652', label: 'أخضر إكسل' },
  { hex: '#0D9488', label: 'تيل' },
  { hex: '#0284C7', label: 'أزرق' },
  { hex: '#4F46E5', label: 'نيلي' },
  { hex: '#7E22CE', label: 'بنفسجي' },
  { hex: '#DB2777', label: 'وردي' },
  { hex: '#BE123C', label: 'قرمزي' },
  { hex: '#EA580C', label: 'برتقالي' },
  { hex: '#B45309', label: 'عنبري' },
  { hex: '#475569', label: 'رمادي' },
];

interface BulkLinkFeedback {
  added: string[];
  alreadyLinked: string[];
  unmatched: string[];
  duplicateCount: number;
}

interface FolderDetailViewProps {
  folder: NotebookFolder;
  linkedFormulaIds: string[];
  formulas: ExcelFormula[];
  categories: FormulaCategory[];
  progress: Record<string, ProgressRecord>;
  onBack: () => void;
  onRenameFolder: (id: string, name: string) => boolean;
  onUpdateFolderColor: (id: string, color: string) => void;
  onDeleteFolder: (id: string) => void;
  onBulkLinkFormulas: (folderId: string, formulaIds: string[]) => number;
  onToggleFormulaFolder: (folderId: string, formulaId: string) => void;
  onOpenFormula: (formulaId: string) => void;
}

export function FolderDetailView({
  folder,
  linkedFormulaIds,
  formulas,
  progress,
  onBack,
  onRenameFolder,
  onUpdateFolderColor,
  onDeleteFolder,
  onBulkLinkFormulas,
  onToggleFormulaFolder,
  onOpenFormula,
}: FolderDetailViewProps) {
  const [bulkText, setBulkText] = useState('');
  const [bulkError, setBulkError] = useState('');
  const [feedback, setFeedback] = useState<BulkLinkFeedback | null>(null);

  // Folder header edit states
  const [isRenaming, setIsRenaming] = useState(false);
  const [renameText, setRenameText] = useState(folder.name);
  const [renameError, setRenameError] = useState('');
  const [showColorPicker, setShowColorPicker] = useState(false);
  const [confirmDelete, setConfirmDelete] = useState(false);

  // Linked list filter & optional quick search picker
  const [listQuery, setListQuery] = useState('');
  const [showSinglePicker, setShowSinglePicker] = useState(false);
  const [pickerQuery, setPickerQuery] = useState('');

  const currentColor = folder.color || '#0F7652';

  const formulaMap = useMemo(
    () => Object.fromEntries(formulas.map((f) => [f.id, f])),
    [formulas]
  );

  const linkedFormulas = useMemo(
    () => linkedFormulaIds.map((id) => formulaMap[id]).filter(Boolean) as ExcelFormula[],
    [linkedFormulaIds, formulaMap]
  );

  const filteredLinkedFormulas = useMemo(() => {
    const q = listQuery.trim().toLowerCase();
    if (!q) return linkedFormulas;
    return linkedFormulas.filter(
      (f) =>
        f.name.toLowerCase().includes(q) ||
        f.shortDesc.toLowerCase().includes(q)
    );
  }, [linkedFormulas, listQuery]);

  const livePreview = useMemo(
    () => parseBulkFormulaLines(bulkText, formulas, linkedFormulaIds),
    [bulkText, formulas, linkedFormulaIds]
  );

  const pickerResults = useMemo(() => {
    const q = pickerQuery.trim().toLowerCase();
    if (!q) return formulas.slice(0, 8);
    return formulas
      .filter(
        (f) =>
          f.name.toLowerCase().includes(q) ||
          f.shortDesc.toLowerCase().includes(q)
      )
      .slice(0, 10);
  }, [formulas, pickerQuery]);

  const handleBulkSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = bulkText.trim();
    if (!trimmed) {
      setBulkError('اكتب معادلة واحدة على الأقل (كل معادلة في سطر) قبل ما تدوس ربط.');
      setFeedback(null);
      return;
    }

    const parsed = parseBulkFormulaLines(bulkText, formulas, linkedFormulaIds);
    const addedIds = parsed.toAdd.map((f) => f.id);

    if (addedIds.length > 0) {
      onBulkLinkFormulas(folder.id, addedIds);
    }

    setBulkError('');
    setFeedback({
      added: parsed.toAdd.map((f) => f.name),
      alreadyLinked: parsed.alreadyLinked.map((f) => f.name),
      unmatched: parsed.unmatched,
      duplicateCount: parsed.duplicateCount,
    });

    // Keep only unmatched lines so the user can easily fix typos without re-submitting matched ones
    if (parsed.unmatched.length > 0) {
      setBulkText(parsed.unmatched.join('\n'));
    } else {
      setBulkText('');
    }
  };

  const handleRenameSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = renameText.trim();
    if (!trimmed) {
      setRenameError('الاسم مينفعش يكون فاضي.');
      return;
    }
    const ok = onRenameFolder(folder.id, trimmed);
    if (!ok) {
      setRenameError('في مجلد تاني بنفس الاسم ده.');
      return;
    }
    setRenameError('');
    setIsRenaming(false);
  };

  return (
    <div className="space-y-6">
      {/* Back Navigation */}
      <div>
        <button
          type="button"
          onClick={onBack}
          className="inline-flex items-center gap-2 text-sm font-semibold text-slate-600 dark:text-slate-300 hover:text-[#0F7652] dark:hover:text-emerald-400 transition-colors cursor-pointer"
        >
          <ArrowRight className="w-4 h-4" />
          <span>الرجوع لكل المجلدات</span>
        </button>
      </div>

      {/* Folder Info Header Card */}
      <section className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 sm:p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div className="flex items-start gap-3.5 min-w-0 flex-1">
            <div
              className="w-12 h-12 rounded-xl flex items-center justify-center shrink-0 text-white"
              style={{ backgroundColor: currentColor }}
            >
              <FolderOpen className="w-6 h-6" />
            </div>

            <div className="min-w-0 flex-1">
              {isRenaming ? (
                <form onSubmit={handleRenameSubmit} className="space-y-1.5 max-w-md">
                  <div className="flex items-center gap-2">
                    <input
                      type="text"
                      value={renameText}
                      onChange={(e) => {
                        setRenameText(e.target.value);
                        if (renameError) setRenameError('');
                      }}
                      aria-label="الاسم الجديد للمجلد"
                      className="flex-1 min-w-0 rounded-lg border border-emerald-600 bg-transparent px-3 py-1.5 text-base font-bold text-slate-900 dark:text-white focus:outline-none"
                      autoFocus
                    />
                    <button
                      type="submit"
                      aria-label="حفظ الاسم الجديد"
                      className="p-2 rounded-lg bg-[#0F7652] text-white cursor-pointer"
                    >
                      <Check className="w-4 h-4" />
                    </button>
                    <button
                      type="button"
                      aria-label="إلغاء التعديل"
                      onClick={() => {
                        setIsRenaming(false);
                        setRenameError('');
                      }}
                      className="p-2 rounded-lg bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300 cursor-pointer"
                    >
                      <X className="w-4 h-4" />
                    </button>
                  </div>
                  {renameError && (
                    <p className="text-xs font-semibold text-red-600 dark:text-red-400">
                      {renameError}
                    </p>
                  )}
                </form>
              ) : (
                <>
                  <p className="text-xs font-semibold text-emerald-700 dark:text-emerald-400">
                    معلومات المجلد
                  </p>
                  <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white break-words">
                    {folder.name}
                  </h1>
                  <p className="text-sm text-slate-500 dark:text-slate-400 tabular-nums mt-0.5">
                    {linkedFormulas.length === 0
                      ? 'لسه مفيش معادلات مربوطة بالمجلد ده'
                      : `${linkedFormulas.length} معادلة مرتبطة بالمجلد`}
                  </p>
                </>
              )}
            </div>
          </div>

          {!isRenaming && (
            <div className="flex flex-wrap items-center gap-1.5 shrink-0 self-start sm:self-center">
              {linkedFormulas.length > 0 && (
                <GoogleDriveExportButton
                  fileName={`${folder.name}.xlsx`}
                  mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                  getBlob={() =>
                    buildSingleFolderXlsxBlob(folder, linkedFormulaIds, formulas, progress)
                  }
                  description={`سيتم تصدير معادلات مجلد "${folder.name}" وحالاتك المختارة كملف Excel إلى Google Drive.`}
                  className="py-1.5 px-3"
                />
              )}
              <button
                type="button"
                onClick={() => {
                  setShowColorPicker((v) => !v);
                  setConfirmDelete(false);
                }}
                aria-label={`تغيير لون ${folder.name}`}
                className={`inline-flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-semibold transition-colors cursor-pointer ${
                  showColorPicker
                    ? 'border-emerald-600 bg-emerald-50 dark:bg-emerald-950/50 text-[#0F7652] dark:text-emerald-300'
                    : 'border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:border-emerald-600'
                }`}
              >
                <Palette className="w-3.5 h-3.5" />
                <span>اللون</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  setIsRenaming(true);
                  setRenameText(folder.name);
                  setRenameError('');
                  setShowColorPicker(false);
                  setConfirmDelete(false);
                }}
                aria-label={`تعديل اسم ${folder.name}`}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 dark:border-slate-700 px-3 py-1.5 text-xs font-semibold text-slate-600 dark:text-slate-300 hover:border-emerald-600 transition-colors cursor-pointer"
              >
                <Edit3 className="w-3.5 h-3.5" />
                <span>تعديل الاسم</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  setConfirmDelete((v) => !v);
                  setShowColorPicker(false);
                }}
                aria-label={`حذف مجلد ${folder.name}`}
                className="p-1.5 rounded-lg border border-slate-200 dark:border-slate-700 text-slate-400 hover:text-red-600 hover:border-red-300 dark:hover:border-red-800 hover:bg-red-50 dark:hover:bg-red-950/30 transition-colors cursor-pointer"
              >
                <Trash2 className="w-4 h-4" />
              </button>
            </div>
          )}
        </div>

        {/* Inline Color Picker */}
        {showColorPicker && (
          <div className="rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#0E1714] p-3.5 space-y-3">
            <div className="flex flex-wrap items-center gap-2.5">
              {FOLDER_COLOR_PRESETS.map((c) => {
                const selected = currentColor.toLowerCase() === c.hex.toLowerCase();
                return (
                  <button
                    key={c.hex}
                    type="button"
                    aria-label={`لون ${c.label} لمجلد ${folder.name}`}
                    onClick={() => onUpdateFolderColor(folder.id, c.hex)}
                    className={`w-6 h-6 rounded-md transition-transform cursor-pointer ${
                      selected
                        ? 'ring-2 ring-offset-2 ring-slate-700 dark:ring-white dark:ring-offset-[#0E1714] scale-110'
                        : 'opacity-85 hover:opacity-100'
                    }`}
                    style={{ backgroundColor: c.hex }}
                  />
                );
              })}
            </div>
            <div className="flex items-center justify-between gap-2 pt-2 border-t border-slate-200/70 dark:border-slate-800">
              <label
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-2.5 py-1 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:border-emerald-600 cursor-pointer"
                title="اختيار أي لون مخصص"
              >
                <span
                  className="w-3.5 h-3.5 rounded border border-black/15 shrink-0"
                  style={{ backgroundColor: currentColor }}
                />
                <Pipette className="w-3.5 h-3.5 shrink-0" />
                <span>لون مخصص</span>
                <span className="formula-ltr text-[11px] font-mono text-slate-500 dark:text-slate-400 uppercase">
                  {currentColor}
                </span>
                <input
                  type="color"
                  value={currentColor}
                  onChange={(e) => onUpdateFolderColor(folder.id, e.target.value)}
                  aria-label={`اختيار لون مخصص لمجلد ${folder.name}`}
                  className="sr-only"
                />
              </label>
              <button
                type="button"
                onClick={() => setShowColorPicker(false)}
                className="px-2.5 py-1 rounded-md text-xs font-semibold text-emerald-700 dark:text-emerald-400 hover:bg-emerald-50 dark:hover:bg-emerald-950/40 cursor-pointer"
              >
                تم
              </button>
            </div>
          </div>
        )}

        {/* Inline Delete Confirmation */}
        {confirmDelete && (
          <div className="rounded-lg border border-red-200 dark:border-red-900/60 bg-red-50/70 dark:bg-red-950/30 p-3.5 flex flex-wrap items-center justify-between gap-2 text-xs">
            <span className="text-red-800 dark:text-red-200 font-medium">
              متأكد إنك عايز تحذف مجلد "{folder.name}"؟ (المعادلات نفسها مش هتتمسح)
            </span>
            <div className="flex items-center gap-1.5 shrink-0">
              <button
                type="button"
                onClick={() => onDeleteFolder(folder.id)}
                className="rounded-md bg-red-600 hover:bg-red-700 text-white px-3 py-1.5 font-semibold cursor-pointer"
              >
                تأكيد الحذف
              </button>
              <button
                type="button"
                onClick={() => setConfirmDelete(false)}
                className="rounded-md bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 px-3 py-1.5 font-semibold border border-slate-200 dark:border-slate-700 cursor-pointer"
              >
                إلغاء
              </button>
            </div>
          </div>
        )}
      </section>

      {/* Bulk Link Formulas Box */}
      <section className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 sm:p-6 space-y-4">
        <div className="space-y-1">
          <div className="flex items-center gap-2">
            <Link2 className="w-4 h-4 text-[#0F7652] dark:text-emerald-400 shrink-0" />
            <h2 className="text-lg font-bold text-slate-900 dark:text-white">
              ربط مجموعة معادلات دفعة واحدة
            </h2>
          </div>
          <p className="text-sm text-slate-600 dark:text-slate-300">
            حط المعادلات في المربع ده بحيث تكون كل معادلة في سطر لوحدها (سواء اسمها بس زي{' '}
            <bdi dir="ltr" className="font-mono font-semibold">SUMIFS</bdi> أو بصيغتها زي{' '}
            <bdi dir="ltr" className="font-mono text-xs font-semibold">=INDEX(...)</bdi>)، وبعدها اضغط على زر الربط عشان يتربطوا كلهم مرة واحدة.
          </p>
        </div>

        <form onSubmit={handleBulkSubmit} className="space-y-3">
          <div>
            <label
              htmlFor="bulk-formulas-input"
              className="block text-xs font-semibold text-slate-600 dark:text-slate-300 mb-1.5"
            >
              قائمة المعادلات (كل معادلة في سطر)
            </label>
            <textarea
              id="bulk-formulas-input"
              value={bulkText}
              onChange={(e) => {
                setBulkText(e.target.value);
                if (bulkError) setBulkError('');
              }}
              rows={6}
              dir="ltr"
              spellCheck={false}
              placeholder={'SUMIFS\nXLOOKUP\nINDEX\nMATCH\nIFERROR'}
              className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50/70 dark:bg-[#0E1714] px-3.5 py-3 text-sm font-mono text-slate-900 dark:text-white placeholder:text-slate-400 focus:outline-none focus:border-emerald-600 leading-relaxed resize-y"
            />
          </div>

          {/* Live parse summary while typing */}
          {livePreview.totalLines > 0 && (
            <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs text-slate-600 dark:text-slate-300 tabular-nums">
              <span>إجمالي السطور: {livePreview.totalLines}</span>
              <span className="text-emerald-700 dark:text-emerald-400 font-semibold">
                جاهز للربط: {livePreview.toAdd.length}
              </span>
              {livePreview.alreadyLinked.length > 0 && (
                <span className="text-slate-500 dark:text-slate-400">
                  مربوطة بالفعل: {livePreview.alreadyLinked.length}
                </span>
              )}
              {livePreview.unmatched.length > 0 && (
                <span className="text-amber-700 dark:text-amber-400 font-semibold">
                  غير معروفة: {livePreview.unmatched.length}
                </span>
              )}
              {livePreview.duplicateCount > 0 && (
                <span className="text-slate-400">
                  مكررة: {livePreview.duplicateCount}
                </span>
              )}
            </div>
          )}

          {bulkError && (
            <p role="alert" className="text-xs font-semibold text-red-600 dark:text-red-400">
              {bulkError}
            </p>
          )}

          <div className="flex flex-wrap items-center gap-2.5 pt-1">
            <button
              type="submit"
              className="inline-flex items-center justify-center gap-2 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] text-white px-5 py-2.5 text-sm font-semibold transition-colors whitespace-nowrap cursor-pointer"
            >
              <Link2 className="w-4 h-4" />
              <span>
                {livePreview.toAdd.length > 0
                  ? `ربط المعادلات (${livePreview.toAdd.length})`
                  : 'ربط المعادلات'}
              </span>
            </button>
            {(bulkText.length > 0 || feedback !== null) && (
              <button
                type="button"
                onClick={() => {
                  setBulkText('');
                  setBulkError('');
                  setFeedback(null);
                }}
                className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-slate-300 dark:border-slate-700 px-4 py-2.5 text-sm font-semibold text-slate-600 dark:text-slate-300 hover:bg-slate-50 dark:hover:bg-slate-800/60 transition-colors cursor-pointer"
              >
                <X className="w-4 h-4" />
                <span>مسح</span>
              </button>
            )}
          </div>
        </form>

        {/* Feedback Banner after linking */}
        {feedback && (
          <div
            role="status"
            className={`rounded-lg border p-3.5 space-y-2 text-xs ${
              feedback.added.length > 0 && feedback.unmatched.length === 0
                ? 'border-emerald-200 dark:border-emerald-900/60 bg-emerald-50/70 dark:bg-emerald-950/30 text-emerald-900 dark:text-emerald-200'
                : feedback.added.length > 0
                  ? 'border-amber-200 dark:border-amber-900/60 bg-amber-50/70 dark:bg-amber-950/30 text-amber-900 dark:text-amber-200'
                  : 'border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#0E1714] text-slate-700 dark:text-slate-200'
            }`}
          >
            {feedback.added.length > 0 && (
              <div className="flex items-start gap-2">
                <CheckCircle2 className="w-4 h-4 text-emerald-700 dark:text-emerald-400 shrink-0 mt-0.5" />
                <p className="font-semibold">
                  تم ربط {feedback.added.length} معادلة بنجاح:{' '}
                  <span className="formula-ltr inline font-mono">
                    {feedback.added.join(', ')}
                  </span>
                </p>
              </div>
            )}
            {feedback.alreadyLinked.length > 0 && (
              <p className="text-slate-600 dark:text-slate-300">
                كانت مربوطة بالفعل ({feedback.alreadyLinked.length}):{' '}
                <span className="formula-ltr inline font-mono">
                  {feedback.alreadyLinked.join(', ')}
                </span>
              </p>
            )}
            {feedback.unmatched.length > 0 && (
              <div className="flex items-start gap-2 text-amber-800 dark:text-amber-300">
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                <p>
                  معادلات لم يتم العثور عليها في المكتبة (سيبناها لك في المربع فوق عشان تراجعها):{' '}
                  <span className="formula-ltr inline font-mono font-semibold">
                    {feedback.unmatched.join(', ')}
                  </span>
                </p>
              </div>
            )}
            {feedback.added.length === 0 &&
              feedback.alreadyLinked.length > 0 &&
              feedback.unmatched.length === 0 && (
                <p className="font-semibold">
                  كل المعادلات دي مربوطة بالمجلد ده بالفعل، مفيش معادلات جديدة اتضافت.
                </p>
              )}
          </div>
        )}
      </section>

      {/* Linked Formulas List */}
      <section className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 sm:p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <h2 className="text-lg font-bold text-slate-900 dark:text-white tabular-nums">
            المعادلات المرتبطة ({linkedFormulas.length})
          </h2>

          {linkedFormulas.length > 3 && (
            <div className="flex items-center gap-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-1.5 w-full sm:w-64 focus-within:border-emerald-600">
              <Search className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <input
                type="text"
                value={listQuery}
                onChange={(e) => setListQuery(e.target.value)}
                placeholder="فلترة المعادلات المرتبطة..."
                aria-label="فلترة المعادلات المرتبطة بالمجلد"
                className="w-full bg-transparent text-xs text-slate-900 dark:text-white placeholder:text-slate-400 focus:outline-none"
              />
              {listQuery && (
                <button
                  type="button"
                  onClick={() => setListQuery('')}
                  aria-label="مسح الفلتر"
                  className="text-slate-400 hover:text-slate-700 dark:hover:text-white cursor-pointer"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              )}
            </div>
          )}
        </div>

        {linkedFormulas.length === 0 ? (
          <div className="rounded-lg border border-dashed border-slate-300 dark:border-slate-700 p-8 text-center space-y-1.5">
            <p className="text-sm font-bold text-slate-800 dark:text-slate-100">
              المجلد ده لسه فاضي
            </p>
            <p className="text-xs text-slate-500 dark:text-slate-400">
              اكتب أسماء المعادلات في المربع اللي فوق (كل معادلة في سطر) واضغط "ربط المعادلات" عشان تتملي القائمة هنا.
            </p>
          </div>
        ) : filteredLinkedFormulas.length === 0 ? (
          <p className="py-6 text-center text-sm text-slate-500 dark:text-slate-400">
            مفيش معادلة مرتبطة مطابقة لكلمة البحث.
          </p>
        ) : (
          <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-2.5 border-t border-slate-100 dark:border-slate-800 pt-4">
            {filteredLinkedFormulas.map((f) => (
              <FormulaStatusTile
                key={f.id}
                formula={f}
                status={progress[f.id]?.status}
                onOpen={onOpenFormula}
                onRemove={() => onToggleFormulaFolder(folder.id, f.id)}
                removeLabel={`إزالة ${f.name} من ${folder.name}`}
              />
            ))}
          </div>
        )}

        {/* Optional single formula search picker */}
        <div className="pt-3 border-t border-slate-100 dark:border-slate-800 space-y-2.5">
          <button
            type="button"
            onClick={() => {
              setShowSinglePicker((v) => !v);
              setPickerQuery('');
            }}
            className="inline-flex items-center gap-1.5 text-xs font-semibold text-emerald-700 dark:text-emerald-400 hover:underline cursor-pointer"
          >
            <Plus className="w-3.5 h-3.5" />
            <span>
              {showSinglePicker ? 'إغلاق البحث السريع' : 'أو ابحث واربط معادلة واحدة يدويًا'}
            </span>
          </button>

          {showSinglePicker && (
            <div className="rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#0E1714] p-3 space-y-2">
              <div className="flex items-center gap-2 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-2.5 py-1.5">
                <Search className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                <input
                  type="text"
                  value={pickerQuery}
                  onChange={(e) => setPickerQuery(e.target.value)}
                  placeholder="اكتب اسم المعادلة (مثلاً SUMIFS أو INDEX)..."
                  aria-label="بحث سريع لإضافة معادلة للمجلد"
                  className="w-full bg-transparent text-xs text-slate-900 dark:text-white focus:outline-none"
                  autoFocus
                />
              </div>
              <div className="max-h-48 overflow-y-auto divide-y divide-slate-200/70 dark:divide-slate-800">
                {pickerResults.length === 0 ? (
                  <p className="py-2 text-xs text-slate-500 text-center">مفيش معادلة مطابقة.</p>
                ) : (
                  pickerResults.map((f) => {
                    const isLinked = linkedFormulaIds.includes(f.id);
                    return (
                      <button
                        key={f.id}
                        type="button"
                        onClick={() => onToggleFormulaFolder(folder.id, f.id)}
                        className="w-full py-2 px-1.5 flex items-center justify-between gap-2 text-xs hover:bg-emerald-50/70 dark:hover:bg-emerald-950/30 rounded cursor-pointer"
                      >
                        <span className="flex items-center gap-2 min-w-0">
                          <span className="formula-ltr font-bold text-slate-800 dark:text-slate-100 shrink-0">
                            {f.name}
                          </span>
                          <span className="text-slate-500 dark:text-slate-400 truncate">
                            {f.shortDesc}
                          </span>
                        </span>
                        <span
                          className={`shrink-0 font-semibold ${
                            isLinked
                              ? 'text-emerald-700 dark:text-emerald-400'
                              : 'text-slate-400'
                          }`}
                        >
                          {isLinked ? 'مرتبطة ✓' : '+ ربط'}
                        </span>
                      </button>
                    );
                  })
                )}
              </div>
            </div>
          )}
        </div>
      </section>
    </div>
  );
}

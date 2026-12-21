import { useState, useMemo } from 'react';
import {
  Plus,
  Pin,
  Trash2,
  Edit3,
  FolderPlus,
  Search,
  Download,
  Printer,
  Check,
  X,
} from 'lucide-react';
import type { ExcelFormula, LearningStatus, NotebookFolder, NotebookItem } from '../types/academy';
import { PRIORITY_LABELS, STATUS_LABELS, STATUS_ORDER } from '../types/academy';
import { buildNotebookXlsxBlob, exportNotebookToXlsx } from '../utils/excelExport';
import { FormulaCode, FormulaText } from './FormulaCode';
import { InlineFormulaInput } from './InlineFormulaInput';
import { GoogleDriveExportButton } from './GoogleDriveExportButton';

interface NotebookViewProps {
  items: NotebookItem[];
  folders: NotebookFolder[];
  formulas?: ExcelFormula[];
  onSaveItem: (item: NotebookItem) => void;
  onDeleteItem: (id: string) => void;
  onAddFolder: (name: string) => void;
  onOpenInLab: (formula: string) => void;
}

const PRIORITY_RANK = { high: 0, medium: 1, low: 2 };

export function NotebookView({
  items,
  folders,
  formulas,
  onSaveItem,
  onDeleteItem,
  onAddFolder,
  onOpenInLab,
}: NotebookViewProps) {
  const [query, setQuery] = useState('');
  const [folderFilter, setFolderFilter] = useState('all');
  const [statusFilter, setStatusFilter] = useState<'all' | LearningStatus>('all');
  const [newFolderName, setNewFolderName] = useState('');
  const [showFolderForm, setShowFolderForm] = useState(false);

  // Add / Edit modal state
  const [editing, setEditing] = useState<NotebookItem | null>(null);
  const [newExampleText, setNewExampleText] = useState('');

  const folderMap = useMemo(
    () => Object.fromEntries(folders.map((f) => [f.id, f.name])),
    [folders]
  );

  const filtered = useMemo(() => {
    return items
      .filter((it) => {
        if (folderFilter !== 'all' && it.folderId !== folderFilter) return false;
        if (statusFilter !== 'all' && it.status !== statusFilter) return false;
        if (query.trim()) {
          const q = query.trim().toLowerCase();
          const blob = `${it.formulaName} ${it.title} ${it.formulaSyntax} ${it.notes} ${it.customExplanation}`.toLowerCase();
          if (!blob.includes(q)) return false;
        }
        return true;
      })
      .sort((a, b) => {
        if (a.pinned !== b.pinned) return a.pinned ? -1 : 1;
        if (PRIORITY_RANK[a.priority] !== PRIORITY_RANK[b.priority]) {
          return PRIORITY_RANK[a.priority] - PRIORITY_RANK[b.priority];
        }
        return b.updatedAt.localeCompare(a.updatedAt);
      });
  }, [items, folderFilter, statusFilter, query]);

  const openBlankModal = () => {
    setEditing({
      id: `nb-${Date.now()}`,
      formulaName: '',
      title: '',
      formulaSyntax: '=',
      folderId: folders[0]?.id || 'general',
      priority: 'medium',
      pinned: false,
      status: 'need_learn',
      notes: '',
      customExplanation: '',
      customExamples: [],
      updatedAt: new Date().toISOString(),
    });
    setNewExampleText('');
  };

  const handleCreateFolder = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newFolderName.trim()) return;
    onAddFolder(newFolderName.trim());
    setNewFolderName('');
    setShowFolderForm(false);
  };

  const handleSubmitEdit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!editing || !editing.title.trim() || !editing.formulaSyntax.trim()) return;
    onSaveItem({
      ...editing,
      formulaName: editing.formulaName.trim().toUpperCase() || 'CUSTOM',
      title: editing.title.trim(),
      updatedAt: new Date().toISOString(),
    });
    setEditing(null);
  };

  return (
    <div className="space-y-6">
      {/* Header */}
      <div className="flex flex-col md:flex-row md:items-end justify-between gap-4 border-b border-slate-200 dark:border-slate-800 pb-5 no-print">
        <div className="space-y-1.5">
          <p className="text-xs font-semibold text-emerald-700 dark:text-emerald-400">
            حفظ تلقائي · متابعة تعلم
          </p>
          <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">
            معادلاتي المهمة
          </h1>
          <p className="text-sm text-slate-600 dark:text-slate-300">
            دفترك الشخصي عشان تحفظ المعادلات اللي بتستخدمها في شغلك، تضيف ملاحظاتك وأمثلتك، وتصدّرها Excel أو PDF.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={openBlankModal}
            className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] px-4 py-2 text-xs font-semibold text-white cursor-pointer whitespace-nowrap"
          >
            <Plus className="w-4 h-4" />
            <span>إضافة معادلة يدوي</span>
          </button>
          <button
            type="button"
            onClick={() => exportNotebookToXlsx(items, folderMap)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3.5 py-2 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:border-emerald-600 cursor-pointer whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            <span>تصدير Excel</span>
          </button>
          <GoogleDriveExportButton
            fileName={`معادلاتي_المهمة_${new Date().toISOString().slice(0, 10)}.xlsx`}
            mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            getBlob={() => buildNotebookXlsxBlob(items, folderMap)}
            description="سيتم تصدير دفتر معادلاتك المهمة مع الملاحظات والصيغ والحالات كملف Excel إلى Google Drive."
          />
          <button
            type="button"
            onClick={() => window.print()}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3.5 py-2 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:border-emerald-600 cursor-pointer whitespace-nowrap"
          >
            <Printer className="w-3.5 h-3.5" />
            <span>طباعة / PDF</span>
          </button>
        </div>
      </div>

      {/* Filters & Folders Bar */}
      <div className="space-y-3 no-print">
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => setFolderFilter('all')}
            className={`px-3 py-1.5 rounded-lg text-xs font-semibold cursor-pointer ${
              folderFilter === 'all'
                ? 'bg-[#0F7652] text-white'
                : 'bg-slate-100 dark:bg-[#172320] text-slate-600 dark:text-slate-300'
            }`}
          >
            الكل ({items.length})
          </button>
          {folders.map((f) => (
            <button
              key={f.id}
              type="button"
              onClick={() => setFolderFilter(f.id)}
              className={`px-3 py-1.5 rounded-lg text-xs font-semibold cursor-pointer ${
                folderFilter === f.id
                  ? 'bg-[#0F7652] text-white'
                  : 'bg-slate-100 dark:bg-[#172320] text-slate-600 dark:text-slate-300'
              }`}
            >
              {f.name} ({items.filter((i) => i.folderId === f.id).length})
            </button>
          ))}
          <button
            type="button"
            onClick={() => setShowFolderForm((v) => !v)}
            className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg border border-dashed border-slate-300 dark:border-slate-700 text-xs font-medium text-slate-600 dark:text-slate-300 hover:border-emerald-600 cursor-pointer"
          >
            <FolderPlus className="w-3.5 h-3.5" />
            <span>مجلد جديد</span>
          </button>
        </div>

        {showFolderForm && (
          <form onSubmit={handleCreateFolder} className="flex items-center gap-2 max-w-sm">
            <input
              type="text"
              value={newFolderName}
              onChange={(e) => setNewFolderName(e.target.value)}
              placeholder="اسم المجلد الجديد..."
              className="flex-1 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-1.5 text-sm focus:outline-none focus:border-emerald-600"
            />
            <button
              type="submit"
              className="rounded-lg bg-[#0F7652] px-3 py-1.5 text-xs font-semibold text-white cursor-pointer"
            >
              إنشاء
            </button>
          </form>
        )}

        <div className="flex flex-col sm:flex-row gap-3">
          <div className="flex-1 flex items-center gap-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2">
            <Search className="w-4 h-4 text-slate-400 shrink-0" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="ابحث جوه ملاحظاتك ومعادلاتك المحفوظة..."
              className="w-full bg-transparent text-sm focus:outline-none"
            />
          </div>
          <select
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value as 'all' | LearningStatus)}
            aria-label="تصفية حسب حالة التعلم"
            className="rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2 text-sm focus:outline-none"
          >
            <option value="all">كل حالات التعلم</option>
            {STATUS_ORDER.map((st) => (
              <option key={st} value={st}>
                {STATUS_LABELS[st]}
              </option>
            ))}
          </select>
        </div>
      </div>

      {/* Saved Items */}
      {filtered.length === 0 ? (
        <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-10 text-center space-y-3">
          <p className="text-base font-bold text-slate-900 dark:text-white">
            مفيش معادلات محفوظة هنا لسه
          </p>
          <p className="text-sm text-slate-500 dark:text-slate-400">
            ضيف معادلة جديدة بإيدك أو افتح أي معادلة في المكتبة ودوس "ضيفها لدفتر معادلاتي".
          </p>
          <button
            type="button"
            onClick={openBlankModal}
            className="rounded-lg bg-[#0F7652] px-4 py-2 text-xs font-semibold text-white cursor-pointer"
          >
            إضافة أول معادلة
          </button>
        </div>
      ) : (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
          {filtered.map((it) => (
            <div
              key={it.id}
              className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-3"
            >
              <div className="flex items-start justify-between gap-2">
                <div className="space-y-1">
                  <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 dark:text-slate-400">
                    <span className="font-mono font-bold text-emerald-700 dark:text-emerald-400" dir="ltr">
                      {it.formulaName}
                    </span>
                    <span>·</span>
                    <span>{folderMap[it.folderId] || 'عام'}</span>
                    <span>·</span>
                    <span>{PRIORITY_LABELS[it.priority]}</span>
                    <span>·</span>
                    <span className="font-semibold text-slate-700 dark:text-slate-200">
                      {STATUS_LABELS[it.status]}
                    </span>
                  </div>
                  <h3 className="text-base font-bold text-slate-900 dark:text-white">{it.title}</h3>
                </div>

                <div className="flex items-center gap-1 no-print shrink-0">
                  <button
                    type="button"
                    onClick={() => onSaveItem({ ...it, pinned: !it.pinned, updatedAt: new Date().toISOString() })}
                    aria-label={it.pinned ? `فك تثبيت ${it.title}` : `تثبيت ${it.title}`}
                    className={`p-1.5 rounded-md cursor-pointer ${
                      it.pinned
                        ? 'text-amber-600 bg-amber-50 dark:bg-amber-950/40'
                        : 'text-slate-400 hover:bg-slate-100 dark:hover:bg-slate-800'
                    }`}
                  >
                    <Pin className="w-4 h-4" />
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setEditing({ ...it, customExamples: [...(it.customExamples || [])] });
                      setNewExampleText('');
                    }}
                    aria-label={`تعديل ${it.title}`}
                    className="p-1.5 rounded-md text-slate-400 hover:text-slate-800 dark:hover:text-white hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
                  >
                    <Edit3 className="w-4 h-4" />
                  </button>
                  <button
                    type="button"
                    onClick={() => onDeleteItem(it.id)}
                    aria-label={`حذف ${it.title}`}
                    className="p-1.5 rounded-md text-slate-400 hover:text-red-600 hover:bg-red-50 dark:hover:bg-red-950/40 cursor-pointer"
                  >
                    <Trash2 className="w-4 h-4" />
                  </button>
                </div>
              </div>

              <FormulaCode formula={it.formulaSyntax} compact />

              {it.notes && (
                <p className="text-xs text-slate-700 dark:text-slate-300 leading-relaxed">
                  <span className="font-semibold">ملاحظتي: </span>
                  {it.notes}
                </p>
              )}

              {it.customExplanation && (
                <p className="text-xs text-slate-500 dark:text-slate-400 leading-relaxed">
                  <span className="font-semibold">شرحي الخاص: </span>
                  {it.customExplanation}
                </p>
              )}

              {it.customExamples && it.customExamples.length > 0 && (
                <div className="space-y-1 pt-1">
                  <p className="text-[11px] font-semibold text-slate-500 dark:text-slate-400">أمثلتي الخاصة:</p>
                  {it.customExamples.map((ex, i) => (
                    <div key={i} className="text-[11px] text-slate-700 dark:text-slate-300 bg-slate-50 dark:bg-[#0D1613] rounded px-2 py-1 overflow-x-auto">
                      <FormulaText formula={ex} colored={false} />
                    </div>
                  ))}
                </div>
              )}

              <div className="flex items-center justify-between pt-2 border-t border-slate-100 dark:border-slate-800 no-print">
                <select
                  value={it.status}
                  aria-label={`تغيير حالة ${it.title}`}
                  onChange={(e) =>
                    onSaveItem({
                      ...it,
                      status: e.target.value as LearningStatus,
                      updatedAt: new Date().toISOString(),
                    })
                  }
                  className="text-xs rounded-md border border-slate-200 dark:border-slate-700 bg-transparent px-2 py-1 focus:outline-none"
                >
                  {STATUS_ORDER.map((st) => (
                    <option key={st} value={st}>
                      {STATUS_LABELS[st]}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  onClick={() => onOpenInLab(it.formulaSyntax)}
                  className="text-xs font-semibold text-emerald-700 dark:text-emerald-400 hover:underline cursor-pointer"
                >
                  افتحها في المعمل
                </button>
              </div>
            </div>
          ))}
        </div>
      )}

      {/* Add/Edit Modal */}
      {editing && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4 no-print">
          <form
            onSubmit={handleSubmitEdit}
            className="w-full max-w-lg max-h-[90vh] overflow-y-auto rounded-2xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-[#121C19] p-6 space-y-4"
          >
            <div className="flex items-center justify-between border-b border-slate-100 dark:border-slate-800 pb-3">
              <h2 className="text-lg font-bold text-slate-900 dark:text-white">حفظ وتعديل المعادلة</h2>
              <button type="button" onClick={() => setEditing(null)} aria-label="إغلاق" className="text-slate-400 hover:text-slate-700 cursor-pointer">
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <label className="space-y-1 text-xs">
                <span className="font-semibold text-slate-700 dark:text-slate-300">اسم الدالة</span>
                <input
                  type="text"
                  dir="ltr"
                  value={editing.formulaName}
                  onChange={(e) => setEditing({ ...editing, formulaName: e.target.value })}
                  placeholder="SUMIFS"
                  className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm focus:outline-none focus:border-emerald-600"
                />
              </label>
              <label className="space-y-1 text-xs">
                <span className="font-semibold text-slate-700 dark:text-slate-300">المجلد</span>
                <select
                  value={editing.folderId}
                  onChange={(e) => setEditing({ ...editing, folderId: e.target.value })}
                  className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2 text-sm focus:outline-none"
                >
                  {folders.map((f) => (
                    <option key={f.id} value={f.id}>
                      {f.name}
                    </option>
                  ))}
                </select>
              </label>
            </div>

            <label className="block space-y-1 text-xs">
              <span className="font-semibold text-slate-700 dark:text-slate-300">عنوان واضح للمعادلة *</span>
              <input
                type="text"
                required
                value={editing.title}
                onChange={(e) => setEditing({ ...editing, title: e.target.value })}
                placeholder="مثلاً: جمع مبيعات كل مندوب حسب الشهر"
                className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm focus:outline-none focus:border-emerald-600"
              />
            </label>

            <div className="block space-y-1.5 text-xs">
              <label htmlFor="notebook-formula-syntax" className="font-semibold text-slate-700 dark:text-slate-300 block">
                الصيغة / المعادلة *
              </label>
              <div className="flex items-center rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-[#0D1613] px-3 py-2 focus-within:border-emerald-600 focus-within:ring-2 focus-within:ring-emerald-600/20">
                <InlineFormulaInput
                  key={editing.id}
                  id="notebook-formula-syntax"
                  value={editing.formulaSyntax}
                  onChange={(next) => setEditing({ ...editing, formulaSyntax: next })}
                  placeholder='=SUMIFS(D2:D9,B2:B9,"القاهرة")'
                  required
                  ariaLabel="الصيغة أو المعادلة"
                  className="text-sm"
                />
              </div>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <label className="space-y-1 text-xs">
                <span className="font-semibold text-slate-700 dark:text-slate-300">الأولوية</span>
                <select
                  value={editing.priority}
                  onChange={(e) => setEditing({ ...editing, priority: e.target.value as 'high' | 'medium' | 'low' })}
                  className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2 text-sm"
                >
                  <option value="high">أولوية عالية</option>
                  <option value="medium">أولوية متوسطة</option>
                  <option value="low">أولوية عادية</option>
                </select>
              </label>
              <label className="space-y-1 text-xs">
                <span className="font-semibold text-slate-700 dark:text-slate-300">حالة التعلم</span>
                <select
                  value={editing.status}
                  onChange={(e) => setEditing({ ...editing, status: e.target.value as LearningStatus })}
                  className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2 text-sm"
                >
                  {STATUS_ORDER.map((st) => (
                    <option key={st} value={st}>
                      {STATUS_LABELS[st]}
                    </option>
                  ))}
                </select>
              </label>
            </div>

            <label className="block space-y-1 text-xs">
              <span className="font-semibold text-slate-700 dark:text-slate-300">ملاحظاتك الشخصية</span>
              <textarea
                rows={2}
                value={editing.notes}
                onChange={(e) => setEditing({ ...editing, notes: e.target.value })}
                placeholder="اكتب التريكة أو الحاجة اللي بتنساها دايماً..."
                className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm focus:outline-none focus:border-emerald-600"
              />
            </label>

            <label className="block space-y-1 text-xs">
              <span className="font-semibold text-slate-700 dark:text-slate-300">شرح خاص بأسلوبك</span>
              <textarea
                rows={2}
                value={editing.customExplanation}
                onChange={(e) => setEditing({ ...editing, customExplanation: e.target.value })}
                className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3 py-2 text-sm focus:outline-none focus:border-emerald-600"
              />
            </label>

            <div className="space-y-1.5 text-xs">
              <span className="font-semibold text-slate-700 dark:text-slate-300">إضافة مثال خاص</span>
              <div className="flex items-center gap-2">
                <div className="flex-1 min-w-0 flex items-center rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-[#0D1613] px-3 py-1.5 focus-within:border-emerald-600">
                  <InlineFormulaInput
                    value={newExampleText}
                    onChange={setNewExampleText}
                    placeholder="=SUMIF(...)"
                    ariaLabel="صيغة المثال الخاص"
                    className="text-xs"
                  />
                </div>
                <button
                  type="button"
                  onClick={() => {
                    if (!newExampleText.trim()) return;
                    setEditing({
                      ...editing,
                      customExamples: [...(editing.customExamples || []), newExampleText.trim()],
                    });
                    setNewExampleText('');
                  }}
                  className="rounded-lg bg-slate-200 dark:bg-slate-800 px-3 py-1.5 text-xs font-semibold cursor-pointer shrink-0"
                >
                  ضيف
                </button>
              </div>
              {editing.customExamples.length > 0 && (
                <div className="space-y-1 pt-1">
                  {editing.customExamples.map((ex, i) => (
                    <div key={i} className="flex items-center justify-between gap-2 bg-slate-50 dark:bg-[#0D1613] px-2 py-1 rounded">
                      <FormulaText formula={ex} colored={false} className="truncate" />
                      <button
                        type="button"
                        onClick={() =>
                          setEditing({
                            ...editing,
                            customExamples: editing.customExamples.filter((_, idx) => idx !== i),
                          })
                        }
                        className="text-red-500 text-xs cursor-pointer"
                      >
                        حذف
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>

            <div className="flex items-center justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setEditing(null)}
                className="rounded-lg border border-slate-300 dark:border-slate-700 px-4 py-2 text-xs font-semibold cursor-pointer"
              >
                إلغاء
              </button>
              <button
                type="submit"
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] px-5 py-2 text-xs font-semibold text-white cursor-pointer"
              >
                <Check className="w-3.5 h-3.5" />
                <span>حفظ المعادلة</span>
              </button>
            </div>
          </form>
        </div>
      )}
    </div>
  );
}

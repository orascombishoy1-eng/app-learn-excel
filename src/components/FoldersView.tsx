import { useState, useMemo } from 'react';
import {
  FolderPlus,
  FolderOpen,
  Search,
  Trash2,
  Edit3,
  Check,
  X,
  Plus,
  ArrowLeft,
  Pipette,
  Palette,
  ChevronDown,
  ChevronUp,
} from 'lucide-react';
import type { ExcelFormula, NotebookFolder, ProgressRecord } from '../types/academy';
import { FOLDER_COLOR_PRESETS as FOLDER_COLORS } from './FolderDetailView';
import { FormulaStatusTile } from './FormulaStatusTile';
import { GoogleDriveExportButton } from './GoogleDriveExportButton';
import { buildFoldersXlsxBlob } from '../utils/excelExport';

interface FoldersViewProps {
  folders: NotebookFolder[];
  folderLinks: Record<string, string[]>;
  formulas: ExcelFormula[];
  progress: Record<string, ProgressRecord>;
  onAddFolder: (name: string, color?: string) => boolean;
  onRenameFolder: (id: string, name: string) => boolean;
  onUpdateFolderColor: (id: string, color: string) => void;
  onDeleteFolder: (id: string) => void;
  onToggleFormulaFolder: (folderId: string, formulaId: string) => void;
  onOpenFormula: (formulaId: string) => void;
  onOpenFolder: (folderId: string) => void;
}

export function FoldersView({
  folders,
  folderLinks,
  formulas,
  progress,
  onAddFolder,
  onRenameFolder,
  onUpdateFolderColor,
  onDeleteFolder,
  onToggleFormulaFolder,
  onOpenFormula,
  onOpenFolder,
}: FoldersViewProps) {
  const [newName, setNewName] = useState('');
  const [newColor, setNewColor] = useState(FOLDER_COLORS[0].hex);
  const [createError, setCreateError] = useState('');
  const [folderQuery, setFolderQuery] = useState('');

  // Inline rename state
  const [renamingId, setRenamingId] = useState<string | null>(null);
  const [renameText, setRenameText] = useState('');
  const [renameError, setRenameError] = useState('');

  // Inline color editor state
  const [coloringId, setColoringId] = useState<string | null>(null);

  // Inline delete confirm (no window.confirm!)
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);

  // Quick formula picker inside a folder
  const [pickingFolderId, setPickingFolderId] = useState<string | null>(null);
  const [formulaPickQuery, setFormulaPickQuery] = useState('');

  // Show/hide linked formulas per folder (all collapsed by default on open)
  const [expandedFolderIds, setExpandedFolderIds] = useState<Set<string>>(() => new Set());

  const toggleFolderExpanded = (id: string) => {
    setExpandedFolderIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const formulaMap = useMemo(
    () => Object.fromEntries(formulas.map((f) => [f.id, f])),
    [formulas]
  );

  const totalLinked = useMemo(() => {
    const unique = new Set<string>();
    for (const ids of Object.values(folderLinks)) {
      for (const id of ids) unique.add(id);
    }
    return unique.size;
  }, [folderLinks]);

  const filteredFolders = useMemo(() => {
    const q = folderQuery.trim().toLowerCase();
    if (!q) return folders;
    return folders.filter((fld) => fld.name.toLowerCase().includes(q));
  }, [folders, folderQuery]);

  const pickerResults = useMemo(() => {
    const q = formulaPickQuery.trim().toLowerCase();
    if (!q) return formulas.slice(0, 8);
    return formulas
      .filter(
        (f) =>
          f.name.toLowerCase().includes(q) ||
          f.shortDesc.toLowerCase().includes(q)
      )
      .slice(0, 10);
  }, [formulas, formulaPickQuery]);

  const handleCreate = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = newName.trim();
    if (!trimmed) {
      setCreateError('اكتب اسم المجلد الأول قبل ما تدوس إنشاء.');
      return;
    }
    const ok = onAddFolder(trimmed, newColor);
    if (!ok) {
      setCreateError('في مجلد بنفس الاسم ده موجود بالفعل.');
      return;
    }
    setCreateError('');
    setNewName('');
  };

  const handleRenameSubmit = (e: React.FormEvent, id: string) => {
    e.preventDefault();
    const trimmed = renameText.trim();
    if (!trimmed) {
      setRenameError('الاسم مينفعش يكون فاضي.');
      return;
    }
    const ok = onRenameFolder(id, trimmed);
    if (!ok) {
      setRenameError('في مجلد تاني بنفس الاسم ده.');
      return;
    }
    setRenameError('');
    setRenamingId(null);
  };

  return (
    <div className="space-y-6">
      {/* Header */}
      <div className="flex flex-col md:flex-row md:items-end justify-between gap-4 border-b border-slate-200 dark:border-slate-800 pb-5">
        <div className="space-y-1.5">
          <p className="text-xs font-semibold text-emerald-700 dark:text-emerald-400">
            تنظيم شخصي · متاح في كل معادلة أوفلاين
          </p>
          <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">
            إنشاء وإدارة المجلدات
          </h1>
          <p className="text-sm text-slate-600 dark:text-slate-300 max-w-2xl">
            اعمل مجلداتك الخاصة (مثلاً: تقارير المبيعات، شيتات HR، مراجعة الإنترفيو)، ودوس على أي مجلد عشان تدخل جواه وتربط بيه مجموعة معادلات دفعة واحدة.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-3 shrink-0">
          <p className="text-sm font-medium text-slate-500 dark:text-slate-400 tabular-nums">
            {folders.length} مجلد · {totalLinked} معادلة مرتبطة
          </p>
          {folders.length > 0 && (
            <GoogleDriveExportButton
              fileName={`مجلدات_إكسل_بالمصري_${new Date().toISOString().slice(0, 10)}.xlsx`}
              mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
              getBlob={() => buildFoldersXlsxBlob(folders, folderLinks, formulas, progress)}
              description="سيتم تصدير كل المجلدات والمعادلات المرتبطة بها مع حالاتك المختارة كملف Excel إلى Google Drive."
            />
          )}
        </div>
      </div>

      {/* Create Folder Form */}
      <form
        onSubmit={handleCreate}
        className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-4"
      >
        <div className="flex items-center gap-2 text-sm font-bold text-slate-900 dark:text-white">
          <FolderPlus className="w-4 h-4 text-[#0F7652] dark:text-emerald-400" />
          <span>إنشاء مجلد جديد</span>
        </div>

        <div className="flex flex-col sm:flex-row gap-3">
          <input
            type="text"
            value={newName}
            onChange={(e) => {
              setNewName(e.target.value);
              if (createError) setCreateError('');
            }}
            placeholder="اكتب اسم المجلد الجديد هنا (مثلاً: دوال المحاسبة)"
            aria-label="اسم المجلد الجديد"
            className="flex-1 rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3.5 py-2.5 text-sm text-slate-900 dark:text-white placeholder:text-slate-400 focus:outline-none focus:border-emerald-600"
          />
          <button
            type="submit"
            className="inline-flex items-center justify-center gap-2 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] text-white px-5 py-2.5 text-sm font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <FolderPlus className="w-4 h-4" />
            <span>إنشاء المجلد</span>
          </button>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-3">
            <span className="text-xs text-slate-500 dark:text-slate-400">لون المجلد:</span>
            {FOLDER_COLORS.map((c) => {
              const selected = newColor.toLowerCase() === c.hex.toLowerCase();
              return (
                <button
                  key={c.hex}
                  type="button"
                  aria-label={`اختيار لون ${c.label}`}
                  onClick={() => setNewColor(c.hex)}
                  className={`w-6 h-6 rounded-md transition-transform cursor-pointer ${
                    selected
                      ? 'ring-2 ring-offset-2 ring-slate-700 dark:ring-white dark:ring-offset-[#121C19] scale-110'
                      : 'opacity-85 hover:opacity-100'
                  }`}
                  style={{ backgroundColor: c.hex }}
                />
              );
            })}

            <label
              className={`inline-flex items-center gap-2 rounded-lg border px-2.5 py-1 text-xs font-semibold cursor-pointer transition-colors ${
                !FOLDER_COLORS.some((c) => c.hex.toLowerCase() === newColor.toLowerCase())
                  ? 'border-slate-700 dark:border-white bg-slate-50 dark:bg-[#172320] text-slate-900 dark:text-white'
                  : 'border-slate-300 dark:border-slate-700 bg-white dark:bg-[#0E1714] text-slate-700 dark:text-slate-200 hover:border-emerald-600'
              }`}
              title="اختيار أي لون مخصص"
            >
              <span
                className="w-4 h-4 rounded border border-black/15 shrink-0"
                style={{ backgroundColor: newColor }}
              />
              <Pipette className="w-3.5 h-3.5 shrink-0" />
              <span>اختر لون تاني</span>
              <span className="formula-ltr text-[11px] font-mono text-slate-500 dark:text-slate-400 uppercase">
                {newColor}
              </span>
              <input
                type="color"
                value={newColor}
                onChange={(e) => setNewColor(e.target.value)}
                aria-label="اختيار لون مخصص للمجلد"
                className="sr-only"
              />
            </label>
          </div>
          {createError && (
            <p className="text-xs font-semibold text-red-600 dark:text-red-400">{createError}</p>
          )}
        </div>
      </form>

      {/* Search existing folders */}
      {folders.length > 0 && (
        <div className="flex items-center gap-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3.5 py-2 max-w-md focus-within:border-emerald-600">
          <Search className="w-4 h-4 text-slate-400 shrink-0" />
          <input
            type="text"
            value={folderQuery}
            onChange={(e) => setFolderQuery(e.target.value)}
            placeholder="ابحث في أسماء المجلدات..."
            aria-label="بحث في أسماء المجلدات"
            className="w-full bg-transparent text-sm text-slate-900 dark:text-white placeholder:text-slate-400 focus:outline-none"
          />
          {folderQuery && (
            <button
              type="button"
              onClick={() => setFolderQuery('')}
              aria-label="مسح البحث"
              className="text-slate-400 hover:text-slate-700 dark:hover:text-white cursor-pointer"
            >
              <X className="w-4 h-4" />
            </button>
          )}
        </div>
      )}

      {/* Folders Grid */}
      {filteredFolders.length === 0 ? (
        <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-10 text-center space-y-2">
          <p className="text-base font-bold text-slate-900 dark:text-white">
            {folders.length === 0 ? 'لسه معملتش أي مجلدات' : 'مفيش مجلد مطابق للبحث ده'}
          </p>
          <p className="text-sm text-slate-500 dark:text-slate-400">
            {folders.length === 0
              ? 'اكتب اسم أول مجلد في المربع اللي فوق ودوس إنشاء المجلد.'
              : 'جرّب تمسح كلمة البحث أو تعمل مجلد جديد بالاسم ده.'}
          </p>
        </div>
      ) : (
        <div className="grid grid-cols-1 gap-4">
          {filteredFolders.map((fld) => {
            const linkedIds = (folderLinks[fld.id] || []).filter((id) => Boolean(formulaMap[id]));
            const isRenaming = renamingId === fld.id;
            const isColoring = coloringId === fld.id;
            const isConfirmingDelete = confirmDeleteId === fld.id;
            const isPicking = pickingFolderId === fld.id;
            const isCollapsed = !expandedFolderIds.has(fld.id);
            const currentColor = fld.color || '#0F7652';

            return (
              <div
                key={fld.id}
                className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 flex flex-col gap-4"
              >
                {/* Card Header */}
                <div className="flex items-start justify-between gap-3">
                  {isRenaming ? (
                    <div className="flex items-start gap-3 min-w-0 flex-1">
                      <div
                        className="w-9 h-9 rounded-lg flex items-center justify-center shrink-0 text-white"
                        style={{ backgroundColor: fld.color || '#0F7652' }}
                      >
                        <FolderOpen className="w-4 h-4" />
                      </div>
                      <div className="min-w-0 flex-1">
                        <form onSubmit={(e) => handleRenameSubmit(e, fld.id)} className="space-y-1.5">
                          <div className="flex items-center gap-1.5">
                            <input
                              type="text"
                              value={renameText}
                              onChange={(e) => {
                                setRenameText(e.target.value);
                                if (renameError) setRenameError('');
                              }}
                              aria-label="الاسم الجديد للمجلد"
                              className="flex-1 min-w-0 rounded-md border border-emerald-600 bg-transparent px-2.5 py-1 text-sm text-slate-900 dark:text-white focus:outline-none"
                              autoFocus
                            />
                            <button
                              type="submit"
                              aria-label="حفظ الاسم الجديد"
                              className="p-1.5 rounded-md bg-[#0F7652] text-white cursor-pointer"
                            >
                              <Check className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              aria-label="إلغاء التعديل"
                              onClick={() => {
                                setRenamingId(null);
                                setRenameError('');
                              }}
                              className="p-1.5 rounded-md bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300 cursor-pointer"
                            >
                              <X className="w-3.5 h-3.5" />
                            </button>
                          </div>
                          {renameError && (
                            <p className="text-[11px] font-semibold text-red-600 dark:text-red-400">
                              {renameError}
                            </p>
                          )}
                        </form>
                      </div>
                    </div>
                  ) : (
                    <button
                      type="button"
                      onClick={() => onOpenFolder(fld.id)}
                      aria-label={`فتح مجلد ${fld.name}`}
                      className="flex items-start gap-3 min-w-0 flex-1 text-right group cursor-pointer rounded-lg focus:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600"
                    >
                      <div
                        className="w-9 h-9 rounded-lg flex items-center justify-center shrink-0 text-white transition-transform group-hover:scale-105"
                        style={{ backgroundColor: fld.color || '#0F7652' }}
                      >
                        <FolderOpen className="w-4 h-4" />
                      </div>
                      <div className="min-w-0 flex-1">
                        <h2 className="text-base font-bold text-slate-900 dark:text-white truncate group-hover:text-[#0F7652] dark:group-hover:text-emerald-400 transition-colors">
                          {fld.name}
                        </h2>
                        <p className="text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                          {linkedIds.length === 0
                            ? 'مفيش معادلات مربوطة لسه'
                            : `${linkedIds.length} معادلة مرتبطة`}
                        </p>
                      </div>
                    </button>
                  )}

                  {!isRenaming && (
                    <div className="flex items-center gap-1 shrink-0">
                      {linkedIds.length > 0 && (
                        <button
                          type="button"
                          onClick={() => toggleFolderExpanded(fld.id)}
                          aria-expanded={!isCollapsed}
                          aria-controls={`folder-formulas-${fld.id}`}
                          aria-label={
                            isCollapsed
                              ? `إظهار معادلات مجلد ${fld.name}`
                              : `إخفاء معادلات مجلد ${fld.name}`
                          }
                          className={`inline-flex items-center gap-1 rounded-md border px-2 py-1 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap ml-1 ${
                            isCollapsed
                              ? 'border-emerald-300 dark:border-emerald-800 bg-emerald-50/70 dark:bg-emerald-950/40 text-[#0F7652] dark:text-emerald-300 hover:bg-emerald-100/70 dark:hover:bg-emerald-900/40'
                              : 'border-slate-200 dark:border-slate-700 text-slate-600 dark:text-slate-300 hover:border-emerald-600 hover:text-[#0F7652] dark:hover:text-emerald-400'
                          }`}
                        >
                          {isCollapsed ? (
                            <ChevronDown className="w-3.5 h-3.5 shrink-0" />
                          ) : (
                            <ChevronUp className="w-3.5 h-3.5 shrink-0" />
                          )}
                          <span className="hidden sm:inline">
                            {isCollapsed ? 'إظهار المعادلات' : 'إخفاء المعادلات'}
                          </span>
                          <span className="sm:hidden">{isCollapsed ? 'إظهار' : 'إخفاء'}</span>
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => {
                          setColoringId(isColoring ? null : fld.id);
                          setConfirmDeleteId(null);
                        }}
                        aria-label={`تغيير لون ${fld.name}`}
                        className={`p-1.5 rounded-md cursor-pointer ${
                          isColoring
                            ? 'bg-emerald-50 dark:bg-emerald-950/50 text-[#0F7652] dark:text-emerald-300'
                            : 'text-slate-400 hover:text-slate-800 dark:hover:text-white hover:bg-slate-100 dark:hover:bg-slate-800'
                        }`}
                      >
                        <Palette className="w-4 h-4" />
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setRenamingId(fld.id);
                          setRenameText(fld.name);
                          setRenameError('');
                          setColoringId(null);
                          setConfirmDeleteId(null);
                        }}
                        aria-label={`تعديل اسم ${fld.name}`}
                        className="p-1.5 rounded-md text-slate-400 hover:text-slate-800 dark:hover:text-white hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
                      >
                        <Edit3 className="w-4 h-4" />
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setConfirmDeleteId(isConfirmingDelete ? null : fld.id);
                          setColoringId(null);
                        }}
                        aria-label={`حذف مجلد ${fld.name}`}
                        className="p-1.5 rounded-md text-slate-400 hover:text-red-600 hover:bg-red-50 dark:hover:bg-red-950/40 cursor-pointer"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  )}
                </div>

                {/* Inline Color Picker */}
                {isColoring && (
                  <div className="rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#0E1714] p-3 space-y-2.5">
                    <div className="flex flex-wrap items-center gap-2.5">
                      {FOLDER_COLORS.map((c) => {
                        const selected = currentColor.toLowerCase() === c.hex.toLowerCase();
                        return (
                          <button
                            key={c.hex}
                            type="button"
                            aria-label={`لون ${c.label} لمجلد ${fld.name}`}
                            onClick={() => onUpdateFolderColor(fld.id, c.hex)}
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
                          onChange={(e) => onUpdateFolderColor(fld.id, e.target.value)}
                          aria-label={`اختيار لون مخصص لمجلد ${fld.name}`}
                          className="sr-only"
                        />
                      </label>
                      <button
                        type="button"
                        onClick={() => setColoringId(null)}
                        aria-label="إغلاق اختيار اللون"
                        className="px-2.5 py-1 rounded-md text-xs font-semibold text-emerald-700 dark:text-emerald-400 hover:bg-emerald-50 dark:hover:bg-emerald-950/40 cursor-pointer"
                      >
                        تم
                      </button>
                    </div>
                  </div>
                )}

                {/* Inline Delete Confirmation */}
                {isConfirmingDelete && (
                  <div className="rounded-lg border border-red-200 dark:border-red-900/60 bg-red-50/70 dark:bg-red-950/30 p-3 flex flex-wrap items-center justify-between gap-2 text-xs">
                    <span className="text-red-800 dark:text-red-200 font-medium">
                      متأكد إنك عايز تحذف مجلد "{fld.name}"؟ (المعادلات نفسها مش هتتمسح)
                    </span>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <button
                        type="button"
                        onClick={() => {
                          onDeleteFolder(fld.id);
                          setConfirmDeleteId(null);
                        }}
                        className="rounded-md bg-red-600 hover:bg-red-700 text-white px-2.5 py-1 font-semibold cursor-pointer"
                      >
                        حذف
                      </button>
                      <button
                        type="button"
                        onClick={() => setConfirmDeleteId(null)}
                        className="rounded-md bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 px-2.5 py-1 font-semibold border border-slate-200 dark:border-slate-700 cursor-pointer"
                      >
                        إلغاء
                      </button>
                    </div>
                  </div>
                )}

                {/* Linked Formulas (compact name + status box grid) */}
                {linkedIds.length > 0 && !isCollapsed && (
                  <div
                    id={`folder-formulas-${fld.id}`}
                    className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-2 border-t border-slate-100 dark:border-slate-800 pt-3"
                  >
                    {linkedIds.map((fId) => {
                      const f = formulaMap[fId];
                      if (!f) return null;
                      return (
                        <FormulaStatusTile
                          key={f.id}
                          formula={f}
                          status={progress[f.id]?.status}
                          onOpen={onOpenFormula}
                          onRemove={() => onToggleFormulaFolder(fld.id, f.id)}
                          removeLabel={`إزالة ${f.name} من ${fld.name}`}
                        />
                      );
                    })}
                  </div>
                )}

                {/* Footer Actions */}
                <div className="pt-2 border-t border-slate-100 dark:border-slate-800 space-y-2.5 mt-auto">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <button
                      type="button"
                      onClick={() => onOpenFolder(fld.id)}
                      className="inline-flex items-center gap-1.5 text-xs font-bold text-[#0F7652] dark:text-emerald-400 hover:underline cursor-pointer"
                    >
                      <span>فتح المجلد وربط معادلات</span>
                      <ArrowLeft className="w-3.5 h-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        if (isPicking) {
                          setPickingFolderId(null);
                        } else {
                          setPickingFolderId(fld.id);
                          setFormulaPickQuery('');
                        }
                      }}
                      className="inline-flex items-center gap-1 text-xs font-medium text-slate-500 dark:text-slate-400 hover:text-emerald-700 dark:hover:text-emerald-400 cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>{isPicking ? 'إغلاق البحث' : 'إضافة سريعة'}</span>
                    </button>
                  </div>

                  {isPicking && (
                    <div className="rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#0E1714] p-3 space-y-2">
                      <div className="flex items-center gap-2 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-2.5 py-1.5">
                        <Search className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                        <input
                          type="text"
                          value={formulaPickQuery}
                          onChange={(e) => setFormulaPickQuery(e.target.value)}
                          placeholder="اكتب اسم المعادلة (مثلاً SUMIFS أو INDEX)..."
                          className="w-full bg-transparent text-xs text-slate-900 dark:text-white focus:outline-none"
                          autoFocus
                        />
                      </div>
                      <div className="max-h-44 overflow-y-auto divide-y divide-slate-200/70 dark:divide-slate-800">
                        {pickerResults.length === 0 ? (
                          <p className="py-2 text-xs text-slate-500 text-center">مفيش معادلة مطابقة.</p>
                        ) : (
                          pickerResults.map((f) => {
                            const linked = linkedIds.includes(f.id);
                            return (
                              <button
                                key={f.id}
                                type="button"
                                onClick={() => onToggleFormulaFolder(fld.id, f.id)}
                                className="w-full py-1.5 px-1 flex items-center justify-between gap-2 text-xs hover:bg-emerald-50/70 dark:hover:bg-emerald-950/30 rounded cursor-pointer"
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
                                    linked
                                      ? 'text-emerald-700 dark:text-emerald-400'
                                      : 'text-slate-400'
                                  }`}
                                >
                                  {linked ? 'مرتبطة ✓' : '+ ربط'}
                                </span>
                              </button>
                            );
                          })
                        )}
                      </div>
                    </div>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

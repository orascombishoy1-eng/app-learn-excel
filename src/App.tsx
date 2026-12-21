import { useState, useEffect, useMemo } from 'react';
import {
  Home,
  Star,
  BookOpen,
  FlaskConical,
  Bookmark,
  FolderOpen,
  GitCompare,
  Wand2,
  Wrench,
  BookText,
  AlertTriangle,
  Keyboard,
  FileSpreadsheet,
  GraduationCap,
  Trophy,
  Layers,
  TrendingUp,
  Settings,
  Sun,
  Moon,
  Menu,
  X,
} from 'lucide-react';
import type {
  AcademyDatabaseState,
  ExcelFormula,
  FormulaCategory,
  FormulaExample,
  LearningStatus,
  NavSection,
  NotebookItem,
} from './types/academy';
import { FORMULA_CATEGORIES } from './data/categories';
import { BASE_FORMULAS } from './data/formulas';
import { EMPTY_STATE, loadAcademyState, persistAcademyState, resetAcademyState } from './utils/storage';
import { HomeView } from './components/HomeView';
import { LibraryView } from './components/LibraryView';
import { FormulaDetailView } from './components/FormulaDetailView';
import { FormulaLabView } from './components/FormulaLabView';
import { NotebookView } from './components/NotebookView';
import { FoldersView } from './components/FoldersView';
import { FolderDetailView } from './components/FolderDetailView';
import { AdminCmsView } from './components/AdminCmsView';
import { PWAInstallButton, OfflineIndicator } from './components/PWAInstallButton';
import {
  ChallengesView,
  CompareView,
  DebuggerView,
  ErrorsView,
  GeneratorView,
  GlossaryView,
  NestedView,
  ProgressView,
  QuizView,
  ShortcutsView,
  TemplatesView,
} from './components/ToolsViews';

const NAV_GROUPS: {
  title: string;
  items: { id: NavSection; label: string; icon: typeof Home }[];
}[] = [
  {
    title: 'الأكاديمية',
    items: [
      { id: 'home', label: 'الرئيسية', icon: Home },
      { id: 'priority', label: 'المعادلات المطلوبة والصعبة', icon: Star },
      { id: 'library', label: 'كل المعادلات', icon: BookOpen },
      { id: 'lab', label: 'معمل المعادلات', icon: FlaskConical },
      { id: 'notebook', label: 'معادلاتي المهمة', icon: Bookmark },
      { id: 'folders', label: 'المجلدات', icon: FolderOpen },
    ],
  },
  {
    title: 'الأدوات العملية',
    items: [
      { id: 'compare', label: 'مقارنة المعادلات', icon: GitCompare },
      { id: 'generator', label: 'مولّد المعادلات', icon: Wand2 },
      { id: 'debugger', label: 'مصحّح المعادلات', icon: Wrench },
      { id: 'nested', label: 'المعادلات المركبة', icon: Layers },
    ],
  },
  {
    title: 'المراجع والتدريب',
    items: [
      { id: 'glossary', label: 'قاموس المصطلحات', icon: BookText },
      { id: 'errors', label: 'مكتبة الأخطاء', icon: AlertTriangle },
      { id: 'shortcuts', label: 'اختصارات Excel', icon: Keyboard },
      { id: 'templates', label: 'قوالب جاهزة', icon: FileSpreadsheet },
      { id: 'quiz', label: 'الاختبارات', icon: GraduationCap },
      { id: 'challenges', label: 'التحديات اليومية', icon: Trophy },
      { id: 'progress', label: 'سجل التقدم', icon: TrendingUp },
    ],
  },
  {
    title: 'الإدارة',
    items: [{ id: 'admin', label: 'لوحة التحكم', icon: Settings }],
  },
];

export default function App() {
  const [section, setSection] = useState<NavSection>('home');
  const [previousSection, setPreviousSection] = useState<NavSection>('priority');
  const [activeFormulaId, setActiveFormulaId] = useState<string>('SUMIFS');
  const [activeFolderId, setActiveFolderId] = useState<string | null>(null);
  const [initialCategoryFilter, setInitialCategoryFilter] = useState<string>('all');
  const [labPreset, setLabPreset] = useState<{ formula?: string; datasetId?: string }>({});
  const [labReturnFormulaId, setLabReturnFormulaId] = useState<string | null>(null);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [toast, setToast] = useState('');

  const [darkMode, setDarkMode] = useState<boolean>(() => {
    try {
      return localStorage.getItem('excel_egy_theme') === 'dark';
    } catch {
      return false;
    }
  });

  const [dbState, setDbState] = useState<AcademyDatabaseState>(EMPTY_STATE);

  useEffect(() => {
    const root = document.documentElement;
    if (darkMode) root.classList.add('dark');
    else root.classList.remove('dark');
    try {
      localStorage.setItem('excel_egy_theme', darkMode ? 'dark' : 'light');
    } catch {
      // ignore
    }
  }, [darkMode]);

  useEffect(() => {
    loadAcademyState().then((loaded) => setDbState(loaded));
  }, []);

  const updateDb = (updater: (prev: AcademyDatabaseState) => AcademyDatabaseState) => {
    setDbState((prev) => {
      const next = { ...updater(prev), updatedAt: new Date().toISOString() };
      persistAcademyState(next);
      return next;
    });
  };

  const showToast = (msg: string) => {
    setToast(msg);
    setTimeout(() => setToast(''), 2400);
  };

  const categories = useMemo(
    () => [...FORMULA_CATEGORIES, ...(dbState.customCategories || [])],
    [dbState.customCategories]
  );

  const formulas = useMemo(() => {
    const deleted = new Set(dbState.deletedFormulaIds || []);
    const mergedBase = BASE_FORMULAS.filter((f) => !deleted.has(f.id)).map((f) => ({
      ...f,
      ...(dbState.editedFormulas?.[f.id] || {}),
    }));
    const custom = (dbState.customFormulas || []).filter((f) => !deleted.has(f.id));
    return [...custom, ...mergedBase];
  }, [dbState.customFormulas, dbState.deletedFormulaIds, dbState.editedFormulas]);

  const savedFormulaNames = useMemo(
    () => new Set((dbState.notebook || []).map((n) => n.formulaName.toUpperCase())),
    [dbState.notebook]
  );

  const logHistory = (query: string, type: 'search' | 'lab' | 'formula') => {
    updateDb((prev) => ({
      ...prev,
      history: [
        { id: `h-${Date.now()}`, query, type, timestamp: new Date().toISOString() },
        ...(prev.history || []),
      ].slice(0, 30),
    }));
  };

  const navigate = (next: NavSection) => {
    setSection(next);
    setMobileMenuOpen(false);
    window.scrollTo({ top: 0, behavior: 'instant' as ScrollBehavior });
  };

  const openFormula = (id: string) => {
    const target = formulas.find((f) => f.id === id.toUpperCase());
    if (!target) {
      showToast(`المعادلة ${id} لسه مش متضافة في المكتبة.`);
      return;
    }
    if (section !== 'formula') setPreviousSection(section);
    setActiveFormulaId(target.id);
    setSection('formula');
    window.scrollTo({ top: 0, behavior: 'instant' as ScrollBehavior });
    updateDb((prev) => {
      const existing = prev.progress?.[target.id];
      return {
        ...prev,
        progress: {
          ...prev.progress,
          [target.id]: {
            formulaId: target.id,
            status: existing?.status || 'need_learn',
            lastVisited: new Date().toISOString(),
            practiceCount: (existing?.practiceCount || 0) + 1,
          },
        },
        history: [
          { id: `h-${Date.now()}`, query: target.name, type: 'formula' as const, timestamp: new Date().toISOString() },
          ...(prev.history || []),
        ].slice(0, 30),
      };
    });
  };

  const saveFormulaToNotebook = (f: ExcelFormula) => {
    if (savedFormulaNames.has(f.name)) {
      showToast(`${f.name} محفوظة بالفعل في معادلاتي المهمة!`);
      return;
    }
    const item: NotebookItem = {
      id: `nb-${Date.now()}`,
      formulaName: f.name,
      title: f.shortDesc.slice(0, 60),
      formulaSyntax: f.flagshipExamples[0]?.formula || `=${f.syntax}`,
      folderId: dbState.folders[0]?.id || 'general',
      priority: f.isPriority ? 'high' : 'medium',
      pinned: f.isPriority,
      status: dbState.progress?.[f.id]?.status || 'need_learn',
      notes: f.tips[0] || '',
      customExplanation: f.shortDesc,
      customExamples: [],
      updatedAt: new Date().toISOString(),
    };
    updateDb((prev) => ({ ...prev, notebook: [item, ...(prev.notebook || [])] }));
    showToast(`اتضافت ${f.name} لدفتر معادلاتي المهمة!`);
  };

  const saveCustomFormulaToNotebook = (formulaStr: string, title: string) => {
    const fnMatch = formulaStr.match(/=?\s*([A-Z_.]+)\s*\(/i);
    const item: NotebookItem = {
      id: `nb-${Date.now()}`,
      formulaName: fnMatch ? fnMatch[1].toUpperCase() : 'CUSTOM',
      title,
      formulaSyntax: formulaStr,
      folderId: dbState.folders[0]?.id || 'general',
      priority: 'medium',
      pinned: false,
      status: 'practicing',
      notes: '',
      customExplanation: 'اتحفظت مباشرة من معمل المعادلات.',
      customExamples: [],
      updatedAt: new Date().toISOString(),
    };
    updateDb((prev) => ({ ...prev, notebook: [item, ...(prev.notebook || [])] }));
    showToast('اتحفظت المعادلة في دفترك!');
  };

  const tryInLab = (formulaStr: string, datasetId?: string, fromFormulaId?: string) => {
    setLabPreset({ formula: formulaStr, datasetId });
    setLabReturnFormulaId(fromFormulaId ?? (section === 'formula' ? activeFormulaId : null));
    navigate('lab');
  };

  const addFolder = (rawName: string, color = '#0F7652'): boolean => {
    const name = rawName.trim();
    if (!name) return false;
    const exists = (dbState.folders || []).some(
      (fld) => fld.name.trim().toLowerCase() === name.toLowerCase()
    );
    if (exists) return false;
    updateDb((prev) => ({
      ...prev,
      folders: [...(prev.folders || []), { id: `fld-${Date.now()}`, name, color }],
    }));
    showToast(`اتعمل مجلد "${name}"`);
    return true;
  };

  const renameFolder = (id: string, rawName: string): boolean => {
    const name = rawName.trim();
    if (!name) return false;
    const exists = (dbState.folders || []).some(
      (fld) => fld.id !== id && fld.name.trim().toLowerCase() === name.toLowerCase()
    );
    if (exists) return false;
    updateDb((prev) => ({
      ...prev,
      folders: (prev.folders || []).map((fld) =>
        fld.id === id ? { ...fld, name } : fld
      ),
    }));
    showToast(`اتغير اسم المجلد لـ "${name}"`);
    return true;
  };

  const updateFolderColor = (id: string, color: string) => {
    updateDb((prev) => ({
      ...prev,
      folders: (prev.folders || []).map((fld) =>
        fld.id === id ? { ...fld, color } : fld
      ),
    }));
  };

  const openFolder = (folderId: string) => {
    setActiveFolderId(folderId);
    setSection('folder');
    setMobileMenuOpen(false);
    window.scrollTo({ top: 0, behavior: 'instant' as ScrollBehavior });
  };

  const deleteFolder = (id: string) => {
    updateDb((prev) => {
      const nextLinks = { ...(prev.folderLinks || {}) };
      delete nextLinks[id];
      return {
        ...prev,
        folders: (prev.folders || []).filter((fld) => fld.id !== id),
        folderLinks: nextLinks,
      };
    });
    if (activeFolderId === id) {
      setActiveFolderId(null);
      setSection('folders');
    }
    showToast('تم حذف المجلد.');
  };

  const bulkLinkFormulas = (folderId: string, formulaIds: string[]): number => {
    if (formulaIds.length === 0) return 0;
    const folderName = (dbState.folders || []).find((f) => f.id === folderId)?.name || 'المجلد';
    const currentList = dbState.folderLinks?.[folderId] || [];
    const existingSet = new Set(currentList);
    const uniqueToAdd = Array.from(new Set(formulaIds)).filter((id) => !existingSet.has(id));
    if (uniqueToAdd.length === 0) return 0;

    updateDb((prev) => {
      const prevLinks = prev.folderLinks || {};
      const list = prevLinks[folderId] || [];
      const seen = new Set(list);
      const merged = [...list];
      for (const id of uniqueToAdd) {
        if (!seen.has(id)) {
          seen.add(id);
          merged.push(id);
        }
      }
      return {
        ...prev,
        folderLinks: {
          ...prevLinks,
          [folderId]: merged,
        },
      };
    });
    showToast(`تم ربط ${uniqueToAdd.length} معادلة بمجلد "${folderName}"!`);
    return uniqueToAdd.length;
  };

  const toggleFormulaFolder = (folderId: string, formulaId: string) => {
    const folderName = (dbState.folders || []).find((f) => f.id === folderId)?.name || 'المجلد';
    const currentList = dbState.folderLinks?.[folderId] || [];
    const alreadyLinked = currentList.includes(formulaId);
    updateDb((prev) => {
      const prevLinks = prev.folderLinks || {};
      const list = prevLinks[folderId] || [];
      const nextList = list.includes(formulaId)
        ? list.filter((x) => x !== formulaId)
        : [...list, formulaId];
      return {
        ...prev,
        folderLinks: {
          ...prevLinks,
          [folderId]: nextList,
        },
      };
    });
    showToast(
      alreadyLinked
        ? `اتشالت ${formulaId} من مجلد "${folderName}"`
        : `اتربطت ${formulaId} بمجلد "${folderName}"!`
    );
  };

  const createAndLinkFolder = (rawName: string, formulaId: string) => {
    const name = rawName.trim();
    if (!name) return;
    const existing = (dbState.folders || []).find(
      (fld) => fld.name.trim().toLowerCase() === name.toLowerCase()
    );
    if (existing) {
      if (!(dbState.folderLinks?.[existing.id] || []).includes(formulaId)) {
        toggleFormulaFolder(existing.id, formulaId);
      }
      return;
    }
    const newId = `fld-${Date.now()}`;
    updateDb((prev) => ({
      ...prev,
      folders: [...(prev.folders || []), { id: newId, name, color: '#0F7652' }],
      folderLinks: {
        ...(prev.folderLinks || {}),
        [newId]: [formulaId],
      },
    }));
    showToast(`اتعمل مجلد "${name}" واتربطت بيه ${formulaId}!`);
  };

  const activeFormula = formulas.find((f) => f.id === activeFormulaId) || formulas[0];
  const activeFolder = activeFolderId
    ? (dbState.folders || []).find((fld) => fld.id === activeFolderId) || null
    : null;
  const priorityCount = useMemo(() => formulas.filter((f) => f.isPriority).length, [formulas]);

  const SidebarContent = (
    <div className="flex flex-col h-full">
      {/* Brand Wordmark */}
      <div className="flex items-center justify-between px-5 py-4 border-b border-slate-200 dark:border-slate-800">
        <button
          type="button"
          onClick={() => navigate('home')}
          className="font-display text-lg font-extrabold text-slate-900 dark:text-white tracking-tight whitespace-nowrap cursor-pointer"
        >
          إكسل بالمصري
        </button>
        <button
          type="button"
          onClick={() => setMobileMenuOpen(false)}
          aria-label="إغلاق القائمة"
          className="lg:hidden p-1 text-slate-500 hover:text-slate-800 dark:hover:text-white cursor-pointer"
        >
          <X className="w-5 h-5" />
        </button>
      </div>

      {/* Nav Groups */}
      <nav aria-label="التنقل الرئيسي" className="flex-1 overflow-y-auto px-3 py-2 space-y-2.5">
        {NAV_GROUPS.map((group) => (
          <div key={group.title} className="space-y-0.5">
            <p className="px-3 text-[11px] font-semibold text-slate-400 dark:text-slate-500 mb-0.5">
              {group.title}
            </p>
            {group.items.map((item) => {
              const Icon = item.icon;
              const active =
                section === item.id ||
                (section === 'folder' && item.id === 'folders') ||
                (section === 'formula' &&
                  (item.id === previousSection ||
                    (previousSection === 'folder' && item.id === 'folders')));
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => {
                    if (item.id === 'library') setInitialCategoryFilter('all');
                    if (item.id === 'lab') setLabReturnFormulaId(null);
                    if (item.id === 'folders') setActiveFolderId(null);
                    navigate(item.id);
                  }}
                  className={`w-full flex items-center gap-2.5 rounded-lg px-3 py-1.5 text-[13px] font-medium transition-colors whitespace-nowrap cursor-pointer ${
                    active
                      ? 'bg-emerald-50 dark:bg-emerald-950/50 text-[#0F7652] dark:text-emerald-300 font-semibold'
                      : 'text-slate-700 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800/60'
                  }`}
                >
                  <Icon className="w-4 h-4 shrink-0" />
                  <span className="truncate">{item.label}</span>
                </button>
              );
            })}
          </div>
        ))}
      </nav>

      {/* Footer Install & Theme Switch */}
      <div className="p-3 border-t border-slate-200 dark:border-slate-800 space-y-2">
        <PWAInstallButton />
        <button
          type="button"
          onClick={() => setDarkMode((v) => !v)}
          className="w-full flex items-center justify-between rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#172320] px-3.5 py-2 text-xs font-semibold text-slate-700 dark:text-slate-200 hover:border-emerald-600 transition-colors cursor-pointer"
        >
          <span>{darkMode ? 'الوضع النهاري' : 'الوضع الليلي'}</span>
          {darkMode ? <Sun className="w-4 h-4 text-amber-400" /> : <Moon className="w-4 h-4 text-slate-600" />}
        </button>
      </div>
    </div>
  );

  return (
    <div className="min-h-screen flex bg-[#F5F8F6] dark:bg-[#0B1210] text-slate-900 dark:text-slate-100">
      {/* Desktop Sidebar (RTL right side) */}
      <aside className="hidden lg:block w-[264px] shrink-0 sticky top-0 h-screen border-l border-slate-200 dark:border-slate-800 bg-white dark:bg-[#101916] no-print">
        {SidebarContent}
      </aside>

      {/* Mobile Drawer */}
      {mobileMenuOpen && (
        <div className="fixed inset-0 z-50 lg:hidden flex no-print">
          <div className="w-[270px] max-w-[85vw] h-full bg-white dark:bg-[#101916] border-l border-slate-200 dark:border-slate-800 shadow-2xl">
            {SidebarContent}
          </div>
          <button
            type="button"
            aria-label="إغلاق الخلفية"
            onClick={() => setMobileMenuOpen(false)}
            className="flex-1 bg-black/45 cursor-pointer"
          />
        </div>
      )}

      {/* Main Content Area */}
      <div className="flex-1 min-w-0 flex flex-col">
        {/* Clean Mobile / Tablet Top Header (≤ 15% sticky cap) */}
        <header className="lg:hidden sticky top-0 z-30 flex items-center justify-between gap-4 px-4 py-3 border-b border-slate-200 dark:border-slate-800 bg-white/95 dark:bg-[#101916]/95 backdrop-blur no-print">
          <button
            type="button"
            onClick={() => setMobileMenuOpen(true)}
            aria-label="فتح القائمة الجانبية"
            className="p-2 rounded-lg text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
          >
            <Menu className="w-5 h-5" />
          </button>
          <button
            type="button"
            onClick={() => navigate('home')}
            className="font-display text-base font-extrabold text-slate-900 dark:text-white whitespace-nowrap shrink-0 cursor-pointer"
          >
            إكسل بالمصري
          </button>
          <div className="flex items-center gap-1 shrink-0">
            <PWAInstallButton compact />
            <button
              type="button"
              onClick={() => setDarkMode((v) => !v)}
              aria-label="تبديل الوضع الليلي والنهاري"
              className="p-2 rounded-lg text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 cursor-pointer"
            >
              {darkMode ? <Sun className="w-5 h-5 text-amber-400" /> : <Moon className="w-5 h-5" />}
            </button>
          </div>
        </header>
        <OfflineIndicator />

        <main className="flex-1 w-full max-w-[1220px] mx-auto px-4 sm:px-6 lg:px-10 py-6 sm:py-8">
          {section === 'home' && (
            <HomeView
              formulas={formulas}
              categories={categories}
              progress={dbState.progress || {}}
              notebookCount={(dbState.notebook || []).length}
              onNavigate={navigate}
              onOpenFormula={openFormula}
              onSelectCategory={(catId) => {
                setInitialCategoryFilter(catId);
                navigate('library');
              }}
              onLogSearch={(q) => logHistory(q, 'search')}
            />
          )}

          {section === 'priority' && (
            <LibraryView
              key="priority-view"
              mode="priority"
              formulas={formulas}
              categories={categories}
              progress={dbState.progress || {}}
              savedFormulaNames={savedFormulaNames}
              onOpenFormula={openFormula}
              onQuickSave={saveFormulaToNotebook}
            />
          )}

          {section === 'library' && (
            <LibraryView
              key={`library-${initialCategoryFilter}`}
              mode="all"
              formulas={formulas}
              categories={categories}
              initialCategory={initialCategoryFilter}
              progress={dbState.progress || {}}
              savedFormulaNames={savedFormulaNames}
              onOpenFormula={openFormula}
              onQuickSave={saveFormulaToNotebook}
            />
          )}

          {section === 'formula' && activeFormula && (
            <FormulaDetailView
              formula={activeFormula}
              category={categories.find((c) => c.id === activeFormula.categoryId)}
              customExamples={dbState.customExamples?.[activeFormula.id] || []}
              isSaved={savedFormulaNames.has(activeFormula.name)}
              currentStatus={dbState.progress?.[activeFormula.id]?.status}
              onBack={() => navigate(previousSection)}
              onSaveToNotebook={saveFormulaToNotebook}
              onUpdateStatus={(formulaId: string, status: LearningStatus) => {
                updateDb((prev) => ({
                  ...prev,
                  progress: {
                    ...prev.progress,
                    [formulaId]: {
                      formulaId,
                      status,
                      lastVisited: new Date().toISOString(),
                      practiceCount: (prev.progress?.[formulaId]?.practiceCount || 0) + 1,
                    },
                  },
                }));
                showToast('اتحدثت حالة التعلم بنجاح!');
              }}
              onTryInLab={tryInLab}
              onOpenFormulaByName={openFormula}
              folders={dbState.folders || []}
              linkedFolderIds={Object.entries(dbState.folderLinks || {})
                .filter(([, ids]) => ids.includes(activeFormula.id))
                .map(([fldId]) => fldId)}
              onToggleFormulaFolder={toggleFormulaFolder}
              onCreateAndLinkFolder={createAndLinkFolder}
              onOpenFoldersPage={() => navigate('folders')}
            />
          )}

          {section === 'lab' && (
            <FormulaLabView
              key={`${labPreset.datasetId || 'default'}-${labPreset.formula || 'default'}`}
              formulas={formulas}
              initialFormula={labPreset.formula}
              initialDatasetId={labPreset.datasetId}
              returnFormulaName={
                labReturnFormulaId
                  ? formulas.find((f) => f.id === labReturnFormulaId)?.name
                  : undefined
              }
              onReturnToFormula={
                labReturnFormulaId
                  ? () => {
                      setActiveFormulaId(labReturnFormulaId);
                      setSection('formula');
                      window.scrollTo({ top: 0, behavior: 'instant' as ScrollBehavior });
                    }
                  : undefined
              }
              onSaveCustomToNotebook={saveCustomFormulaToNotebook}
              onLogLabRun={(fStr) => logHistory(fStr, 'lab')}
            />
          )}

          {section === 'notebook' && (
            <NotebookView
              items={dbState.notebook || []}
              folders={dbState.folders || []}
              formulas={formulas}
              onSaveItem={(item) => {
                updateDb((prev) => {
                  const exists = prev.notebook.some((n) => n.id === item.id);
                  return {
                    ...prev,
                    notebook: exists
                      ? prev.notebook.map((n) => (n.id === item.id ? item : n))
                      : [item, ...prev.notebook],
                  };
                });
                showToast('اتحفظت في معادلاتي المهمة!');
              }}
              onDeleteItem={(id) => {
                updateDb((prev) => ({
                  ...prev,
                  notebook: prev.notebook.filter((n) => n.id !== id),
                }));
                showToast('تم حذف المعادلة من الدفتر.');
              }}
              onAddFolder={(name) => addFolder(name)}
              onOpenInLab={(f) => tryInLab(f)}
            />
          )}

          {section === 'folders' && (
            <FoldersView
              folders={dbState.folders || []}
              folderLinks={dbState.folderLinks || {}}
              formulas={formulas}
              progress={dbState.progress || {}}
              onAddFolder={addFolder}
              onRenameFolder={renameFolder}
              onUpdateFolderColor={updateFolderColor}
              onDeleteFolder={deleteFolder}
              onToggleFormulaFolder={toggleFormulaFolder}
              onOpenFormula={openFormula}
              onOpenFolder={openFolder}
            />
          )}

          {section === 'folder' && (
            activeFolder ? (
              <FolderDetailView
                key={activeFolder.id}
                folder={activeFolder}
                linkedFormulaIds={dbState.folderLinks?.[activeFolder.id] || []}
                formulas={formulas}
                categories={categories}
                progress={dbState.progress || {}}
                onBack={() => {
                  setActiveFolderId(null);
                  navigate('folders');
                }}
                onRenameFolder={renameFolder}
                onUpdateFolderColor={updateFolderColor}
                onDeleteFolder={deleteFolder}
                onBulkLinkFormulas={bulkLinkFormulas}
                onToggleFormulaFolder={toggleFormulaFolder}
                onOpenFormula={openFormula}
              />
            ) : (
              <FoldersView
                folders={dbState.folders || []}
                folderLinks={dbState.folderLinks || {}}
                formulas={formulas}
                progress={dbState.progress || {}}
                onAddFolder={addFolder}
                onRenameFolder={renameFolder}
                onUpdateFolderColor={updateFolderColor}
                onDeleteFolder={deleteFolder}
                onToggleFormulaFolder={toggleFormulaFolder}
                onOpenFormula={openFormula}
                onOpenFolder={openFolder}
              />
            )
          )}

          {section === 'compare' && <CompareView formulas={formulas} onOpenFormula={openFormula} />}
          {section === 'generator' && <GeneratorView formulas={formulas} onTryInLab={(f) => tryInLab(f)} />}
          {section === 'debugger' && <DebuggerView formulas={formulas} onTryInLab={(f) => tryInLab(f)} />}
          {section === 'glossary' && <GlossaryView />}
          {section === 'errors' && <ErrorsView />}
          {section === 'shortcuts' && <ShortcutsView />}
          {section === 'templates' && <TemplatesView />}
          {section === 'quiz' && (
            <QuizView
              onAnswerResult={(ok) =>
                updateDb((prev) => ({
                  ...prev,
                  quizStats: {
                    ...prev.quizStats,
                    answered: prev.quizStats.answered + 1,
                    correct: prev.quizStats.correct + (ok ? 1 : 0),
                  },
                }))
              }
            />
          )}
          {section === 'challenges' && (
            <ChallengesView
              formulas={formulas}
              completedIds={dbState.quizStats?.completedChallenges || []}
              onCompleteChallenge={(chId) =>
                updateDb((prev) => {
                  const list = prev.quizStats?.completedChallenges || [];
                  if (list.includes(chId)) return prev;
                  return {
                    ...prev,
                    quizStats: {
                      ...prev.quizStats,
                      completedChallenges: [...list, chId],
                    },
                  };
                })
              }
            />
          )}
          {section === 'nested' && <NestedView onTryInLab={(f) => tryInLab(f)} />}
          {section === 'progress' && (
            <ProgressView
              progress={dbState.progress || {}}
              quizStats={dbState.quizStats || { answered: 0, correct: 0, completedChallenges: [], streakDays: 1 }}
              history={dbState.history || []}
              totalPriorityCount={priorityCount}
              onOpenFormula={openFormula}
            />
          )}
          {section === 'admin' && (
            <AdminCmsView
              formulas={formulas}
              categories={categories}
              dbState={dbState}
              onAddFormula={(f) =>
                updateDb((prev) => ({
                  ...prev,
                  customFormulas: [f, ...(prev.customFormulas || [])],
                  deletedFormulaIds: (prev.deletedFormulaIds || []).filter((x) => x !== f.id),
                }))
              }
              onDeleteFormula={(id) =>
                updateDb((prev) => ({
                  ...prev,
                  customFormulas: (prev.customFormulas || []).filter((f) => f.id !== id),
                  deletedFormulaIds: Array.from(new Set([...(prev.deletedFormulaIds || []), id])),
                }))
              }
              onAddExample={(formulaId: string, ex: FormulaExample) =>
                updateDb((prev) => ({
                  ...prev,
                  customExamples: {
                    ...(prev.customExamples || {}),
                    [formulaId]: [ex, ...(prev.customExamples?.[formulaId] || [])],
                  },
                }))
              }
              onAddCategory={(cat: FormulaCategory) =>
                updateDb((prev) => ({
                  ...prev,
                  customCategories: [...(prev.customCategories || []), cat],
                }))
              }
              onImportState={(next) => {
                setDbState(next);
                persistAcademyState(next);
              }}
              onResetAll={() => {
                resetAcademyState().then((data) => {
                  setDbState(data);
                });
              }}
            />
          )}
        </main>

        <footer className="border-t border-slate-200 dark:border-slate-800 px-6 py-5 text-center text-xs text-slate-500 dark:text-slate-400 no-print">
          أكاديمية إكسل بالمصري · شرح عملي بالعامية المصرية وتطبيق مباشر على محرك معادلات حقيقي
        </footer>
      </div>

      {/* Subtle Toast Notification */}
      {toast && (
        <div className="fixed bottom-5 left-5 z-50 rounded-lg bg-slate-900 dark:bg-emerald-700 text-white px-4 py-2.5 text-xs font-semibold shadow-lg no-print">
          {toast}
        </div>
      )}
    </div>
  );
}

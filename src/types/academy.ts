export type DifficultyLevel = 'beginner' | 'intermediate' | 'advanced' | 'pro';

export type LearningStatus = 'need_learn' | 'need_video' | 'practicing' | 'understood' | 'mastered';

export type CellPrimitive = string | number | boolean | null;

export interface FormulaParameter {
  name: string;
  required: boolean;
  description: string; // Egyptian Arabic
  example?: string;
}

export interface FormulaSyntaxVariant {
  label: string; // Egyptian Arabic title for this syntax form
  syntax: string; // Excel syntax string (without leading '=')
  description: string; // Egyptian Arabic explanation of when to use it
  example?: string; // Optional short Excel formula example
}

export interface SampleDataset {
  id: string;
  title: string;
  description: string;
  /** Row 0 is headers (row 1 in Excel), subsequent rows are data */
  rows: CellPrimitive[][];
  /** Optional formula bar hint */
  suggestedFormulas?: string[];
}

export interface FormulaExample {
  id: string;
  title: string; // Egyptian Arabic scenario title
  domain: string; // e.g., مبيعات، مخازن، موارد بشرية، محاسبة، شحن، مشاريع
  level: DifficultyLevel;
  formula: string; // Excel formula (English, LTR)
  datasetId?: string;
  /** Optional custom inline table (row 0 = header) */
  inlineTable?: CellPrimitive[][];
  /** Expected value computed by the real engine or documented */
  expectedResult: string;
  steps: string[]; // Egyptian Arabic step-by-step
  explanation: string; // Egyptian Arabic
  isCustom?: boolean;
}

export interface CommonErrorItem {
  code: string; // #N/A, #VALUE!, #REF!, etc.
  reason: string; // Egyptian Arabic
  fix: string; // Egyptian Arabic
}

export interface FormulaCategory {
  id: string;
  name: string; // Egyptian Arabic
  description: string;
  iconName: string;
}

export interface ExcelFormula {
  id: string; // uppercase e.g. 'SUMIFS'
  name: string; // e.g. 'SUMIFS'
  categoryId: string;
  isPriority: boolean; // Inside "المعادلات المطلوبة والصعبة"
  difficulty: DifficultyLevel;
  versions: string; // e.g. "Excel 365 / 2021 / 2019 / 2016 / 2013"
  versionNote?: string; // Egyptian Arabic warning if not supported everywhere
  shortDesc: string; // Egyptian Arabic 1-line summary
  detailedDesc: string; // Egyptian Arabic full explanation
  syntax: string; // e.g. SUMIFS(sum_range, criteria_range1, criteria1, ...)
  alternateSyntaxes?: FormulaSyntaxVariant[]; // Additional official or practical syntax forms
  parameters: FormulaParameter[];
  useCases: string[]; // Egyptian Arabic practical uses
  tips: string[]; // Egyptian Arabic tips
  commonErrors: CommonErrorItem[];
  alternatives: { name: string; diff: string }[];
  keywords: string[]; // Egyptian Arabic intent search keywords
  defaultDatasetId: string;
  flagshipExamples: FormulaExample[];
  isCustom?: boolean;
}

export interface NotebookFolder {
  id: string;
  name: string;
  color: string;
}

export interface NotebookItem {
  id: string;
  formulaName: string;
  title: string;
  formulaSyntax: string;
  folderId: string;
  priority: 'high' | 'medium' | 'low';
  pinned: boolean;
  status: LearningStatus;
  notes: string;
  customExplanation: string;
  customExamples: string[];
  updatedAt: string;
}

export interface ProgressRecord {
  formulaId: string;
  status: LearningStatus;
  lastVisited: string;
  practiceCount: number;
}

export interface QuizQuestion {
  id: string;
  question: string;
  formulaHint?: string;
  options: string[];
  correctIndex: number;
  explanation: string;
  level: DifficultyLevel;
  categoryId: string;
}

export interface DailyChallenge {
  id: string;
  title: string;
  story: string;
  table: CellPrimitive[][];
  goal: string;
  expectedFormulaSample: string;
  expectedValue: string;
  hint: string;
  difficulty: DifficultyLevel;
}

export interface GlossaryItem {
  id: string;
  termEn: string;
  termAr: string;
  explanation: string;
  example: string;
}

export interface ErrorGuideItem {
  code: string;
  title: string;
  meaning: string;
  commonCauses: string[];
  fixes: string[];
  preventionTip: string;
}

export interface ShortcutItem {
  keys: string;
  action: string;
  category: string;
  tip?: string;
}

export interface TemplateItem {
  id: string;
  title: string;
  description: string;
  domain: string;
  formulasUsed: string[];
  rows: CellPrimitive[][];
}

export interface AcademyDatabaseState {
  customFormulas: ExcelFormula[];
  customExamples: Record<string, FormulaExample[]>; // keyed by formulaId
  customCategories: FormulaCategory[];
  editedFormulas: Record<string, Partial<ExcelFormula>>;
  deletedFormulaIds: string[];
  notebook: NotebookItem[];
  folders: NotebookFolder[];
  folderLinks?: Record<string, string[]>; // folderId -> array of formulaIds
  progress: Record<string, ProgressRecord>;
  quizStats: {
    answered: number;
    correct: number;
    completedChallenges: string[];
    streakDays: number;
  };
  history: { id: string; query: string; type: 'search' | 'lab' | 'formula'; timestamp: string }[];
  updatedAt: string;
}

export type NavSection =
  | 'home'
  | 'priority'
  | 'library'
  | 'formula'
  | 'lab'
  | 'notebook'
  | 'folders'
  | 'folder'
  | 'compare'
  | 'generator'
  | 'debugger'
  | 'glossary'
  | 'errors'
  | 'shortcuts'
  | 'templates'
  | 'quiz'
  | 'challenges'
  | 'nested'
  | 'progress'
  | 'admin';

export const DIFFICULTY_LABELS: Record<DifficultyLevel, string> = {
  beginner: 'مبتدئ',
  intermediate: 'متوسط',
  advanced: 'متقدم',
  pro: 'محترف',
};

export const STATUS_ORDER: LearningStatus[] = [
  'need_learn',
  'need_video',
  'practicing',
  'understood',
  'mastered',
];

export const STATUS_LABELS: Record<LearningStatus, string> = {
  need_learn: 'محتاج أتعلمها',
  need_video: 'تحتاج فيديوهات لتعلمها',
  practicing: 'بتدرب عليها',
  understood: 'فهمتها',
  mastered: 'متقنها',
};

export const PRIORITY_LABELS: Record<'high' | 'medium' | 'low', string> = {
  high: 'أولوية عالية',
  medium: 'أولوية متوسطة',
  low: 'أولوية عادية',
};

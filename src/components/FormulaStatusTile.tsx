import { X } from 'lucide-react';
import type { ExcelFormula, LearningStatus } from '../types/academy';
import { STATUS_LABELS } from '../types/academy';

export const STATUS_BOX_STYLE: Record<LearningStatus, string> = {
  need_learn:
    'border-slate-300 bg-slate-100 text-slate-700 dark:border-slate-600 dark:bg-slate-800/80 dark:text-slate-200',
  need_video:
    'border-purple-300 bg-purple-50 text-purple-800 dark:border-purple-800 dark:bg-purple-950/50 dark:text-purple-300',
  practicing:
    'border-amber-300 bg-amber-50 text-amber-800 dark:border-amber-800 dark:bg-amber-950/50 dark:text-amber-300',
  understood:
    'border-sky-300 bg-sky-50 text-sky-800 dark:border-sky-800 dark:bg-sky-950/50 dark:text-sky-300',
  mastered:
    'border-emerald-300 bg-emerald-50 text-emerald-800 dark:border-emerald-800 dark:bg-emerald-950/50 dark:text-emerald-300',
};

export const STATUS_SQUARE_COLOR: Record<LearningStatus, string> = {
  need_learn: 'bg-slate-500 dark:bg-slate-400',
  need_video: 'bg-purple-600 dark:bg-purple-400',
  practicing: 'bg-amber-500 dark:bg-amber-400',
  understood: 'bg-sky-600 dark:bg-sky-400',
  mastered: 'bg-emerald-600 dark:bg-emerald-400',
};

interface FormulaStatusTileProps {
  formula: ExcelFormula;
  status?: LearningStatus;
  onOpen: (formulaId: string) => void;
  onRemove?: () => void;
  removeLabel?: string;
}

/**
 * Compact formula item showing only the formula name and a colored box
 * indicating the user's chosen learning status.
 */
export function FormulaStatusTile({
  formula,
  status,
  onOpen,
  onRemove,
  removeLabel,
}: FormulaStatusTileProps) {
  const statusBox = (
    <span
      className={`inline-flex items-center gap-1.5 rounded-md border px-2 py-1 text-[11px] font-semibold leading-none whitespace-nowrap shrink-0 ${
        status
          ? STATUS_BOX_STYLE[status]
          : 'border-dashed border-slate-300 dark:border-slate-700 bg-slate-50/70 dark:bg-[#0E1714] text-slate-400 dark:text-slate-500'
      }`}
    >
      <span
        aria-hidden="true"
        className={`w-2 h-2 rounded-[2px] shrink-0 ${
          status ? STATUS_SQUARE_COLOR[status] : 'bg-slate-300 dark:bg-slate-600'
        }`}
      />
      <span>{status ? STATUS_LABELS[status] : 'غير محددة'}</span>
    </span>
  );

  if (!onRemove) {
    return (
      <button
        type="button"
        onClick={() => onOpen(formula.id)}
        className="w-full rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] px-3.5 py-2.5 flex items-center justify-between gap-2.5 hover:border-emerald-600/70 transition-colors cursor-pointer text-right focus:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600"
      >
        <bdi
          dir="ltr"
          className="font-mono text-sm font-bold text-emerald-700 dark:text-emerald-400 truncate"
        >
          {formula.name}
        </bdi>
        {statusBox}
      </button>
    );
  }

  return (
    <div className="w-full rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] pr-3 pl-1.5 py-2 flex items-center justify-between gap-2 hover:border-emerald-600/70 transition-colors">
      <button
        type="button"
        onClick={() => onOpen(formula.id)}
        className="flex items-center justify-between gap-2 min-w-0 flex-1 text-right cursor-pointer focus:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600 rounded"
      >
        <bdi
          dir="ltr"
          className="font-mono text-sm font-bold text-emerald-700 dark:text-emerald-400 truncate"
        >
          {formula.name}
        </bdi>
        {statusBox}
      </button>
      <button
        type="button"
        onClick={onRemove}
        aria-label={removeLabel || `إزالة ${formula.name}`}
        className="p-1 rounded-md text-slate-400 hover:text-red-600 hover:bg-red-50 dark:hover:bg-red-950/30 shrink-0 cursor-pointer"
      >
        <X className="w-3.5 h-3.5" />
      </button>
    </div>
  );
}

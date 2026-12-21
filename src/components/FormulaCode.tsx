import { useState } from 'react';
import { Check, Copy } from 'lucide-react';
import { highlightFormulaTokens } from '../engine/formulaEngine';

interface FormulaCodeProps {
  formula: string;
  compact?: boolean;
  showCopy?: boolean;
}

const TOKEN_CLASSES: Record<string, string> = {
  function: 'text-emerald-700 dark:text-emerald-400 font-semibold',
  cell: 'text-sky-700 dark:text-sky-300',
  string: 'text-amber-700 dark:text-amber-300',
  number: 'text-violet-700 dark:text-violet-300',
  boolean: 'text-indigo-700 dark:text-indigo-300 font-semibold',
  error: 'text-red-600 dark:text-red-400 font-semibold',
  operator: 'text-slate-600 dark:text-slate-400',
  paren: 'text-slate-500 dark:text-slate-400',
  comma: 'text-slate-500 dark:text-slate-400',
  whitespace: '',
};

export function FormulaCode({ formula, compact = false, showCopy = true }: FormulaCodeProps) {
  const [copied, setCopied] = useState(false);
  const tokens = highlightFormulaTokens(formula);

  const handleCopy = () => {
    navigator.clipboard?.writeText(formula).catch(() => {});
    setCopied(true);
    setTimeout(() => setCopied(false), 1600);
  };

  return (
    <div
      className={`group flex items-center justify-between gap-3 rounded-lg border border-slate-200 dark:border-slate-700/80 bg-slate-50 dark:bg-[#0D1613] ${
        compact ? 'px-3 py-2 text-xs' : 'px-4 py-3 text-sm'
      }`}
    >
      <code className="formula-ltr overflow-x-auto whitespace-nowrap flex-1 select-all">
        {tokens.map((t, i) => (
          <span key={i} className={TOKEN_CLASSES[t.type] || ''}>
            {t.text}
          </span>
        ))}
      </code>
      {showCopy && (
        <button
          type="button"
          onClick={handleCopy}
          aria-label="نسخ المعادلة"
          className="inline-flex items-center gap-1.5 rounded-md px-2.5 py-1 text-xs font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
        >
          {copied ? (
            <>
              <Check className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
              <span className="text-emerald-700 dark:text-emerald-400">اتنسخت</span>
            </>
          ) : (
            <>
              <Copy className="w-3.5 h-3.5" />
              <span>نسخ</span>
            </>
          )}
        </button>
      )}
    </div>
  );
}

import { useState } from 'react';
import { Check, Copy } from 'lucide-react';
import { highlightFormulaTokens } from '../engine/formulaEngine';
import {
  convertFormulaToSemicolon,
  hasOutsideQuoteComma,
  splitStringTokenParts,
} from '../utils/formulaBidi';

interface FormulaCodeProps {
  formula: string;
  compact?: boolean;
  showCopy?: boolean;
}

interface FormulaTextProps {
  formula: string;
  colored?: boolean;
  className?: string;
}

export const FORMULA_TOKEN_CLASSES: Record<string, string> = {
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

/**
 * Renders an Excel formula strictly left-to-right while isolating Arabic string
 * literals in <bdi dir="rtl"> so adjacent Arabic arguments never visually swap.
 */
export function FormulaText({ formula, colored = true, className = '' }: FormulaTextProps) {
  const tokens = highlightFormulaTokens(formula);

  return (
    <span className={`formula-ltr ${className}`}>
      {tokens.map((t, i) => {
        const tokenClass = colored ? FORMULA_TOKEN_CLASSES[t.type] || '' : '';
        if (t.type === 'string') {
          const parts = splitStringTokenParts(t.text);
          if (parts.isArabic) {
            return (
              <span key={i} className={tokenClass}>
                {parts.prefix}
                <bdi dir="rtl" className="font-sans">
                  {parts.content}
                </bdi>
                {parts.suffix}
              </span>
            );
          }
        }
        return (
          <span key={i} className={tokenClass}>
            {t.text}
          </span>
        );
      })}
    </span>
  );
}

export function FormulaCode({ formula, compact = false, showCopy = true }: FormulaCodeProps) {
  const [copiedMode, setCopiedMode] = useState<'comma' | 'semi' | null>(null);
  const canCopySemicolon = !compact && hasOutsideQuoteComma(formula);

  const handleCopy = (mode: 'comma' | 'semi') => {
    const payload = mode === 'semi' ? convertFormulaToSemicolon(formula) : formula;
    navigator.clipboard?.writeText(payload).catch(() => {});
    setCopiedMode(mode);
    setTimeout(() => setCopiedMode(null), 1600);
  };

  return (
    <div
      className={`group flex items-center justify-between gap-3 rounded-lg border border-slate-200 dark:border-slate-700/80 bg-slate-50 dark:bg-[#0D1613] ${
        compact ? 'px-3 py-2 text-xs' : 'px-4 py-3 text-sm'
      }`}
    >
      <code className="formula-ltr overflow-x-auto whitespace-nowrap flex-1 select-all">
        <FormulaText formula={formula} />
      </code>
      {showCopy && (
        <div className="flex items-center gap-1 shrink-0">
          {canCopySemicolon && (
            <button
              type="button"
              onClick={() => handleCopy('semi')}
              title="نسخ بفاصلة منقوطة (;) لإعدادات Excel العربية أو الأوروبية"
              aria-label="نسخ المعادلة بفاصلة منقوطة"
              className="inline-flex items-center gap-1 rounded-md border border-slate-200 dark:border-slate-700 px-2 py-1 text-[11px] font-medium text-slate-500 dark:text-slate-400 hover:text-emerald-700 dark:hover:text-emerald-400 hover:border-emerald-500/60 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              {copiedMode === 'semi' ? (
                <>
                  <Check className="w-3 h-3 text-emerald-600 dark:text-emerald-400" />
                  <span className="text-emerald-700 dark:text-emerald-400">اتنسخت (;)</span>
                </>
              ) : (
                <span>نسخ (;)</span>
              )}
            </button>
          )}
          <button
            type="button"
            onClick={() => handleCopy('comma')}
            aria-label="نسخ المعادلة"
            className="inline-flex items-center gap-1.5 rounded-md px-2.5 py-1 text-xs font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-200/70 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            {copiedMode === 'comma' ? (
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
        </div>
      )}
    </div>
  );
}

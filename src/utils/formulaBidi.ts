import { highlightFormulaTokens } from '../engine/formulaEngine';

const ARABIC_CHAR_RE = /[\u0600-\u06FF]/;
const BIDI_CONTROL_RE = /[\u200E\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g;

/** Returns true when text contains Arabic script characters. */
export function hasArabicText(text: string): boolean {
  return ARABIC_CHAR_RE.test(text);
}

/** Escapes raw text so it can be inserted safely into HTML. */
export function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/** Normalizes single-line formula text from contentEditable or clipboard paste. */
export function normalizeFormulaInputText(text: string): string {
  return text
    .replace(/\u00A0/g, ' ')
    .replace(/[\r\n\t]+/g, '')
    .replace(BIDI_CONTROL_RE, '');
}

export const INLINE_TOKEN_CLASSES: Record<string, string> = {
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
 * Generates BiDi-safe, XSS-safe HTML for a single-line contentEditable Excel formula bar.
 * Arabic text inside quoted string tokens is isolated inside <bdi dir="rtl"> while
 * quotes remain outside, keeping exact left-to-right argument order during editing.
 */
export function buildHighlightedFormulaHtml(formula: string): string {
  if (!formula) return '';
  const tokens = highlightFormulaTokens(formula);

  return tokens
    .map((t) => {
      const cls = INLINE_TOKEN_CLASSES[t.type] || '';
      if (t.type === 'string') {
        const parts = splitStringTokenParts(t.text);
        if (parts.isArabic) {
          const inner = `${escapeHtml(parts.prefix)}<bdi dir="rtl" class="font-sans">${escapeHtml(parts.content)}</bdi>${escapeHtml(parts.suffix)}`;
          return cls ? `<span class="${cls}">${inner}</span>` : inner;
        }
      }
      const escaped = escapeHtml(t.text);
      return cls ? `<span class="${cls}">${escaped}</span>` : escaped;
    })
    .join('');
}

/**
 * Splits a quoted string token so quotes stay outside the isolated RTL <bdi>
 * run, preventing browser Unicode BiDi from swapping adjacent Arabic arguments.
 */
export function splitStringTokenParts(tokenText: string): {
  prefix: string;
  content: string;
  suffix: string;
  isArabic: boolean;
} {
  const hasStartQuote = tokenText.startsWith('"');
  const hasEndQuote = tokenText.length > (hasStartQuote ? 1 : 0) && tokenText.endsWith('"');
  const startIdx = hasStartQuote ? 1 : 0;
  const endIdx = hasEndQuote ? tokenText.length - 1 : tokenText.length;
  const content = tokenText.slice(startIdx, endIdx);
  return {
    prefix: hasStartQuote ? '"' : '',
    content,
    suffix: hasEndQuote ? '"' : '',
    isArabic: hasArabicText(content),
  };
}

/** Returns true when the formula has at least one ASCII comma outside double quotes. */
export function hasOutsideQuoteComma(formula: string): boolean {
  let inQuotes = false;
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"') {
      if (inQuotes && formula[i + 1] === '"') {
        i++;
        continue;
      }
      inQuotes = !inQuotes;
      continue;
    }
    if (!inQuotes && ch === ',') {
      return true;
    }
  }
  return false;
}

/**
 * Converts argument separator commas outside quoted strings to semicolons
 * for Excel installations configured with Arabic/European list separators.
 */
export function convertFormulaToSemicolon(formula: string): string {
  let inQuotes = false;
  let out = '';
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"') {
      out += ch;
      if (inQuotes && formula[i + 1] === '"') {
        out += formula[++i];
        continue;
      }
      inQuotes = !inQuotes;
      continue;
    }
    out += !inQuotes && ch === ',' ? ';' : ch;
  }
  return out;
}

/**
 * Splits a formula's outermost function call into its ordered top-level arguments,
 * respecting nested parentheses, quoted strings, escaped quotes, and `,` or `;` separators.
 */
export function parseOuterFormulaCall(
  formula: string
): { fnName: string; args: string[] } | null {
  const trimmed = formula.trim();
  const match = trimmed.match(/^=?\s*([A-Za-z_][A-Za-z0-9_.]*)\s*\(([\s\S]*)\)\s*$/);
  if (!match) return null;

  const fnName = match[1].toUpperCase();
  const body = match[2];
  if (!body.trim()) return { fnName, args: [] };

  const args: string[] = [];
  let current = '';
  let depth = 0;
  let inQuotes = false;

  for (let i = 0; i < body.length; i++) {
    const ch = body[i];
    if (ch === '"') {
      current += ch;
      if (inQuotes && body[i + 1] === '"') {
        current += body[++i];
        continue;
      }
      inQuotes = !inQuotes;
      continue;
    }
    if (!inQuotes) {
      if (ch === '(') {
        depth++;
      } else if (ch === ')') {
        depth = Math.max(0, depth - 1);
      } else if (depth === 0 && (ch === ',' || ch === ';')) {
        args.push(current.trim());
        current = '';
        continue;
      }
    }
    current += ch;
  }
  args.push(current.trim());

  return { fnName, args };
}

export interface OuterFormulaDetails {
  hasEquals: boolean;
  fnName: string;
  separator: ',' | ';';
  args: string[];
}

/**
 * Parses a formula's outermost function call while preserving leading `=` and
 * the argument separator (`,` or `;`) so edits can be rebuilt without altering style.
 */
export function parseOuterFormulaDetails(formula: string): OuterFormulaDetails | null {
  const trimmed = formula.trim();
  const match = trimmed.match(/^(=?)\s*([A-Za-z_][A-Za-z0-9_.]*)\s*\(([\s\S]*)\)\s*$/);
  if (!match) return null;

  const hasEquals = match[1] === '=';
  const fnName = match[2].toUpperCase();
  const body = match[3];
  if (!body.trim()) return { hasEquals, fnName, separator: ',', args: [] };

  const args: string[] = [];
  let current = '';
  let depth = 0;
  let inQuotes = false;
  let detectedSeparator: ',' | ';' | null = null;

  for (let i = 0; i < body.length; i++) {
    const ch = body[i];
    if (ch === '"') {
      current += ch;
      if (inQuotes && body[i + 1] === '"') {
        current += body[++i];
        continue;
      }
      inQuotes = !inQuotes;
      continue;
    }
    if (!inQuotes) {
      if (ch === '(') {
        depth++;
      } else if (ch === ')') {
        depth = Math.max(0, depth - 1);
      } else if (depth === 0 && (ch === ',' || ch === ';')) {
        if (!detectedSeparator) detectedSeparator = ch;
        args.push(current.trim());
        current = '';
        continue;
      }
    }
    current += ch;
  }
  args.push(current.trim());

  // If parentheses are unbalanced, refuse structured editing to avoid corrupting the formula.
  if (depth !== 0 || inQuotes) return null;

  return {
    hasEquals,
    fnName,
    separator: detectedSeparator || ',',
    args,
  };
}

/** Rebuilds a formula string from structured outer-call details in exact argument order. */
export function rebuildOuterFormulaCall(details: OuterFormulaDetails): string {
  const prefix = details.hasEquals ? '=' : '';
  return `${prefix}${details.fnName}(${details.args.join(details.separator)})`;
}

/**
 * Checks whether an argument is a single quoted Excel string literal (respecting
 * escaped double quotes `""` inside). If so, returns the unescaped text value.
 */
export function parseStringArg(arg: string): {
  isString: boolean;
  value: string;
  isArabic: boolean;
} {
  const trimmed = arg.trim();
  if (trimmed.length < 2 || !trimmed.startsWith('"') || !trimmed.endsWith('"')) {
    return { isString: false, value: arg, isArabic: hasArabicText(arg) };
  }

  let unescaped = '';
  for (let i = 1; i < trimmed.length - 1; i++) {
    const ch = trimmed[i];
    if (ch === '"') {
      if (i + 1 < trimmed.length - 1 && trimmed[i + 1] === '"') {
        unescaped += '"';
        i++;
      } else {
        // Contains an unescaped quote in the middle -> e.g. "A"&"B" concatenation.
        return { isString: false, value: arg, isArabic: hasArabicText(arg) };
      }
    } else {
      unescaped += ch;
    }
  }

  return {
    isString: true,
    value: unescaped,
    isArabic: hasArabicText(unescaped),
  };
}

/** Wraps plain text in Excel double quotes, escaping embedded double quotes. */
export function formatStringArg(text: string): string {
  return `"${text.replace(/"/g, '""')}"`;
}

/**
 * Returns true when editing the formula inside a native <input> risks browser
 * Unicode BiDi visually swapping adjacent Arabic arguments.
 */
export function shouldDefaultToArgEditor(formula: string): boolean {
  if (!hasArabicText(formula)) return false;
  const parsed = parseOuterFormulaDetails(formula);
  return Boolean(parsed && parsed.args.length >= 2);
}

import type { ExcelFormula } from '../types/academy';

export interface BulkFormulaParseResult {
  totalLines: number;
  toAdd: ExcelFormula[];
  alreadyLinked: ExcelFormula[];
  unmatched: string[];
  duplicateCount: number;
}

/**
 * Extracts a candidate Excel function name from a single line of user input.
 * Supports plain names (`sumifs`), formulas (`=SUMIFS(A1:A10, ...)`),
 * bullets/numbering (`- VLOOKUP`, `1. INDEX`), and `_xlfn.` prefixes.
 */
export function normalizeFormulaLine(rawLine: string): string {
  let cleaned = rawLine.trim();
  if (!cleaned) return '';

  // Remove common leading bullet/list prefixes like "- ", "* ", "• ", "1. ", "2) "
  cleaned = cleaned.replace(/^(?:[-*•]+|\d+[.)\-:]?)\s+/, '').trim();
  // Remove leading '='
  cleaned = cleaned.replace(/^=+/, '').trim();
  // Remove Excel internal prefix _xlfn.
  cleaned = cleaned.replace(/^_xlfn\./i, '').trim();

  if (!cleaned) return '';

  // Extract leading Excel identifier (letters, digits, underscores, dots)
  const match = cleaned.match(/^([A-Za-z_][A-Za-z0-9_.]*)/);
  if (match) {
    return match[1].toUpperCase();
  }

  return cleaned.toUpperCase();
}

/**
 * Parses multiline formula text (one formula per line) and classifies each line
 * against the academy formula library and the folder's already-linked IDs.
 */
export function parseBulkFormulaLines(
  rawText: string,
  formulas: ExcelFormula[],
  existingFormulaIds: string[]
): BulkFormulaParseResult {
  const byKey = new Map<string, ExcelFormula>();
  for (const formula of formulas) {
    byKey.set(formula.id.toUpperCase(), formula);
    byKey.set(formula.name.toUpperCase(), formula);
  }

  const existingSet = new Set(existingFormulaIds.map((id) => id.toUpperCase()));
  const seenMatched = new Set<string>();
  const seenUnmatched = new Set<string>();

  const toAdd: ExcelFormula[] = [];
  const alreadyLinked: ExcelFormula[] = [];
  const unmatched: string[] = [];

  const lines = rawText.split(/\r?\n/);
  let totalLines = 0;
  let duplicateCount = 0;

  for (const rawLine of lines) {
    const trimmed = rawLine.trim();
    if (!trimmed) continue;
    totalLines += 1;

    const token = normalizeFormulaLine(trimmed);
    const matched = token ? byKey.get(token) : undefined;

    if (matched) {
      const idKey = matched.id.toUpperCase();
      if (seenMatched.has(idKey)) {
        duplicateCount += 1;
        continue;
      }
      seenMatched.add(idKey);

      if (existingSet.has(idKey)) {
        alreadyLinked.push(matched);
      } else {
        toAdd.push(matched);
      }
    } else {
      const rawKey = (token || trimmed).toUpperCase();
      if (seenUnmatched.has(rawKey)) {
        duplicateCount += 1;
        continue;
      }
      seenUnmatched.add(rawKey);
      unmatched.push(trimmed);
    }
  }

  return {
    totalLines,
    toAdd,
    alreadyLinked,
    unmatched,
    duplicateCount,
  };
}

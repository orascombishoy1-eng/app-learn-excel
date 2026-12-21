import { FORMULAS_PART_1 } from './formulasPart1';
import { FORMULAS_PART_2 } from './formulasPart2';
import { FORMULAS_PART_3 } from './formulasPart3';
import { FORMULAS_EXTRAS } from './formulasExtras';
import { FORMULA_ALTERNATE_SYNTAXES } from './formulaSyntaxes';
import type { ExcelFormula } from '../types/academy';

export const REQUIRED_PRIORITY_NAMES: string[] = [
  'XMATCH', 'INDEX', 'MATCH', 'VLOOKUP', 'HLOOKUP', 'LOOKUP', 'OFFSET', 'INDIRECT', 'HYPERLINK',
  'FILTER', 'SORT', 'SORTBY', 'UNIQUE', 'SEQUENCE', 'CHOOSEROWS', 'CHOOSECOLS',
  'IF', 'IFS', 'AND', 'OR', 'XOR', 'NOT', 'IFERROR', 'IFNA',
  'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS', 'AVERAGEIF', 'AVERAGEIFS', 'MAXIFS', 'MINIFS',
  'AGGREGATE', 'SUBTOTAL', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'AVERAGE', 'AVERAGEA', 'LARGE', 'SMALL',
  'LEFT', 'RIGHT', 'MID', 'LEN', 'SEARCH', 'REPLACE', 'SUBSTITUTE', 'CONCAT', 'CONCATENATE',
  'ISBLANK', 'ISERR', 'ISERROR', 'ISNONTEXT', 'ISNUMBER', 'ISTEXT',
  'DSUM', 'DCOUNT', 'DCOUNTA', 'DMAX', 'DMIN', 'DGET',
  'TODAY', 'NOW', 'DATE', 'TIME', 'DATEVALUE', 'TIMEVALUE', 'YEAR', 'MONTH', 'DAY',
  'HOUR', 'MINUTE', 'SECOND', 'EOMONTH', 'EDATE', 'NETWORKDAYS', 'NETWORKDAYS.INTL',
  'WORKDAY', 'WORKDAY.INTL', 'DATEDIF', 'YEARFRAC', 'WEEKDAY', 'WEEKNUM', 'ISOWEEKNUM', 'DAYS', 'DAYS360',
];

const RAW_FORMULAS: ExcelFormula[] = [
  ...FORMULAS_PART_1,
  ...FORMULAS_PART_2,
  ...FORMULAS_PART_3,
  ...FORMULAS_EXTRAS,
];

export const BASE_FORMULAS: ExcelFormula[] = RAW_FORMULAS.map((f) => {
  const extra = FORMULA_ALTERNATE_SYNTAXES[f.id];
  return extra ? { ...f, alternateSyntaxes: extra } : f;
});

export const BASE_FORMULA_MAP: Record<string, ExcelFormula> = Object.fromEntries(
  BASE_FORMULAS.map((f) => [f.id, f])
);

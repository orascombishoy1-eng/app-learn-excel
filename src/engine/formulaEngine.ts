import type { CellPrimitive } from '../types/academy';

export type ExcelErrorCode =
  | '#DIV/0!'
  | '#VALUE!'
  | '#NAME?'
  | '#N/A'
  | '#REF!'
  | '#NUM!'
  | '#ERROR!';

export interface ExcelError {
  __excelError: true;
  code: ExcelErrorCode;
  message?: string;
}

export function isExcelError(val: unknown): val is ExcelError {
  return (
    typeof val === 'object' &&
    val !== null &&
    '__excelError' in val &&
    (val as ExcelError).__excelError === true
  );
}

export function makeError(code: ExcelErrorCode, message?: string): ExcelError {
  return { __excelError: true, code, message };
}

export type EvalScalar = CellPrimitive | ExcelError;
export type EvalMatrix = EvalScalar[][];
export type EvalValue = EvalScalar | EvalMatrix;

export interface EvalResult {
  value: EvalValue;
  displayValue: string;
  isArray: boolean;
  arrayRows?: EvalScalar[][];
  error?: ExcelError;
  errorAdvice?: string; // Egyptian Arabic explanation & fix
  usedFunctions: string[];
}

export interface HighlightToken {
  type: 'operator' | 'function' | 'cell' | 'string' | 'number' | 'boolean' | 'paren' | 'comma' | 'error' | 'whitespace';
  text: string;
}

// ---------- Date Serial Helpers (Excel 1900 epoch, UTC safe) ----------
const MS_PER_DAY = 86400000;
const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30);

export function dateToSerial(date: Date): number {
  const utc = Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate());
  const timeFrac =
    (date.getUTCHours() * 3600 + date.getUTCMinutes() * 60 + date.getUTCSeconds()) / 86400;
  return Math.round((utc - EXCEL_EPOCH_UTC) / MS_PER_DAY) + timeFrac;
}

export function serialToDate(serial: number): Date {
  const ms = EXCEL_EPOCH_UTC + Math.round(serial * 86400) * 1000;
  return new Date(ms);
}

export function parseDateLike(val: unknown): Date | null {
  if (val === null || val === undefined || val === '') return null;
  if (val instanceof Date && !isNaN(val.getTime())) return val;
  if (typeof val === 'number' && isFinite(val)) {
    return serialToDate(val);
  }
  const s = String(val).trim();
  if (!s) return null;
  // ISO YYYY-MM-DD or YYYY/MM/DD
  let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?$/);
  if (m) {
    const [, y, mo, d, hh = '0', mm = '0', ss = '0'] = m;
    const dt = new Date(Date.UTC(Number(y), Number(mo) - 1, Number(d), Number(hh), Number(mm), Number(ss)));
    if (!isNaN(dt.getTime())) return dt;
  }
  // DD/MM/YYYY or DD-MM-YYYY
  m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (m) {
    const [, d, mo, y] = m;
    const dt = new Date(Date.UTC(Number(y), Number(mo) - 1, Number(d)));
    if (!isNaN(dt.getTime())) return dt;
  }
  // Time only HH:MM(:SS)
  m = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (m) {
    const [, hh, mm, ss = '0'] = m;
    return new Date(Date.UTC(1899, 11, 30, Number(hh), Number(mm), Number(ss)));
  }
  // Numeric string as serial
  if (/^\d+(\.\d+)?$/.test(s)) {
    const num = Number(s);
    if (num > 1 && num < 100000) return serialToDate(num);
  }
  const parsed = Date.parse(s);
  if (!isNaN(parsed)) return new Date(parsed);
  return null;
}

function formatISODate(d: Date): string {
  const y = d.getUTCFullYear();
  const m = String(d.getUTCMonth() + 1).padStart(2, '0');
  const day = String(d.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

function isWeekendDay(dayOfWeekSun0: number, weekendArg: string | number | undefined): boolean {
  // Excel weekend string is 7 chars Mon..Sun where '1' = weekend
  if (typeof weekendArg === 'string' && /^[01]{7}$/.test(weekendArg)) {
    const monIdx = (dayOfWeekSun0 + 6) % 7;
    return weekendArg[monIdx] === '1';
  }
  const code = weekendArg === undefined ? 1 : Number(weekendArg);
  // Default Sat+Sun (1)
  const map: Record<number, number[]> = {
    1: [6, 0], // Sat, Sun
    2: [0, 1], // Sun, Mon
    3: [1, 2], // Mon, Tue
    4: [2, 3], // Tue, Wed
    5: [3, 4], // Wed, Thu
    6: [4, 5], // Thu, Fri
    7: [5, 6], // Fri, Sat (Egypt standard!)
    11: [0],
    12: [1],
    13: [2],
    14: [3],
    15: [4],
    16: [5],
    17: [6],
  };
  const days = map[code] ?? [6, 0];
  return days.includes(dayOfWeekSun0);
}

// ---------- Cell & Range Utilities ----------
export function colLettersToIndex(letters: string): number {
  let idx = 0;
  const up = letters.toUpperCase();
  for (let i = 0; i < up.length; i++) {
    idx = idx * 26 + (up.charCodeAt(i) - 64);
  }
  return idx - 1;
}

export function colIndexToLetters(index: number): string {
  let n = index + 1;
  let res = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    res = String.fromCharCode(65 + rem) + res;
    n = Math.floor((n - 1) / 26);
  }
  return res;
}

export function parseCellRef(ref: string): { col: number; row: number } | null {
  const m = ref.trim().replace(/\$/g, '').match(/^([A-Za-z]+)(\d+)$/);
  if (!m) return null;
  const row = Number(m[2]) - 1;
  if (row < 0) return null;
  return { col: colLettersToIndex(m[1]), row };
}

function getCell(grid: CellPrimitive[][], row: number, col: number): CellPrimitive {
  if (row < 0 || col < 0) return null;
  const r = grid[row];
  if (!r || col >= r.length) return null;
  const v = r[col];
  return v === undefined ? null : v;
}

function getRangeMatrix(
  grid: CellPrimitive[][],
  r1: number,
  c1: number,
  r2: number,
  c2: number
): EvalMatrix {
  const minR = Math.min(r1, r2);
  const maxR = Math.max(r1, r2);
  const minC = Math.min(c1, c2);
  const maxC = Math.max(c1, c2);
  const out: EvalMatrix = [];
  for (let r = minR; r <= maxR; r++) {
    const row: EvalScalar[] = [];
    for (let c = minC; c <= maxC; c++) {
      row.push(getCell(grid, r, c));
    }
    out.push(row);
  }
  return out;
}

function isMatrix(val: EvalValue): val is EvalMatrix {
  return Array.isArray(val);
}

function toScalar(val: EvalValue): EvalScalar {
  if (isMatrix(val)) {
    return val[0]?.[0] ?? null;
  }
  return val;
}

function flatten(val: EvalValue): EvalScalar[] {
  if (!isMatrix(val)) return [val];
  const out: EvalScalar[] = [];
  for (const row of val) {
    for (const cell of row) {
      out.push(cell);
    }
  }
  return out;
}

function toMatrix(val: EvalValue): EvalMatrix {
  if (isMatrix(val)) return val;
  return [[val]];
}

function toNumber(val: EvalValue): number | ExcelError {
  const s = toScalar(val);
  if (isExcelError(s)) return s;
  if (s === null || s === '') return 0;
  if (typeof s === 'boolean') return s ? 1 : 0;
  if (typeof s === 'number') return isFinite(s) ? s : makeError('#NUM!');
  const str = String(s).trim().replace(/,/g, '');
  if (str === '') return 0;
  if (str.endsWith('%')) {
    const n = Number(str.slice(0, -1));
    if (!isNaN(n)) return n / 100;
  }
  const n = Number(str);
  if (!isNaN(n)) return n;
  const d = parseDateLike(str);
  if (d) return dateToSerial(d);
  return makeError('#VALUE!');
}

function toStringVal(val: EvalValue): string | ExcelError {
  const s = toScalar(val);
  if (isExcelError(s)) return s;
  if (s === null) return '';
  if (typeof s === 'boolean') return s ? 'TRUE' : 'FALSE';
  return String(s);
}

function toBoolean(val: EvalValue): boolean | ExcelError {
  const s = toScalar(val);
  if (isExcelError(s)) return s;
  if (typeof s === 'boolean') return s;
  if (typeof s === 'number') return s !== 0;
  if (s === null || s === '') return false;
  const up = String(s).trim().toUpperCase();
  if (up === 'TRUE') return true;
  if (up === 'FALSE') return false;
  return makeError('#VALUE!');
}

function wildcardToRegex(pattern: string): RegExp {
  let regexStr = '^';
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i];
    if (ch === '~' && i + 1 < pattern.length) {
      regexStr += pattern[++i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    } else if (ch === '*') {
      regexStr += '.*';
    } else if (ch === '?') {
      regexStr += '.';
    } else {
      regexStr += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
  }
  regexStr += '$';
  return new RegExp(regexStr, 'i');
}

export function matchesCriteria(cellVal: EvalScalar, criteria: EvalScalar): boolean {
  if (isExcelError(cellVal) || isExcelError(criteria)) {
    return isExcelError(cellVal) && isExcelError(criteria) && cellVal.code === criteria.code;
  }
  if (criteria === null) return cellVal === null || cellVal === '';
  if (typeof criteria === 'number') {
    const n = toNumber(cellVal);
    if (typeof cellVal === 'string' && cellVal.trim() === '') return false;
    return !isExcelError(n) && n === criteria;
  }
  if (typeof criteria === 'boolean') {
    return typeof cellVal === 'boolean' && cellVal === criteria;
  }
  const cStr = String(criteria).trim();
  const opMatch = cStr.match(/^(<=|>=|<>|<|>|=)(.*)$/);
  if (opMatch) {
    const [, op, rhsRaw] = opMatch;
    const rhs = rhsRaw.trim();
    if (rhs === '' && (op === '=' || op === '<>')) {
      const isEmpty = cellVal === null || cellVal === '';
      return op === '=' ? isEmpty : !isEmpty;
    }
    const rhsNum = Number(rhs.replace(/,/g, ''));
    const cellNum = typeof cellVal === 'number' ? cellVal : Number(String(cellVal ?? '').replace(/,/g, ''));
    const cellIsEmpty = cellVal === null || cellVal === '';
    if (!isNaN(rhsNum) && rhs !== '' && !cellIsEmpty && !isNaN(cellNum)) {
      if (op === '=') return cellNum === rhsNum;
      if (op === '<>') return cellNum !== rhsNum;
      if (op === '<') return cellNum < rhsNum;
      if (op === '<=') return cellNum <= rhsNum;
      if (op === '>') return cellNum > rhsNum;
      if (op === '>=') return cellNum >= rhsNum;
    }
    // Date comparison
    const rhsDate = parseDateLike(rhs);
    const cellDate = parseDateLike(cellVal);
    if (rhsDate && cellDate) {
      const rT = rhsDate.getTime();
      const cT = cellDate.getTime();
      if (op === '=') return cT === rT;
      if (op === '<>') return cT !== rT;
      if (op === '<') return cT < rT;
      if (op === '<=') return cT <= rT;
      if (op === '>') return cT > rT;
      if (op === '>=') return cT >= rT;
    }
    const cs = String(cellVal ?? '').toLowerCase();
    const rs = rhs.toLowerCase();
    if (op === '=') return cs === rs;
    if (op === '<>') return cs !== rs;
    if (op === '<') return cs < rs;
    if (op === '<=') return cs <= rs;
    if (op === '>') return cs > rs;
    if (op === '>=') return cs >= rs;
  }

  // Wildcard or exact text match
  if (cStr.includes('*') || cStr.includes('?') || cStr.includes('~')) {
    if (cellVal === null) return false;
    return wildcardToRegex(cStr).test(String(cellVal));
  }
  if (cellVal === null) return cStr === '';
  return String(cellVal).trim().toLowerCase() === cStr.toLowerCase();
}

function valuesEqual(a: EvalScalar, b: EvalScalar): boolean {
  if (isExcelError(a) || isExcelError(b)) return false;
  if (a === null && (b === null || b === '')) return true;
  if (b === null && (a === null || a === '')) return true;
  if (typeof a === 'number' && typeof b === 'number') return a === b;
  if (typeof a === 'boolean' && typeof b === 'boolean') return a === b;
  return String(a).trim().toLowerCase() === String(b).trim().toLowerCase();
}

function compareValues(a: EvalScalar, b: EvalScalar): number {
  if (a === null && b === null) return 0;
  if (a === null) return -1;
  if (b === null) return 1;
  if (typeof a === 'number' && typeof b === 'number') return a - b;
  if (typeof a === 'boolean' && typeof b === 'boolean') return (a ? 1 : 0) - (b ? 1 : 0);
  if (typeof a === 'number' && typeof b !== 'number') return -1;
  if (typeof a !== 'number' && typeof b === 'number') return 1;
  return String(a).localeCompare(String(b), 'ar');
}

function numericValues(vals: EvalScalar[]): number[] {
  const nums: number[] = [];
  for (const v of vals) {
    if (typeof v === 'number' && isFinite(v)) nums.push(v);
  }
  return nums;
}

// ---------- Tokenizer for Parser ----------
type TokenKind =
  | 'NUMBER'
  | 'STRING'
  | 'BOOL'
  | 'IDENT'
  | 'REF'
  | 'OP'
  | 'LPAREN'
  | 'RPAREN'
  | 'COMMA'
  | 'COLON'
  | 'ERROR'
  | 'EOF';

interface Token {
  kind: TokenKind;
  value: string;
}

function tokenize(expr: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  while (i < expr.length) {
    const ch = expr[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '"') {
      let str = '';
      i++;
      while (i < expr.length) {
        if (expr[i] === '"' && expr[i + 1] === '"') {
          str += '"';
          i += 2;
        } else if (expr[i] === '"') {
          i++;
          break;
        } else {
          str += expr[i++];
        }
      }
      tokens.push({ kind: 'STRING', value: str });
      continue;
    }
    if (ch === '#') {
      const rest = expr.slice(i);
      const errMatch = rest.match(/^#(DIV\/0!|VALUE!|NAME\?|N\/A|REF!|NUM!|ERROR!)/i);
      if (errMatch) {
        tokens.push({ kind: 'ERROR', value: errMatch[0].toUpperCase() });
        i += errMatch[0].length;
        continue;
      }
    }
    if (/[0-9]/.test(ch) || (ch === '.' && /[0-9]/.test(expr[i + 1] ?? ''))) {
      let num = '';
      while (i < expr.length && /[0-9.]/.test(expr[i])) {
        num += expr[i++];
      }
      tokens.push({ kind: 'NUMBER', value: num });
      continue;
    }
    if (ch === '(') {
      tokens.push({ kind: 'LPAREN', value: '(' });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ kind: 'RPAREN', value: ')' });
      i++;
      continue;
    }
    if (ch === ',' || ch === ';') {
      tokens.push({ kind: 'COMMA', value: ',' });
      i++;
      continue;
    }
    if (ch === ':') {
      tokens.push({ kind: 'COLON', value: ':' });
      i++;
      continue;
    }
    if (['<=', '>=', '<>'].includes(expr.slice(i, i + 2))) {
      tokens.push({ kind: 'OP', value: expr.slice(i, i + 2) });
      i += 2;
      continue;
    }
    if ('+-*/^&=<>{}%'.includes(ch)) {
      tokens.push({ kind: 'OP', value: ch });
      i++;
      continue;
    }
    if (/[A-Za-z_$]/.test(ch)) {
      let id = '';
      while (i < expr.length && /[A-Za-z0-9_.$]/.test(expr[i])) {
        id += expr[i++];
      }
      const up = id.toUpperCase();
      // Distinguish function call (followed by '(') vs cell ref vs boolean vs identifier
      let nextIdx = i;
      while (nextIdx < expr.length && /\s/.test(expr[nextIdx])) nextIdx++;
      if (expr[nextIdx] === '(') {
        tokens.push({ kind: 'IDENT', value: up });
      } else if (up === 'TRUE' || up === 'FALSE') {
        tokens.push({ kind: 'BOOL', value: up });
      } else if (/^\$?[A-Za-z]{1,3}\$?[0-9]+$/.test(id)) {
        tokens.push({ kind: 'REF', value: id.toUpperCase() });
      } else {
        tokens.push({ kind: 'IDENT', value: up });
      }
      continue;
    }
    i++;
  }
  tokens.push({ kind: 'EOF', value: '' });
  return tokens;
}

// ---------- AST ----------
type ASTNode =
  | { type: 'num'; value: number }
  | { type: 'str'; value: string }
  | { type: 'bool'; value: boolean }
  | { type: 'err'; code: ExcelErrorCode }
  | { type: 'ref'; ref: string }
  | { type: 'range'; start: string; end: string }
  | { type: 'unary'; op: string; arg: ASTNode }
  | { type: 'binary'; op: string; left: ASTNode; right: ASTNode }
  | { type: 'call'; name: string; args: ASTNode[] };

class Parser {
  private pos = 0;
  private tokens: Token[];
  constructor(tokens: Token[]) {
    this.tokens = tokens;
  }
  private peek(): Token {
    return this.tokens[this.pos] ?? { kind: 'EOF', value: '' };
  }
  private eat(): Token {
    return this.tokens[this.pos++];
  }

  parse(): ASTNode {
    const node = this.parseComparison();
    if (this.peek().kind !== 'EOF') {
      return { type: 'err', code: '#ERROR!' };
    }
    return node;
  }

  private parseComparison(): ASTNode {
    let left = this.parseConcat();
    while (this.peek().kind === 'OP' && ['=', '<>', '<', '<=', '>', '>='].includes(this.peek().value)) {
      const op = this.eat().value;
      const right = this.parseConcat();
      left = { type: 'binary', op, left, right };
    }
    return left;
  }

  private parseConcat(): ASTNode {
    let left = this.parseAddSub();
    while (this.peek().kind === 'OP' && this.peek().value === '&') {
      const op = this.eat().value;
      const right = this.parseAddSub();
      left = { type: 'binary', op, left, right };
    }
    return left;
  }

  private parseAddSub(): ASTNode {
    let left = this.parseMulDiv();
    while (this.peek().kind === 'OP' && ['+', '-'].includes(this.peek().value)) {
      const op = this.eat().value;
      const right = this.parseMulDiv();
      left = { type: 'binary', op, left, right };
    }
    return left;
  }

  private parseMulDiv(): ASTNode {
    let left = this.parsePower();
    while (this.peek().kind === 'OP' && ['*', '/'].includes(this.peek().value)) {
      const op = this.eat().value;
      const right = this.parsePower();
      left = { type: 'binary', op, left, right };
    }
    return left;
  }

  private parsePower(): ASTNode {
    let left = this.parseUnary();
    while (this.peek().kind === 'OP' && this.peek().value === '^') {
      const op = this.eat().value;
      const right = this.parseUnary();
      left = { type: 'binary', op, left, right };
    }
    return left;
  }

  private parseUnary(): ASTNode {
    if (this.peek().kind === 'OP' && (this.peek().value === '-' || this.peek().value === '+')) {
      const op = this.eat().value;
      const arg = this.parseUnary();
      return { type: 'unary', op, arg };
    }
    return this.parsePostfix();
  }

  private parsePostfix(): ASTNode {
    let node = this.parsePrimary();
    while (this.peek().kind === 'OP' && this.peek().value === '%') {
      this.eat();
      node = { type: 'binary', op: '/', left: node, right: { type: 'num', value: 100 } };
    }
    return node;
  }

  private parsePrimary(): ASTNode {
    const t = this.peek();
    if (t.kind === 'NUMBER') {
      this.eat();
      return { type: 'num', value: Number(t.value) };
    }
    if (t.kind === 'STRING') {
      this.eat();
      return { type: 'str', value: t.value };
    }
    if (t.kind === 'BOOL') {
      this.eat();
      return { type: 'bool', value: t.value === 'TRUE' };
    }
    if (t.kind === 'ERROR') {
      this.eat();
      return { type: 'err', code: t.value as ExcelErrorCode };
    }
    if (t.kind === 'REF') {
      const start = this.eat().value;
      if (this.peek().kind === 'COLON') {
        this.eat();
        const endTok = this.eat();
        if (endTok.kind !== 'REF') return { type: 'err', code: '#REF!' };
        return { type: 'range', start, end: endTok.value };
      }
      return { type: 'ref', ref: start };
    }
    if (t.kind === 'IDENT') {
      const name = this.eat().value;
      if (this.peek().kind === 'LPAREN') {
        this.eat();
        const args: ASTNode[] = [];
        if (this.peek().kind !== 'RPAREN') {
          while (true) {
            if (this.peek().kind === 'COMMA') {
              args.push({ type: 'str', value: '__OMITTED__' });
            } else {
              args.push(this.parseComparison());
            }
            if (this.peek().kind === 'COMMA') {
              this.eat();
            } else {
              break;
            }
          }
        }
        if (this.peek().kind === 'RPAREN') this.eat();
        return { type: 'call', name, args };
      }
      return { type: 'err', code: '#NAME?' };
    }
    if (t.kind === 'LPAREN') {
      this.eat();
      const inner = this.parseComparison();
      if (this.peek().kind === 'RPAREN') this.eat();
      return inner;
    }
    return { type: 'err', code: '#ERROR!' };
  }
}

// ---------- Database Criteria Helper ----------
function getMatchingDbRows(database: EvalMatrix, criteria: EvalMatrix): number[] {
  if (database.length < 2 || criteria.length < 2) return [];
  const dbHeaders = database[0].map((h) => String(h ?? '').trim().toLowerCase());
  const critHeaders = criteria[0].map((h) => String(h ?? '').trim().toLowerCase());

  const matches: number[] = [];
  for (let r = 1; r < database.length; r++) {
    let rowMatchesAnyCritRow = false;
    for (let cr = 1; cr < criteria.length; cr++) {
      let rowMatchesAllCols = true;
      let hasAnyCond = false;
      for (let cc = 0; cc < critHeaders.length; cc++) {
        const cond = criteria[cr][cc];
        if (cond === null || cond === '') continue;
        hasAnyCond = true;
        const dbColIdx = dbHeaders.indexOf(critHeaders[cc]);
        if (dbColIdx === -1) {
          rowMatchesAllCols = false;
          break;
        }
        if (!matchesCriteria(database[r][dbColIdx], cond)) {
          rowMatchesAllCols = false;
          break;
        }
      }
      if (!hasAnyCond || rowMatchesAllCols) {
        rowMatchesAnyCritRow = true;
        break;
      }
    }
    if (rowMatchesAnyCritRow) matches.push(r);
  }
  return matches;
}

function resolveDbFieldIndex(database: EvalMatrix, fieldVal: EvalValue): number {
  const s = toScalar(fieldVal);
  if (typeof s === 'number') return Math.floor(s) - 1;
  const target = String(s ?? '').trim().toLowerCase();
  return database[0].findIndex((h) => String(h ?? '').trim().toLowerCase() === target);
}

// ---------- Main Function Evaluator ----------
interface EvalCtx {
  grid: CellPrimitive[][];
  usedFunctions: Set<string>;
}

function isOmitted(node?: ASTNode): boolean {
  return !node || (node.type === 'str' && node.value === '__OMITTED__');
}

function evalNode(node: ASTNode, ctx: EvalCtx): EvalValue {
  switch (node.type) {
    case 'num':
      return node.value;
    case 'str':
      return node.value === '__OMITTED__' ? null : node.value;
    case 'bool':
      return node.value;
    case 'err':
      return makeError(node.code);
    case 'ref': {
      const p = parseCellRef(node.ref);
      if (!p) return makeError('#REF!');
      return getCell(ctx.grid, p.row, p.col);
    }
    case 'range': {
      const s = parseCellRef(node.start);
      const e = parseCellRef(node.end);
      if (!s || !e) return makeError('#REF!');
      return getRangeMatrix(ctx.grid, s.row, s.col, e.row, e.col);
    }
    case 'unary': {
      const v = toNumber(evalNode(node.arg, ctx));
      if (isExcelError(v)) return v;
      return node.op === '-' ? -v : v;
    }
    case 'binary': {
      const lv = evalNode(node.left, ctx);
      const rv = evalNode(node.right, ctx);
      const applyScalarOp = (aRaw: EvalValue, bRaw: EvalValue): EvalScalar => {
        if (node.op === '&') {
          const ls = toStringVal(aRaw);
          const rs = toStringVal(bRaw);
          if (isExcelError(ls)) return ls;
          if (isExcelError(rs)) return rs;
          return ls + rs;
        }
        if (['=', '<>', '<', '<=', '>', '>='].includes(node.op)) {
          const a = toScalar(aRaw);
          const b = toScalar(bRaw);
          if (isExcelError(a)) return a;
          if (isExcelError(b)) return b;
          if (node.op === '=') return valuesEqual(a, b);
          if (node.op === '<>') return !valuesEqual(a, b);
          const cmp = compareValues(a, b);
          if (node.op === '<') return cmp < 0;
          if (node.op === '<=') return cmp <= 0;
          if (node.op === '>') return cmp > 0;
          if (node.op === '>=') return cmp >= 0;
        }
        const ln = toNumber(aRaw);
        const rn = toNumber(bRaw);
        if (isExcelError(ln)) return ln;
        if (isExcelError(rn)) return rn;
        if (node.op === '+') return ln + rn;
        if (node.op === '-') return ln - rn;
        if (node.op === '*') return ln * rn;
        if (node.op === '/') {
          if (rn === 0) return makeError('#DIV/0!');
          return ln / rn;
        }
        if (node.op === '^') return Math.pow(ln, rn);
        return makeError('#ERROR!');
      };

      if (isMatrix(lv) || isMatrix(rv)) {
        const lm = toMatrix(lv);
        const rm = toMatrix(rv);
        const rows = Math.max(lm.length, rm.length);
        const cols = Math.max(lm[0]?.length ?? 1, rm[0]?.length ?? 1);
        const out: EvalMatrix = [];
        for (let r = 0; r < rows; r++) {
          const rowOut: EvalScalar[] = [];
          for (let c = 0; c < cols; c++) {
            const a = lm[r < lm.length ? r : 0]?.[c < (lm[0]?.length ?? 1) ? c : 0] ?? null;
            const b = rm[r < rm.length ? r : 0]?.[c < (rm[0]?.length ?? 1) ? c : 0] ?? null;
            rowOut.push(applyScalarOp(a, b));
          }
          out.push(rowOut);
        }
        return out;
      }
      return applyScalarOp(lv, rv);
    }
    case 'call':
      return evalFunction(node.name, node.args, ctx);
  }
}

function getRefBounds(node: ASTNode): { r1: number; c1: number; r2: number; c2: number } | null {
  if (node.type === 'ref') {
    const p = parseCellRef(node.ref);
    return p ? { r1: p.row, c1: p.col, r2: p.row, c2: p.col } : null;
  }
  if (node.type === 'range') {
    const s = parseCellRef(node.start);
    const e = parseCellRef(node.end);
    return s && e ? { r1: Math.min(s.row, e.row), c1: Math.min(s.col, e.col), r2: Math.max(s.row, e.row), c2: Math.max(s.col, e.col) } : null;
  }
  return null;
}

function evalFunction(nameRaw: string, args: ASTNode[], ctx: EvalCtx): EvalValue {
  const name = nameRaw.toUpperCase();
  ctx.usedFunctions.add(name);
  const ev = (i: number) => (args[i] && !isOmitted(args[i]) ? evalNode(args[i], ctx) : null);

  // Lazy / special control-flow functions
  if (name === 'IF') {
    const cond = toBoolean(ev(0));
    if (isExcelError(cond)) return cond;
    if (cond) return args[1] && !isOmitted(args[1]) ? evalNode(args[1], ctx) : true;
    return args[2] && !isOmitted(args[2]) ? evalNode(args[2], ctx) : false;
  }
  if (name === 'IFS') {
    for (let i = 0; i < args.length; i += 2) {
      const cond = toBoolean(ev(i));
      if (isExcelError(cond)) return cond;
      if (cond) return ev(i + 1);
    }
    return makeError('#N/A');
  }
  if (name === 'IFERROR') {
    const val = ev(0);
    if (isExcelError(val)) return ev(1);
    return val;
  }
  if (name === 'IFNA') {
    const val = ev(0);
    if (isExcelError(val) && val.code === '#N/A') return ev(1);
    return val;
  }
  if (name === 'SWITCH') {
    const target = toScalar(ev(0));
    for (let i = 1; i + 1 < args.length; i += 2) {
      const candidate = toScalar(ev(i));
      if (valuesEqual(target, candidate)) return ev(i + 1);
    }
    if (args.length % 2 === 0) return ev(args.length - 1);
    return makeError('#N/A');
  }
  if (name === 'OFFSET') {
    const bounds = args[0] ? getRefBounds(args[0]) : null;
    if (!bounds) return makeError('#VALUE!');
    const rOff = toNumber(ev(1));
    const cOff = toNumber(ev(2));
    if (isExcelError(rOff)) return rOff;
    if (isExcelError(cOff)) return cOff;
    const h = args[3] && !isOmitted(args[3]) ? toNumber(ev(3)) : bounds.r2 - bounds.r1 + 1;
    const w = args[4] && !isOmitted(args[4]) ? toNumber(ev(4)) : bounds.c2 - bounds.c1 + 1;
    if (isExcelError(h) || isExcelError(w) || h <= 0 || w <= 0) return makeError('#REF!');
    const nr1 = bounds.r1 + Math.trunc(rOff);
    const nc1 = bounds.c1 + Math.trunc(cOff);
    if (nr1 < 0 || nc1 < 0) return makeError('#REF!');
    const mat = getRangeMatrix(ctx.grid, nr1, nc1, nr1 + Math.trunc(h) - 1, nc1 + Math.trunc(w) - 1);
    return mat.length === 1 && mat[0].length === 1 ? mat[0][0] : mat;
  }
  if (name === 'ROW') {
    if (!args[0]) return 1;
    const b = getRefBounds(args[0]);
    return b ? b.r1 + 1 : makeError('#VALUE!');
  }
  if (name === 'ROWS') {
    const b = args[0] ? getRefBounds(args[0]) : null;
    if (b) return b.r2 - b.r1 + 1;
    const v = ev(0);
    return isMatrix(v) ? v.length : 1;
  }
  if (name === 'COLUMN') {
    if (!args[0]) return 1;
    const b = getRefBounds(args[0]);
    return b ? b.c1 + 1 : makeError('#VALUE!');
  }
  if (name === 'COLUMNS') {
    const b = args[0] ? getRefBounds(args[0]) : null;
    if (b) return b.c2 - b.c1 + 1;
    const v = ev(0);
    return isMatrix(v) ? (v[0]?.length ?? 0) : 1;
  }
  if (name === 'INDIRECT') {
    const refStr = toStringVal(ev(0));
    if (isExcelError(refStr)) return refStr;
    const clean = refStr.trim().replace(/\$/g, '');
    if (clean.includes(':')) {
      const [s, e] = clean.split(':');
      const sp = parseCellRef(s);
      const ep = parseCellRef(e);
      if (!sp || !ep) return makeError('#REF!');
      return getRangeMatrix(ctx.grid, sp.row, sp.col, ep.row, ep.col);
    }
    const p = parseCellRef(clean);
    if (!p) return makeError('#REF!');
    return getCell(ctx.grid, p.row, p.col);
  }
  if (name === 'HYPERLINK') {
    const friendly = args[1] && !isOmitted(args[1]) ? toStringVal(ev(1)) : toStringVal(ev(0));
    return friendly;
  }

  // Evaluate all args eagerly for standard functions
  const vals = args.map((a) => (isOmitted(a) ? null : evalNode(a, ctx)));

  switch (name) {
    // --- Constants & Logical ---
    case 'TRUE': return true;
    case 'FALSE': return false;
    case 'NA': return makeError('#N/A');
    case 'PI': return Math.PI;
    case 'AND': {
      const items = vals.flatMap(flatten);
      if (items.length === 0) return makeError('#VALUE!');
      for (const it of items) {
        if (isExcelError(it)) return it;
        if (typeof it === 'boolean' && !it) return false;
        if (typeof it === 'number' && it === 0) return false;
      }
      return true;
    }
    case 'OR': {
      const items = vals.flatMap(flatten);
      for (const it of items) {
        if (isExcelError(it)) return it;
        if (typeof it === 'boolean' && it) return true;
        if (typeof it === 'number' && it !== 0) return true;
      }
      return false;
    }
    case 'XOR': {
      const items = vals.flatMap(flatten);
      let trueCount = 0;
      for (const it of items) {
        if (isExcelError(it)) return it;
        if (it === true || (typeof it === 'number' && it !== 0)) trueCount++;
      }
      return trueCount % 2 === 1;
    }
    case 'NOT': {
      const b = toBoolean(vals[0] ?? false);
      return isExcelError(b) ? b : !b;
    }
    case 'CHOOSE': {
      const idx = toNumber(vals[0] ?? 0);
      if (isExcelError(idx)) return idx;
      const i = Math.trunc(idx);
      if (i < 1 || i >= vals.length) return makeError('#VALUE!');
      return vals[i];
    }

    // --- Math & Rounding ---
    case 'SUM': {
      let total = 0;
      for (const v of vals) {
        for (const c of flatten(v)) {
          if (isExcelError(c)) return c;
          if (typeof c === 'number') total += c;
        }
      }
      return total;
    }
    case 'SUMPRODUCT': {
      if (vals.length === 0) return makeError('#VALUE!');
      const mats = vals.map(flatten);
      const len = mats[0].length;
      if (mats.some((m) => m.length !== len)) return makeError('#VALUE!');
      let total = 0;
      for (let i = 0; i < len; i++) {
        let prod = 1;
        for (const m of mats) {
          const item = m[i];
          if (typeof item === 'boolean') prod *= item ? 1 : 0;
          else if (typeof item === 'number') prod *= item;
          else prod *= 0;
        }
        total += prod;
      }
      return total;
    }
    case 'PRODUCT': {
      const nums = numericValues(vals.flatMap(flatten));
      if (nums.length === 0) return 0;
      return nums.reduce((a, b) => a * b, 1);
    }
    case 'ABS': {
      const n = toNumber(vals[0] ?? 0);
      return isExcelError(n) ? n : Math.abs(n);
    }
    case 'POWER': {
      const b = toNumber(vals[0] ?? 0);
      const e = toNumber(vals[1] ?? 0);
      if (isExcelError(b)) return b;
      if (isExcelError(e)) return e;
      return Math.pow(b, e);
    }
    case 'SQRT': {
      const n = toNumber(vals[0] ?? 0);
      if (isExcelError(n)) return n;
      if (n < 0) return makeError('#NUM!');
      return Math.sqrt(n);
    }
    case 'MOD': {
      const n = toNumber(vals[0] ?? 0);
      const d = toNumber(vals[1] ?? 1);
      if (isExcelError(n)) return n;
      if (isExcelError(d)) return d;
      if (d === 0) return makeError('#DIV/0!');
      return ((n % d) + d) % d;
    }
    case 'INT': {
      const n = toNumber(vals[0] ?? 0);
      return isExcelError(n) ? n : Math.floor(n);
    }
    case 'TRUNC': {
      const n = toNumber(vals[0] ?? 0);
      const d = vals[1] !== null && vals[1] !== undefined ? toNumber(vals[1]) : 0;
      if (isExcelError(n)) return n;
      if (isExcelError(d)) return d;
      const factor = Math.pow(10, Math.trunc(d));
      return Math.trunc(n * factor) / factor;
    }
    case 'ROUND': {
      const n = toNumber(vals[0] ?? 0);
      const d = toNumber(vals[1] ?? 0);
      if (isExcelError(n)) return n;
      if (isExcelError(d)) return d;
      const factor = Math.pow(10, Math.trunc(d));
      return Math.round((n + Number.EPSILON) * factor) / factor;
    }
    case 'ROUNDUP': {
      const n = toNumber(vals[0] ?? 0);
      const d = toNumber(vals[1] ?? 0);
      if (isExcelError(n)) return n;
      if (isExcelError(d)) return d;
      const factor = Math.pow(10, Math.trunc(d));
      return (n >= 0 ? Math.ceil(n * factor - 1e-12) : Math.floor(n * factor + 1e-12)) / factor;
    }
    case 'ROUNDDOWN': {
      const n = toNumber(vals[0] ?? 0);
      const d = toNumber(vals[1] ?? 0);
      if (isExcelError(n)) return n;
      if (isExcelError(d)) return d;
      const factor = Math.pow(10, Math.trunc(d));
      return (n >= 0 ? Math.floor(n * factor + 1e-12) : Math.ceil(n * factor - 1e-12)) / factor;
    }
    case 'CEILING': {
      const n = toNumber(vals[0] ?? 0);
      const sig = toNumber(vals[1] ?? 1);
      if (isExcelError(n)) return n;
      if (isExcelError(sig)) return sig;
      if (sig === 0) return 0;
      return Math.ceil(n / sig) * sig;
    }
    case 'FLOOR': {
      const n = toNumber(vals[0] ?? 0);
      const sig = toNumber(vals[1] ?? 1);
      if (isExcelError(n)) return n;
      if (isExcelError(sig)) return sig;
      if (sig === 0) return makeError('#DIV/0!');
      return Math.floor(n / sig) * sig;
    }
    case 'MROUND': {
      const n = toNumber(vals[0] ?? 0);
      const mult = toNumber(vals[1] ?? 1);
      if (isExcelError(n)) return n;
      if (isExcelError(mult)) return mult;
      if (mult === 0) return 0;
      return Math.round(n / mult) * mult;
    }

    // --- Statistics ---
    case 'AVERAGE': {
      const nums = numericValues(vals.flatMap(flatten));
      if (nums.length === 0) return makeError('#DIV/0!');
      return nums.reduce((a, b) => a + b, 0) / nums.length;
    }
    case 'AVERAGEA': {
      const items = vals.flatMap(flatten).filter((v) => v !== null);
      if (items.length === 0) return makeError('#DIV/0!');
      let sum = 0;
      for (const it of items) {
        if (isExcelError(it)) return it;
        if (typeof it === 'number') sum += it;
        else if (typeof it === 'boolean') sum += it ? 1 : 0;
        // strings evaluate to 0 in AVERAGEA
      }
      return sum / items.length;
    }
    case 'COUNT': {
      return numericValues(vals.flatMap(flatten)).length;
    }
    case 'COUNTA': {
      return vals.flatMap(flatten).filter((v) => v !== null && v !== '').length;
    }
    case 'COUNTBLANK': {
      return vals.flatMap(flatten).filter((v) => v === null || v === '').length;
    }
    case 'MAX': {
      const nums = numericValues(vals.flatMap(flatten));
      return nums.length === 0 ? 0 : Math.max(...nums);
    }
    case 'MIN': {
      const nums = numericValues(vals.flatMap(flatten));
      return nums.length === 0 ? 0 : Math.min(...nums);
    }
    case 'MEDIAN': {
      const nums = numericValues(vals.flatMap(flatten)).sort((a, b) => a - b);
      if (nums.length === 0) return makeError('#NUM!');
      const mid = Math.floor(nums.length / 2);
      return nums.length % 2 === 0 ? (nums[mid - 1] + nums[mid]) / 2 : nums[mid];
    }
    case 'MODE': {
      const nums = numericValues(vals.flatMap(flatten));
      const counts = new Map<number, number>();
      let best = nums[0];
      let bestCount = 0;
      for (const n of nums) {
        const c = (counts.get(n) ?? 0) + 1;
        counts.set(n, c);
        if (c > bestCount) {
          bestCount = c;
          best = n;
        }
      }
      return bestCount <= 1 ? makeError('#N/A') : best;
    }
    case 'LARGE': {
      const nums = numericValues(flatten(vals[0] ?? null)).sort((a, b) => b - a);
      const k = toNumber(vals[1] ?? 1);
      if (isExcelError(k)) return k;
      const idx = Math.trunc(k) - 1;
      if (idx < 0 || idx >= nums.length) return makeError('#NUM!');
      return nums[idx];
    }
    case 'SMALL': {
      const nums = numericValues(flatten(vals[0] ?? null)).sort((a, b) => a - b);
      const k = toNumber(vals[1] ?? 1);
      if (isExcelError(k)) return k;
      const idx = Math.trunc(k) - 1;
      if (idx < 0 || idx >= nums.length) return makeError('#NUM!');
      return nums[idx];
    }
    case 'STDEV':
    case 'STDEV.S': {
      const nums = numericValues(vals.flatMap(flatten));
      if (nums.length < 2) return makeError('#DIV/0!');
      const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
      const variance = nums.reduce((s, n) => s + Math.pow(n - mean, 2), 0) / (nums.length - 1);
      return Math.sqrt(variance);
    }
    case 'SUBTOTAL': {
      const fnNum = toNumber(vals[0] ?? 9);
      if (isExcelError(fnNum)) return fnNum;
      const code = Math.trunc(fnNum) > 100 ? Math.trunc(fnNum) - 100 : Math.trunc(fnNum);
      const items = vals.slice(1).flatMap(flatten);
      const nums = numericValues(items);
      switch (code) {
        case 1: return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : makeError('#DIV/0!');
        case 2: return nums.length;
        case 3: return items.filter((v) => v !== null && v !== '').length;
        case 4: return nums.length ? Math.max(...nums) : 0;
        case 5: return nums.length ? Math.min(...nums) : 0;
        case 6: return nums.length ? nums.reduce((a, b) => a * b, 1) : 0;
        case 9: return nums.reduce((a, b) => a + b, 0);
        default: return nums.reduce((a, b) => a + b, 0);
      }
    }
    case 'AGGREGATE': {
      const fnNum = toNumber(vals[0] ?? 9);
      const opt = toNumber(vals[1] ?? 0);
      if (isExcelError(fnNum) || isExcelError(opt)) return makeError('#VALUE!');
      const code = Math.trunc(fnNum);
      const ignoreErrors = [2, 3, 6, 7].includes(Math.trunc(opt));
      const rawItems = flatten(vals[2] ?? null);
      const cleanItems = ignoreErrors ? rawItems.filter((v) => !isExcelError(v)) : rawItems;
      for (const it of cleanItems) {
        if (isExcelError(it)) return it;
      }
      const nums = numericValues(cleanItems);
      switch (code) {
        case 1: return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : makeError('#DIV/0!');
        case 2: return nums.length;
        case 3: return cleanItems.filter((v) => v !== null && v !== '').length;
        case 4: return nums.length ? Math.max(...nums) : 0;
        case 5: return nums.length ? Math.min(...nums) : 0;
        case 9: return nums.reduce((a, b) => a + b, 0);
        case 14: {
          const k = toNumber(vals[3] ?? 1);
          if (isExcelError(k)) return k;
          const sorted = [...nums].sort((a, b) => b - a);
          return sorted[Math.trunc(k) - 1] ?? makeError('#NUM!');
        }
        case 15: {
          const k = toNumber(vals[3] ?? 1);
          if (isExcelError(k)) return k;
          const sorted = [...nums].sort((a, b) => a - b);
          return sorted[Math.trunc(k) - 1] ?? makeError('#NUM!');
        }
        default: return nums.reduce((a, b) => a + b, 0);
      }
    }

    // --- Conditional Aggregation ---
    case 'SUMIF': {
      const range = flatten(vals[0] ?? null);
      const crit = toScalar(vals[1] ?? null);
      const sumRange = vals[2] ? flatten(vals[2]) : range;
      let total = 0;
      for (let i = 0; i < range.length; i++) {
        if (matchesCriteria(range[i], crit)) {
          const v = sumRange[i];
          if (typeof v === 'number') total += v;
        }
      }
      return total;
    }
    case 'SUMIFS': {
      const sumRange = flatten(vals[0] ?? null);
      let total = 0;
      for (let i = 0; i < sumRange.length; i++) {
        let ok = true;
        for (let j = 1; j + 1 < vals.length; j += 2) {
          const cRange = flatten(vals[j]);
          const crit = toScalar(vals[j + 1]);
          if (!matchesCriteria(cRange[i] ?? null, crit)) {
            ok = false;
            break;
          }
        }
        if (ok && typeof sumRange[i] === 'number') total += sumRange[i] as number;
      }
      return total;
    }
    case 'COUNTIF': {
      const range = flatten(vals[0] ?? null);
      const crit = toScalar(vals[1] ?? null);
      let cnt = 0;
      for (const item of range) {
        if (matchesCriteria(item, crit)) cnt++;
      }
      return cnt;
    }
    case 'COUNTIFS': {
      if (vals.length < 2) return 0;
      const len = flatten(vals[0]).length;
      let cnt = 0;
      for (let i = 0; i < len; i++) {
        let ok = true;
        for (let j = 0; j + 1 < vals.length; j += 2) {
          const cRange = flatten(vals[j]);
          const crit = toScalar(vals[j + 1]);
          if (!matchesCriteria(cRange[i] ?? null, crit)) {
            ok = false;
            break;
          }
        }
        if (ok) cnt++;
      }
      return cnt;
    }
    case 'AVERAGEIF': {
      const range = flatten(vals[0] ?? null);
      const crit = toScalar(vals[1] ?? null);
      const avgRange = vals[2] ? flatten(vals[2]) : range;
      let sum = 0;
      let cnt = 0;
      for (let i = 0; i < range.length; i++) {
        if (matchesCriteria(range[i], crit) && typeof avgRange[i] === 'number') {
          sum += avgRange[i] as number;
          cnt++;
        }
      }
      return cnt === 0 ? makeError('#DIV/0!') : sum / cnt;
    }
    case 'AVERAGEIFS': {
      const avgRange = flatten(vals[0] ?? null);
      let sum = 0;
      let cnt = 0;
      for (let i = 0; i < avgRange.length; i++) {
        let ok = true;
        for (let j = 1; j + 1 < vals.length; j += 2) {
          const cRange = flatten(vals[j]);
          const crit = toScalar(vals[j + 1]);
          if (!matchesCriteria(cRange[i] ?? null, crit)) {
            ok = false;
            break;
          }
        }
        if (ok && typeof avgRange[i] === 'number') {
          sum += avgRange[i] as number;
          cnt++;
        }
      }
      return cnt === 0 ? makeError('#DIV/0!') : sum / cnt;
    }
    case 'MAXIFS': {
      const range = flatten(vals[0] ?? null);
      const matched: number[] = [];
      for (let i = 0; i < range.length; i++) {
        let ok = true;
        for (let j = 1; j + 1 < vals.length; j += 2) {
          const cRange = flatten(vals[j]);
          const crit = toScalar(vals[j + 1]);
          if (!matchesCriteria(cRange[i] ?? null, crit)) {
            ok = false;
            break;
          }
        }
        if (ok && typeof range[i] === 'number') matched.push(range[i] as number);
      }
      return matched.length === 0 ? 0 : Math.max(...matched);
    }
    case 'MINIFS': {
      const range = flatten(vals[0] ?? null);
      const matched: number[] = [];
      for (let i = 0; i < range.length; i++) {
        let ok = true;
        for (let j = 1; j + 1 < vals.length; j += 2) {
          const cRange = flatten(vals[j]);
          const crit = toScalar(vals[j + 1]);
          if (!matchesCriteria(cRange[i] ?? null, crit)) {
            ok = false;
            break;
          }
        }
        if (ok && typeof range[i] === 'number') matched.push(range[i] as number);
      }
      return matched.length === 0 ? 0 : Math.min(...matched);
    }

    // --- Lookup & Reference ---
    case 'VLOOKUP': {
      const target = toScalar(vals[0] ?? null);
      const table = toMatrix(vals[1] ?? null);
      const colIdx = toNumber(vals[2] ?? 1);
      const rangeLookup = vals[3] === null || vals[3] === undefined ? true : Boolean(toBoolean(vals[3]));
      if (isExcelError(colIdx)) return colIdx;
      const c = Math.trunc(colIdx) - 1;
      if (c < 0 || c >= (table[0]?.length ?? 0)) return makeError('#REF!');
      if (!rangeLookup) {
        for (let r = 0; r < table.length; r++) {
          if (matchesCriteria(table[r][0], target)) return table[r][c] ?? null;
        }
        return makeError('#N/A');
      }
      let bestRow = -1;
      for (let r = 0; r < table.length; r++) {
        if (compareValues(table[r][0], target) <= 0) bestRow = r;
      }
      return bestRow === -1 ? makeError('#N/A') : (table[bestRow][c] ?? null);
    }
    case 'HLOOKUP': {
      const target = toScalar(vals[0] ?? null);
      const table = toMatrix(vals[1] ?? null);
      const rowIdx = toNumber(vals[2] ?? 1);
      const rangeLookup = vals[3] === null || vals[3] === undefined ? true : Boolean(toBoolean(vals[3]));
      if (isExcelError(rowIdx)) return rowIdx;
      const r = Math.trunc(rowIdx) - 1;
      if (r < 0 || r >= table.length) return makeError('#REF!');
      const firstRow = table[0] ?? [];
      if (!rangeLookup) {
        for (let c = 0; c < firstRow.length; c++) {
          if (matchesCriteria(firstRow[c], target)) return table[r][c] ?? null;
        }
        return makeError('#N/A');
      }
      let bestCol = -1;
      for (let c = 0; c < firstRow.length; c++) {
        if (compareValues(firstRow[c], target) <= 0) bestCol = c;
      }
      return bestCol === -1 ? makeError('#N/A') : (table[r][bestCol] ?? null);
    }
    case 'LOOKUP': {
      const target = toScalar(vals[0] ?? null);
      const vec = flatten(vals[1] ?? null);
      const resVec = vals[2] ? flatten(vals[2]) : vec;
      let bestIdx = -1;
      for (let i = 0; i < vec.length; i++) {
        if (compareValues(vec[i], target) <= 0) bestIdx = i;
      }
      return bestIdx === -1 ? makeError('#N/A') : (resVec[bestIdx] ?? null);
    }
    case 'XLOOKUP': {
      const target = toScalar(vals[0] ?? null);
      const lookupArr = flatten(vals[1] ?? null);
      const returnArr = flatten(vals[2] ?? null);
      const ifNotFound = vals[3] !== undefined && vals[3] !== null ? vals[3] : makeError('#N/A');
      const matchMode = vals[4] !== null && vals[4] !== undefined ? Math.trunc(Number(toNumber(vals[4]))) : 0;
      for (let i = 0; i < lookupArr.length; i++) {
        if (matchMode === 2 ? matchesCriteria(lookupArr[i], target) : valuesEqual(lookupArr[i], target)) {
          return returnArr[i] ?? null;
        }
      }
      return ifNotFound;
    }
    case 'INDEX': {
      const arr = toMatrix(vals[0] ?? null);
      const rNum = toNumber(vals[1] ?? 1);
      const cNum = vals[2] !== null && vals[2] !== undefined ? toNumber(vals[2]) : 1;
      if (isExcelError(rNum) || isExcelError(cNum)) return makeError('#VALUE!');
      const r = Math.trunc(rNum);
      const c = Math.trunc(cNum);
      if (arr.length === 1 && arr[0].length > 1 && vals[2] === undefined) {
        if (r < 1 || r > arr[0].length) return makeError('#REF!');
        return arr[0][r - 1] ?? null;
      }
      if (r === 0) return arr.map((row) => [row[c - 1] ?? null]);
      if (c === 0) return [arr[r - 1] ?? []];
      if (r < 1 || r > arr.length || c < 1 || c > (arr[0]?.length ?? 0)) return makeError('#REF!');
      return arr[r - 1][c - 1] ?? null;
    }
    case 'MATCH': {
      const target = toScalar(vals[0] ?? null);
      const arr = flatten(vals[1] ?? null);
      const matchType = vals[2] !== null && vals[2] !== undefined ? Math.trunc(Number(toNumber(vals[2]))) : 1;
      if (matchType === 0) {
        for (let i = 0; i < arr.length; i++) {
          if (matchesCriteria(arr[i], target)) return i + 1;
        }
        return makeError('#N/A');
      }
      if (matchType === 1) {
        let best = -1;
        for (let i = 0; i < arr.length; i++) {
          if (compareValues(arr[i], target) <= 0) best = i;
        }
        return best === -1 ? makeError('#N/A') : best + 1;
      }
      // -1: smallest value >= target (descending)
      let best = -1;
      for (let i = 0; i < arr.length; i++) {
        if (compareValues(arr[i], target) >= 0) best = i;
      }
      return best === -1 ? makeError('#N/A') : best + 1;
    }
    case 'XMATCH': {
      const target = toScalar(vals[0] ?? null);
      const arr = flatten(vals[1] ?? null);
      const matchMode = vals[2] !== null && vals[2] !== undefined ? Math.trunc(Number(toNumber(vals[2]))) : 0;
      const searchMode = vals[3] !== null && vals[3] !== undefined ? Math.trunc(Number(toNumber(vals[3]))) : 1;
      const indices = searchMode === -1
        ? Array.from({ length: arr.length }, (_, i) => arr.length - 1 - i)
        : Array.from({ length: arr.length }, (_, i) => i);

      if (matchMode === 0) {
        for (const i of indices) {
          if (valuesEqual(arr[i], target)) return i + 1;
        }
        return makeError('#N/A');
      }
      if (matchMode === 2) {
        for (const i of indices) {
          if (matchesCriteria(arr[i], target)) return i + 1;
        }
        return makeError('#N/A');
      }
      if (matchMode === -1) {
        let bestIdx = -1;
        let bestVal: EvalScalar = null;
        for (const i of indices) {
          if (valuesEqual(arr[i], target)) return i + 1;
          if (compareValues(arr[i], target) < 0 && (bestIdx === -1 || compareValues(arr[i], bestVal) > 0)) {
            bestIdx = i;
            bestVal = arr[i];
          }
        }
        return bestIdx === -1 ? makeError('#N/A') : bestIdx + 1;
      }
      if (matchMode === 1) {
        let bestIdx = -1;
        let bestVal: EvalScalar = null;
        for (const i of indices) {
          if (valuesEqual(arr[i], target)) return i + 1;
          if (compareValues(arr[i], target) > 0 && (bestIdx === -1 || compareValues(arr[i], bestVal) < 0)) {
            bestIdx = i;
            bestVal = arr[i];
          }
        }
        return bestIdx === -1 ? makeError('#N/A') : bestIdx + 1;
      }
      return makeError('#N/A');
    }

    // --- Dynamic Arrays (Excel 365 / 2021) ---
    case 'FILTER': {
      const arr = toMatrix(vals[0] ?? null);
      const include = flatten(vals[1] ?? null);
      const ifEmpty = vals[2] !== undefined && vals[2] !== null ? vals[2] : makeError('#CALC!' as ExcelErrorCode);
      const out: EvalMatrix = [];
      for (let i = 0; i < arr.length; i++) {
        const inc = include[i];
        if (inc === true || (typeof inc === 'number' && inc !== 0)) {
          out.push(arr[i]);
        }
      }
      return out.length === 0 ? (isExcelError(ifEmpty) ? makeError('#N/A', 'مفيش نتائج مطابقة للشرط') : ifEmpty) : out;
    }
    case 'SORT': {
      const arr = toMatrix(vals[0] ?? null).map((r) => [...r]);
      const sortIdx = vals[1] !== null && vals[1] !== undefined ? Math.trunc(Number(toNumber(vals[1]))) - 1 : 0;
      const sortOrder = vals[2] !== null && vals[2] !== undefined ? Math.trunc(Number(toNumber(vals[2]))) : 1;
      arr.sort((a, b) => compareValues(a[sortIdx] ?? null, b[sortIdx] ?? null) * (sortOrder >= 0 ? 1 : -1));
      return arr;
    }
    case 'SORTBY': {
      const arr = toMatrix(vals[0] ?? null);
      const byArr = flatten(vals[1] ?? null);
      const order = vals[2] !== null && vals[2] !== undefined ? Math.trunc(Number(toNumber(vals[2]))) : 1;
      const pairs = arr.map((row, idx) => ({ row, key: byArr[idx] ?? null }));
      pairs.sort((a, b) => compareValues(a.key, b.key) * (order >= 0 ? 1 : -1));
      return pairs.map((p) => p.row);
    }
    case 'UNIQUE': {
      const arr = toMatrix(vals[0] ?? null);
      const seen = new Set<string>();
      const out: EvalMatrix = [];
      for (const row of arr) {
        const key = JSON.stringify(row.map((c) => (c === null ? '' : String(c).toLowerCase())));
        if (!seen.has(key)) {
          seen.add(key);
          out.push(row);
        }
      }
      return out;
    }
    case 'SEQUENCE': {
      const rows = Math.max(1, Math.trunc(Number(toNumber(vals[0] ?? 1))));
      const cols = vals[1] !== null && vals[1] !== undefined ? Math.max(1, Math.trunc(Number(toNumber(vals[1])))) : 1;
      const start = vals[2] !== null && vals[2] !== undefined ? Number(toNumber(vals[2])) : 1;
      const step = vals[3] !== null && vals[3] !== undefined ? Number(toNumber(vals[3])) : 1;
      const out: EvalMatrix = [];
      let cur = start;
      for (let r = 0; r < rows; r++) {
        const row: EvalScalar[] = [];
        for (let c = 0; c < cols; c++) {
          row.push(cur);
          cur += step;
        }
        out.push(row);
      }
      return out;
    }
    case 'CHOOSEROWS': {
      const arr = toMatrix(vals[0] ?? null);
      const out: EvalMatrix = [];
      for (let i = 1; i < vals.length; i++) {
        const idxRaw = Math.trunc(Number(toNumber(vals[i])));
        const r = idxRaw > 0 ? idxRaw - 1 : arr.length + idxRaw;
        if (r < 0 || r >= arr.length) return makeError('#VALUE!');
        out.push(arr[r]);
      }
      return out;
    }
    case 'CHOOSECOLS': {
      const arr = toMatrix(vals[0] ?? null);
      const width = arr[0]?.length ?? 0;
      const indices: number[] = [];
      for (let i = 1; i < vals.length; i++) {
        const idxRaw = Math.trunc(Number(toNumber(vals[i])));
        const c = idxRaw > 0 ? idxRaw - 1 : width + idxRaw;
        if (c < 0 || c >= width) return makeError('#VALUE!');
        indices.push(c);
      }
      return arr.map((row) => indices.map((c) => row[c] ?? null));
    }

    // --- Text Functions ---
    case 'LEFT': {
      const s = toStringVal(vals[0] ?? '');
      if (isExcelError(s)) return s;
      const n = vals[1] !== null && vals[1] !== undefined ? Math.max(0, Math.trunc(Number(toNumber(vals[1])))) : 1;
      return s.slice(0, n);
    }
    case 'RIGHT': {
      const s = toStringVal(vals[0] ?? '');
      if (isExcelError(s)) return s;
      const n = vals[1] !== null && vals[1] !== undefined ? Math.max(0, Math.trunc(Number(toNumber(vals[1])))) : 1;
      return n === 0 ? '' : s.slice(-n);
    }
    case 'MID': {
      const s = toStringVal(vals[0] ?? '');
      if (isExcelError(s)) return s;
      const start = Math.trunc(Number(toNumber(vals[1] ?? 1)));
      const count = Math.trunc(Number(toNumber(vals[2] ?? 0)));
      if (start < 1 || count < 0) return makeError('#VALUE!');
      return s.slice(start - 1, start - 1 + count);
    }
    case 'LEN': {
      const s = toStringVal(vals[0] ?? '');
      return isExcelError(s) ? s : s.length;
    }
    case 'SEARCH': {
      const find = toStringVal(vals[0] ?? '');
      const within = toStringVal(vals[1] ?? '');
      if (isExcelError(find) || isExcelError(within)) return makeError('#VALUE!');
      const startNum = vals[2] !== null && vals[2] !== undefined ? Math.trunc(Number(toNumber(vals[2]))) : 1;
      const idx = within.toLowerCase().indexOf(find.toLowerCase(), Math.max(0, startNum - 1));
      return idx === -1 ? makeError('#VALUE!') : idx + 1;
    }
    case 'FIND': {
      const find = toStringVal(vals[0] ?? '');
      const within = toStringVal(vals[1] ?? '');
      if (isExcelError(find) || isExcelError(within)) return makeError('#VALUE!');
      const startNum = vals[2] !== null && vals[2] !== undefined ? Math.trunc(Number(toNumber(vals[2]))) : 1;
      const idx = within.indexOf(find, Math.max(0, startNum - 1));
      return idx === -1 ? makeError('#VALUE!') : idx + 1;
    }
    case 'REPLACE': {
      const oldText = toStringVal(vals[0] ?? '');
      const startNum = Math.trunc(Number(toNumber(vals[1] ?? 1)));
      const numChars = Math.trunc(Number(toNumber(vals[2] ?? 0)));
      const newText = toStringVal(vals[3] ?? '');
      if (isExcelError(oldText) || isExcelError(newText)) return makeError('#VALUE!');
      if (startNum < 1 || numChars < 0) return makeError('#VALUE!');
      return oldText.slice(0, startNum - 1) + newText + oldText.slice(startNum - 1 + numChars);
    }
    case 'SUBSTITUTE': {
      const text = toStringVal(vals[0] ?? '');
      const oldT = toStringVal(vals[1] ?? '');
      const newT = toStringVal(vals[2] ?? '');
      if (isExcelError(text) || isExcelError(oldT) || isExcelError(newT)) return makeError('#VALUE!');
      if (oldT === '') return text;
      const instance = vals[3] !== null && vals[3] !== undefined ? Math.trunc(Number(toNumber(vals[3]))) : 0;
      if (instance > 0) {
        let count = 0;
        let idx = -1;
        let pos = 0;
        while ((idx = text.indexOf(oldT, pos)) !== -1) {
          count++;
          if (count === instance) {
            return text.slice(0, idx) + newT + text.slice(idx + oldT.length);
          }
          pos = idx + oldT.length;
        }
        return text;
      }
      return text.split(oldT).join(newT);
    }
    case 'CONCAT':
    case 'CONCATENATE': {
      const parts = vals.flatMap(flatten);
      let out = '';
      for (const p of parts) {
        if (isExcelError(p)) return p;
        out += p === null ? '' : String(p);
      }
      return out;
    }
    case 'TEXTJOIN': {
      const delim = toStringVal(vals[0] ?? '');
      const ignoreEmpty = Boolean(toBoolean(vals[1] ?? true));
      if (isExcelError(delim)) return delim;
      const parts = vals.slice(2).flatMap(flatten).map((v) => (v === null ? '' : String(v)));
      return (ignoreEmpty ? parts.filter((s) => s !== '') : parts).join(delim);
    }
    case 'UPPER': return String(toStringVal(vals[0] ?? '')).toUpperCase();
    case 'LOWER': return String(toStringVal(vals[0] ?? '')).toLowerCase();
    case 'PROPER': return String(toStringVal(vals[0] ?? '')).replace(/\b\w/g, (c) => c.toUpperCase());
    case 'TRIM': return String(toStringVal(vals[0] ?? '')).trim().replace(/\s+/g, ' ');
    case 'VALUE': {
      const n = toNumber(vals[0] ?? 0);
      return isExcelError(n) ? makeError('#VALUE!') : n;
    }
    case 'EXACT': return toStringVal(vals[0] ?? '') === toStringVal(vals[1] ?? '');
    case 'REPT': {
      const s = String(toStringVal(vals[0] ?? ''));
      const times = Math.max(0, Math.trunc(Number(toNumber(vals[1] ?? 0))));
      return s.repeat(Math.min(times, 500));
    }
    case 'TEXT': {
      const v = toNumber(vals[0] ?? 0);
      const fmt = String(toStringVal(vals[1] ?? '')).toLowerCase();
      if (isExcelError(v)) return v;
      if (fmt.includes('yyyy')) {
        const d = serialToDate(v);
        return fmt
          .replace('yyyy', String(d.getUTCFullYear()))
          .replace('mm', String(d.getUTCMonth() + 1).padStart(2, '0'))
          .replace('dd', String(d.getUTCDate()).padStart(2, '0'));
      }
      if (fmt.includes('%')) return `${(v * 100).toFixed(fmt.includes('.0') ? 1 : 0)}%`;
      if (fmt.includes('#,##0.00')) return v.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      if (fmt.includes('#,##0')) return Math.round(v).toLocaleString('en-US');
      return String(v);
    }

    // --- Information & Error Checking ---
    case 'ISBLANK': {
      const v = toScalar(vals[0] ?? null);
      return v === null || v === '';
    }
    case 'ISERR': {
      const v = toScalar(vals[0] ?? null);
      return isExcelError(v) && v.code !== '#N/A';
    }
    case 'ISERROR': {
      return isExcelError(toScalar(vals[0] ?? null));
    }
    case 'ISNA': {
      const v = toScalar(vals[0] ?? null);
      return isExcelError(v) && v.code === '#N/A';
    }
    case 'ISNUMBER': {
      const v = toScalar(vals[0] ?? null);
      return typeof v === 'number' && !isExcelError(v);
    }
    case 'ISTEXT': {
      const v = toScalar(vals[0] ?? null);
      return typeof v === 'string' && !isExcelError(v);
    }
    case 'ISNONTEXT': {
      const v = toScalar(vals[0] ?? null);
      return typeof v !== 'string' || isExcelError(v);
    }
    case 'ISLOGICAL': {
      return typeof toScalar(vals[0] ?? null) === 'boolean';
    }

    // --- Database Functions ---
    case 'DSUM':
    case 'DCOUNT':
    case 'DCOUNTA':
    case 'DMAX':
    case 'DMIN':
    case 'DGET': {
      const db = toMatrix(vals[0] ?? null);
      const fieldIdx = resolveDbFieldIndex(db, vals[1] ?? null);
      const crit = toMatrix(vals[2] ?? null);
      if (fieldIdx < 0) return makeError('#VALUE!');
      const rows = getMatchingDbRows(db, crit);
      const fieldVals = rows.map((r) => db[r][fieldIdx] ?? null);
      const nums = numericValues(fieldVals);
      if (name === 'DSUM') return nums.reduce((a, b) => a + b, 0);
      if (name === 'DCOUNT') return nums.length;
      if (name === 'DCOUNTA') return fieldVals.filter((v) => v !== null && v !== '').length;
      if (name === 'DMAX') return nums.length ? Math.max(...nums) : 0;
      if (name === 'DMIN') return nums.length ? Math.min(...nums) : 0;
      if (name === 'DGET') {
        if (rows.length === 0) return makeError('#VALUE!');
        if (rows.length > 1) return makeError('#NUM!');
        return fieldVals[0];
      }
      return 0;
    }

    // --- Date & Time Functions ---
    case 'TODAY': {
      const now = new Date();
      return formatISODate(new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth(), now.getUTCDate())));
    }
    case 'NOW': {
      const now = new Date();
      return `${formatISODate(now)} ${String(now.getUTCHours()).padStart(2, '0')}:${String(now.getUTCMinutes()).padStart(2, '0')}`;
    }
    case 'DATE': {
      const y = Math.trunc(Number(toNumber(vals[0] ?? 2026)));
      const m = Math.trunc(Number(toNumber(vals[1] ?? 1)));
      const d = Math.trunc(Number(toNumber(vals[2] ?? 1)));
      return formatISODate(new Date(Date.UTC(y, m - 1, d)));
    }
    case 'TIME': {
      const h = Math.trunc(Number(toNumber(vals[0] ?? 0)));
      const m = Math.trunc(Number(toNumber(vals[1] ?? 0)));
      const s = Math.trunc(Number(toNumber(vals[2] ?? 0)));
      return Number((((h * 3600 + m * 60 + s) % 86400) / 86400).toFixed(6));
    }
    case 'DATEVALUE': {
      const d = parseDateLike(toScalar(vals[0] ?? null));
      return d ? dateToSerial(d) : makeError('#VALUE!');
    }
    case 'TIMEVALUE': {
      const s = String(toStringVal(vals[0] ?? '')).trim();
      const m = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*(AM|PM))?$/i);
      if (!m) return makeError('#VALUE!');
      let hh = Number(m[1]);
      const mm = Number(m[2]);
      const ss = Number(m[3] ?? 0);
      if (m[4]?.toUpperCase() === 'PM' && hh < 12) hh += 12;
      if (m[4]?.toUpperCase() === 'AM' && hh === 12) hh = 0;
      return Number(((hh * 3600 + mm * 60 + ss) / 86400).toFixed(6));
    }
    case 'YEAR': {
      const d = parseDateLike(toScalar(vals[0] ?? null));
      return d ? d.getUTCFullYear() : makeError('#VALUE!');
    }
    case 'MONTH': {
      const d = parseDateLike(toScalar(vals[0] ?? null));
      return d ? d.getUTCMonth() + 1 : makeError('#VALUE!');
    }
    case 'DAY': {
      const d = parseDateLike(toScalar(vals[0] ?? null));
      return d ? d.getUTCDate() : makeError('#VALUE!');
    }
    case 'HOUR': {
      const raw = toScalar(vals[0] ?? null);
      if (typeof raw === 'number' && raw >= 0 && raw < 1) return Math.floor(raw * 24) % 24;
      const d = parseDateLike(raw);
      return d ? d.getUTCHours() : makeError('#VALUE!');
    }
    case 'MINUTE': {
      const raw = toScalar(vals[0] ?? null);
      if (typeof raw === 'number' && raw >= 0 && raw < 1) return Math.floor((raw * 1440) % 60);
      const d = parseDateLike(raw);
      return d ? d.getUTCMinutes() : makeError('#VALUE!');
    }
    case 'SECOND': {
      const raw = toScalar(vals[0] ?? null);
      if (typeof raw === 'number' && raw >= 0 && raw < 1) return Math.round((raw * 86400) % 60);
      const d = parseDateLike(raw);
      return d ? d.getUTCSeconds() : makeError('#VALUE!');
    }
    case 'EDATE': {
      const d = parseDateLike(toScalar(vals[0] ?? null));
      const months = Math.trunc(Number(toNumber(vals[1] ?? 0)));
      if (!d) return makeError('#VALUE!');
      const res = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + months, d.getUTCDate()));
      return formatISODate(res);
    }
    case 'EOMONTH': {
      const d = parseDateLike(toScalar(vals[0] ?? null));
      const months = Math.trunc(Number(toNumber(vals[1] ?? 0)));
      if (!d) return makeError('#VALUE!');
      const res = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + months + 1, 0));
      return formatISODate(res);
    }
    case 'DAYS': {
      const end = parseDateLike(toScalar(vals[0] ?? null));
      const start = parseDateLike(toScalar(vals[1] ?? null));
      if (!end || !start) return makeError('#VALUE!');
      return Math.round((Date.UTC(end.getUTCFullYear(), end.getUTCMonth(), end.getUTCDate()) - Date.UTC(start.getUTCFullYear(), start.getUTCMonth(), start.getUTCDate())) / MS_PER_DAY);
    }
    case 'DAYS360': {
      const start = parseDateLike(toScalar(vals[0] ?? null));
      const end = parseDateLike(toScalar(vals[1] ?? null));
      if (!start || !end) return makeError('#VALUE!');
      const d1 = Math.min(start.getUTCDate(), 30);
      const d2 = end.getUTCDate() === 31 && d1 === 30 ? 30 : end.getUTCDate();
      return (end.getUTCFullYear() - start.getUTCFullYear()) * 360 + (end.getUTCMonth() - start.getUTCMonth()) * 30 + (d2 - d1);
    }
    case 'DATEDIF': {
      const start = parseDateLike(toScalar(vals[0] ?? null));
      const end = parseDateLike(toScalar(vals[1] ?? null));
      const unit = String(toStringVal(vals[2] ?? 'D')).toUpperCase();
      if (!start || !end || end < start) return makeError('#NUM!');
      if (unit === 'D') {
        return Math.round((Date.UTC(end.getUTCFullYear(), end.getUTCMonth(), end.getUTCDate()) - Date.UTC(start.getUTCFullYear(), start.getUTCMonth(), start.getUTCDate())) / MS_PER_DAY);
      }
      let years = end.getUTCFullYear() - start.getUTCFullYear();
      let months = end.getUTCMonth() - start.getUTCMonth();
      let days = end.getUTCDate() - start.getUTCDate();
      if (days < 0) {
        months -= 1;
        const prevMonth = new Date(Date.UTC(end.getUTCFullYear(), end.getUTCMonth(), 0));
        days += prevMonth.getUTCDate();
      }
      if (months < 0) {
        years -= 1;
        months += 12;
      }
      if (unit === 'Y') return years;
      if (unit === 'M') return years * 12 + months;
      if (unit === 'YM') return months;
      if (unit === 'MD') return days;
      if (unit === 'YD') {
        const ref = new Date(Date.UTC(end.getUTCFullYear(), start.getUTCMonth(), start.getUTCDate()));
        if (ref > end) ref.setUTCFullYear(end.getUTCFullYear() - 1);
        return Math.round((end.getTime() - ref.getTime()) / MS_PER_DAY);
      }
      return makeError('#NUM!');
    }
    case 'YEARFRAC': {
      const start = parseDateLike(toScalar(vals[0] ?? null));
      const end = parseDateLike(toScalar(vals[1] ?? null));
      if (!start || !end) return makeError('#VALUE!');
      const days = Math.abs(Math.round((end.getTime() - start.getTime()) / MS_PER_DAY));
      return Number((days / 365.25).toFixed(4));
    }
    case 'NETWORKDAYS':
    case 'NETWORKDAYS.INTL': {
      const start = parseDateLike(toScalar(vals[0] ?? null));
      const end = parseDateLike(toScalar(vals[1] ?? null));
      if (!start || !end) return makeError('#VALUE!');
      const weekendArg = name === 'NETWORKDAYS.INTL' && vals[2] !== null && vals[2] !== undefined ? toScalar(vals[2]) : 1;
      const holidayArg = name === 'NETWORKDAYS.INTL' ? vals[3] : vals[2];
      const holidays = new Set<string>();
      if (holidayArg) {
        for (const h of flatten(holidayArg)) {
          const hd = parseDateLike(h);
          if (hd) holidays.add(formatISODate(hd));
        }
      }
      const sign = end >= start ? 1 : -1;
      const cur = new Date(Date.UTC((sign > 0 ? start : end).getUTCFullYear(), (sign > 0 ? start : end).getUTCMonth(), (sign > 0 ? start : end).getUTCDate()));
      const last = sign > 0 ? end : start;
      let count = 0;
      while (cur <= last) {
        if (!isWeekendDay(cur.getUTCDay(), isExcelError(weekendArg) ? 1 : (weekendArg as string | number)) && !holidays.has(formatISODate(cur))) {
          count++;
        }
        cur.setUTCDate(cur.getUTCDate() + 1);
      }
      return count * sign;
    }
    case 'WORKDAY':
    case 'WORKDAY.INTL': {
      const start = parseDateLike(toScalar(vals[0] ?? null));
      const daysToAdd = Math.trunc(Number(toNumber(vals[1] ?? 0)));
      if (!start) return makeError('#VALUE!');
      const weekendArg = name === 'WORKDAY.INTL' && vals[2] !== null && vals[2] !== undefined ? toScalar(vals[2]) : 1;
      const holidayArg = name === 'WORKDAY.INTL' ? vals[3] : vals[2];
      const holidays = new Set<string>();
      if (holidayArg) {
        for (const h of flatten(holidayArg)) {
          const hd = parseDateLike(h);
          if (hd) holidays.add(formatISODate(hd));
        }
      }
      const step = daysToAdd >= 0 ? 1 : -1;
      let remaining = Math.abs(daysToAdd);
      const cur = new Date(Date.UTC(start.getUTCFullYear(), start.getUTCMonth(), start.getUTCDate()));
      while (remaining > 0) {
        cur.setUTCDate(cur.getUTCDate() + step);
        if (!isWeekendDay(cur.getUTCDay(), isExcelError(weekendArg) ? 1 : (weekendArg as string | number)) && !holidays.has(formatISODate(cur))) {
          remaining--;
        }
      }
      return formatISODate(cur);
    }
    case 'WEEKDAY': {
      const d = parseDateLike(toScalar(vals[0] ?? null));
      if (!d) return makeError('#VALUE!');
      const type = vals[1] !== null && vals[1] !== undefined ? Math.trunc(Number(toNumber(vals[1]))) : 1;
      const sun0 = d.getUTCDay();
      if (type === 2) return ((sun0 + 6) % 7) + 1; // Mon=1..Sun=7
      if (type === 3) return (sun0 + 6) % 7; // Mon=0..Sun=6
      return sun0 + 1; // Sun=1..Sat=7
    }
    case 'WEEKNUM': {
      const d = parseDateLike(toScalar(vals[0] ?? null));
      if (!d) return makeError('#VALUE!');
      const jan1 = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
      const dayOfYear = Math.floor((d.getTime() - jan1.getTime()) / MS_PER_DAY) + 1;
      return Math.ceil((dayOfYear + jan1.getUTCDay()) / 7);
    }
    case 'ISOWEEKNUM': {
      const d = parseDateLike(toScalar(vals[0] ?? null));
      if (!d) return makeError('#VALUE!');
      const temp = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
      const dayNum = temp.getUTCDay() || 7;
      temp.setUTCDate(temp.getUTCDate() + 4 - dayNum);
      const yearStart = new Date(Date.UTC(temp.getUTCFullYear(), 0, 1));
      return Math.ceil(((temp.getTime() - yearStart.getTime()) / MS_PER_DAY + 1) / 7);
    }

    // --- Financial ---
    case 'PMT': {
      const rate = Number(toNumber(vals[0] ?? 0));
      const nper = Number(toNumber(vals[1] ?? 0));
      const pv = Number(toNumber(vals[2] ?? 0));
      if (rate === 0) return Number((-pv / nper).toFixed(2));
      const pmt = (-pv * rate * Math.pow(1 + rate, nper)) / (Math.pow(1 + rate, nper) - 1);
      return Number(pmt.toFixed(2));
    }
    case 'FV': {
      const rate = Number(toNumber(vals[0] ?? 0));
      const nper = Number(toNumber(vals[1] ?? 0));
      const pmt = Number(toNumber(vals[2] ?? 0));
      const pv = Number(toNumber(vals[3] ?? 0));
      if (rate === 0) return Number((-(pv + pmt * nper)).toFixed(2));
      const fv = -(pv * Math.pow(1 + rate, nper) + (pmt * (Math.pow(1 + rate, nper) - 1)) / rate);
      return Number(fv.toFixed(2));
    }
    case 'PV': {
      const rate = Number(toNumber(vals[0] ?? 0));
      const nper = Number(toNumber(vals[1] ?? 0));
      const pmt = Number(toNumber(vals[2] ?? 0));
      if (rate === 0) return Number((-pmt * nper).toFixed(2));
      const pv = (-pmt * (1 - Math.pow(1 + rate, -nper))) / rate;
      return Number(pv.toFixed(2));
    }
    case 'NPV': {
      const rate = Number(toNumber(vals[0] ?? 0));
      const cash = numericValues(vals.slice(1).flatMap(flatten));
      const npv = cash.reduce((sum, cf, i) => sum + cf / Math.pow(1 + rate, i + 1), 0);
      return Number(npv.toFixed(2));
    }

    // --- Engineering ---
    case 'DEC2BIN': {
      const n = Math.trunc(Number(toNumber(vals[0] ?? 0)));
      return n >= 0 ? n.toString(2) : makeError('#NUM!');
    }
    case 'BIN2DEC': {
      const s = String(toStringVal(vals[0] ?? '0')).trim();
      return /^[01]+$/.test(s) ? parseInt(s, 2) : makeError('#NUM!');
    }
    case 'DEC2HEX': {
      const n = Math.trunc(Number(toNumber(vals[0] ?? 0)));
      return n >= 0 ? n.toString(16).toUpperCase() : makeError('#NUM!');
    }
    case 'HEX2DEC': {
      const s = String(toStringVal(vals[0] ?? '0')).trim();
      return /^[0-9A-Fa-f]+$/.test(s) ? parseInt(s, 16) : makeError('#NUM!');
    }
    case 'CONVERT': {
      const n = Number(toNumber(vals[0] ?? 0));
      const from = String(toStringVal(vals[1] ?? ''));
      const to = String(toStringVal(vals[2] ?? ''));
      const key = `${from}->${to}`;
      const factors: Record<string, number> = {
        'km->mi': 0.621371,
        'mi->km': 1.60934,
        'm->cm': 100,
        'cm->m': 0.01,
        'kg->g': 1000,
        'g->kg': 0.001,
        'kg->lbm': 2.20462,
        'lbm->kg': 0.453592,
      };
      if (key === 'C->F') return Number(((n * 9) / 5 + 32).toFixed(2));
      if (key === 'F->C') return Number((((n - 32) * 5) / 9).toFixed(2));
      if (factors[key]) return Number((n * factors[key]).toFixed(4));
      return makeError('#N/A');
    }

    default:
      return makeError('#NAME?', `الدالة ${name} مش متعرفة أو محتاجة كتابة صح`);
  }
}

export function getErrorAdviceInEgyptian(code: ExcelErrorCode, formula: string): string {
  switch (code) {
    case '#DIV/0!':
      return 'أنت بتقسم على صفر أو خلية فاضية! الحل: استخدم IFERROR أو تأكد إن المقام مش صفر، مثال: =IFERROR(' + formula.replace(/^=/, '') + ', 0)';
    case '#N/A':
      return 'الدالة ملقتش القيمة اللي بتدور عليها في الجدول. راجع المسافات الزيادة (TRIM) أو اختلاف نوع البيانات (رقم vs نص)، أو غلف المعادلة بـ IFNA عشان تظهر رسالة شيك.';
    case '#VALUE!':
      return 'في نوع بيانات مش مظبوط في المعادلة (زي إنك تجمع نص مع رقم، أو التاريخ مكتوب بطريقة غلط). راجع الخلايا اللي جوه المعادلة.';
    case '#NAME?':
      return 'في اسم دالة مكتوب غلط، أو نص مكتوب من غير علامتين تنصيص " ". راجع السبيلنج بتاع الدالة وتأكد إن النصوص بين "".';
    case '#REF!':
      return 'المعادلة بتشاور على خلية أو عمود مش موجود أو اتمسح أو رقم العمود في VLOOKUP أكبر من عدد أعمدة الجدول!';
    case '#NUM!':
      return 'الرقم اللي دخلته غير صالح للدالة (زي رقم سالب جوه SQRT أو تاريخ بداية أكبر من تاريخ النهاية في DATEDIF).';
    default:
      return 'في مشكلة في طريقة كتابة المعادلة. اتأكد إن الأقواس مقفولة كلها والفواصل مكتوبة صح (,) مش علامة عربية (،).';
  }
}

export function formatEvalValue(val: EvalValue): string {
  if (isExcelError(val)) return val.code;
  if (isMatrix(val)) {
    return val.map((r) => r.map((c) => formatEvalValue(c)).join(' | ')).join('\n');
  }
  if (val === null || val === undefined) return '';
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  if (typeof val === 'number') {
    if (Number.isInteger(val)) return String(val);
    return String(Number(val.toFixed(4)));
  }
  return String(val);
}

export function evaluateFormula(formulaInput: string, grid: CellPrimitive[][]): EvalResult {
  const trimmed = formulaInput.trim();
  if (!trimmed) {
    return { value: '', displayValue: '', isArray: false, usedFunctions: [] };
  }
  const body = trimmed.startsWith('=') ? trimmed.slice(1).trim() : trimmed;
  if (!trimmed.startsWith('=')) {
    // Plain value
    return { value: trimmed, displayValue: trimmed, isArray: false, usedFunctions: [] };
  }

  // Check balanced parentheses quickly
  let depth = 0;
  let inStr = false;
  for (let i = 0; i < body.length; i++) {
    const ch = body[i];
    if (ch === '"') inStr = !inStr;
    if (!inStr) {
      if (ch === '(') depth++;
      if (ch === ')') depth--;
    }
  }
  if (depth !== 0) {
    const err = makeError('#ERROR!', 'الأقواس مش متقفلة صح');
    return {
      value: err,
      displayValue: err.code,
      isArray: false,
      error: err,
      errorAdvice:
        depth > 0
          ? `عندك ${depth} قوس مفتوح لسه متقفلش ")" في آخر المعادلة.`
          : `عندك ${Math.abs(depth)} قوس زيادة مقفول ")" مش محتاجه.`,
      usedFunctions: [],
    };
  }

  const ctx: EvalCtx = { grid, usedFunctions: new Set<string>() };
  try {
    const tokens = tokenize(body);
    const ast = new Parser(tokens).parse();
    const result = evalNode(ast, ctx);
    if (isExcelError(result)) {
      return {
        value: result,
        displayValue: result.code,
        isArray: false,
        error: result,
        errorAdvice: result.message || getErrorAdviceInEgyptian(result.code, trimmed),
        usedFunctions: Array.from(ctx.usedFunctions),
      };
    }
    if (isMatrix(result)) {
      return {
        value: result,
        displayValue: formatEvalValue(result),
        isArray: true,
        arrayRows: result,
        usedFunctions: Array.from(ctx.usedFunctions),
      };
    }
    return {
      value: result,
      displayValue: formatEvalValue(result),
      isArray: false,
      usedFunctions: Array.from(ctx.usedFunctions),
    };
  } catch {
    const err = makeError('#ERROR!');
    return {
      value: err,
      displayValue: err.code,
      isArray: false,
      error: err,
      errorAdvice: getErrorAdviceInEgyptian('#ERROR!', trimmed),
      usedFunctions: Array.from(ctx.usedFunctions),
    };
  }
}

// ---------- Syntax Highlighting Tokenizer ----------
export function highlightFormulaTokens(formula: string): HighlightToken[] {
  const tokens: HighlightToken[] = [];
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (/\s/.test(ch)) {
      let ws = '';
      while (i < formula.length && /\s/.test(formula[i])) ws += formula[i++];
      tokens.push({ type: 'whitespace', text: ws });
      continue;
    }
    if (ch === '"') {
      let s = formula[i++];
      while (i < formula.length) {
        s += formula[i];
        if (formula[i++] === '"' && formula[i] !== '"') break;
      }
      tokens.push({ type: 'string', text: s });
      continue;
    }
    if (ch === '(' || ch === ')') {
      tokens.push({ type: 'paren', text: ch });
      i++;
      continue;
    }
    if (ch === ',' || ch === ';') {
      tokens.push({ type: 'comma', text: ch });
      i++;
      continue;
    }
    if ('=+-*/^&<>:'.includes(ch)) {
      tokens.push({ type: 'operator', text: ch });
      i++;
      continue;
    }
    if (/[0-9.]/.test(ch)) {
      let n = '';
      while (i < formula.length && /[0-9.]/.test(formula[i])) n += formula[i++];
      tokens.push({ type: 'number', text: n });
      continue;
    }
    if (ch === '#') {
      let e = '';
      while (i < formula.length && /[A-Za-z0-9/!?#]/.test(formula[i])) e += formula[i++];
      tokens.push({ type: 'error', text: e });
      continue;
    }
    if (/[A-Za-z_$]/.test(ch)) {
      let id = '';
      while (i < formula.length && /[A-Za-z0-9_.$]/.test(formula[i])) id += formula[i++];
      if (formula[i] === '(') {
        tokens.push({ type: 'function', text: id });
      } else if (/^(TRUE|FALSE)$/i.test(id)) {
        tokens.push({ type: 'boolean', text: id });
      } else if (/^\$?[A-Za-z]{1,3}\$?[0-9]+$/.test(id)) {
        tokens.push({ type: 'cell', text: id });
      } else {
        tokens.push({ type: 'function', text: id });
      }
      continue;
    }
    tokens.push({ type: 'operator', text: ch });
    i++;
  }
  return tokens;
}

/** Detects the active function call and 0-based argument index around the cursor */
export function detectActiveFunctionCall(
  formula: string,
  cursorPos: number
): { name: string; argIndex: number } | null {
  const slice = formula.slice(0, cursorPos);
  const stack: { name: string; argIndex: number }[] = [];
  let inStr = false;
  for (let i = 0; i < slice.length; i++) {
    const ch = slice[i];
    if (ch === '"') inStr = !inStr;
    if (inStr) continue;
    if (ch === '(') {
      const before = slice.slice(0, i);
      const m = before.match(/([A-Za-z0-9_.]+)\s*$/);
      stack.push({ name: m ? m[1].toUpperCase() : '', argIndex: 0 });
    } else if (ch === ')') {
      stack.pop();
    } else if (ch === ',' || ch === ';') {
      if (stack.length > 0) stack[stack.length - 1].argIndex++;
    }
  }
  const top = stack[stack.length - 1];
  return top && top.name ? top : null;
}

/** Local heuristic formula corrector for instant offline feedback */
export function suggestFormulaFix(formula: string): { fixed: string; notes: string[] } {
  let fixed = formula.trim();
  const notes: string[] = [];
  if (fixed && !fixed.startsWith('=')) {
    fixed = '=' + fixed;
    notes.push('زودنا علامة = في الأول عشان Excel يفهم إن دي معادلة.');
  }
  if (fixed.includes('،')) {
    fixed = fixed.replace(/،/g, ',');
    notes.push('بدلنا الفاصلة العربية (،) بفاصلة إنجليزية (,).');
  }
  if (fixed.includes('“') || fixed.includes('”')) {
    fixed = fixed.replace(/[“”]/g, '"');
    notes.push('صلحنا علامات التنصيص الذكية لعلامات تنصيص إنجليزية عادية (").');
  }
  const commonTypos: Record<string, string> = {
    VLOKUP: 'VLOOKUP',
    VLOOKUO: 'VLOOKUP',
    SUMIFSS: 'SUMIFS',
    COUTIF: 'COUNTIF',
    COUNTI: 'COUNTIF',
    AVERGE: 'AVERAGE',
    AVARAGE: 'AVERAGE',
    IFERR: 'IFERROR',
    CONCATE: 'CONCAT',
    SUBSITUTE: 'SUBSTITUTE',
    NETWROKDAYS: 'NETWORKDAYS',
    EXMATCH: 'XMATCH',
  };
  for (const [bad, good] of Object.entries(commonTypos)) {
    const re = new RegExp(`\\b${bad}\\b`, 'gi');
    if (re.test(fixed)) {
      fixed = fixed.replace(re, good);
      notes.push(`صلحنا كتابة الدالة من ${bad} لـ ${good}.`);
    }
  }
  const openCount = (fixed.match(/\(/g) || []).length;
  const closeCount = (fixed.match(/\)/g) || []).length;
  if (openCount > closeCount) {
    fixed += ')'.repeat(openCount - closeCount);
    notes.push(`قفلنا ${openCount - closeCount} قوس كانوا مفتوحين في آخر المعادلة.`);
  }
  return { fixed, notes };
}

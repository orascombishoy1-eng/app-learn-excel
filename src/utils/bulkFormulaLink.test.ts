import test from 'node:test';
import assert from 'node:assert/strict';
import { BASE_FORMULAS } from '../data/formulas';
import { normalizeFormulaLine, parseBulkFormulaLines } from './bulkFormulaLink';

test('normalizeFormulaLine cleans formulas, casing, bullets, and prefixes', () => {
  assert.equal(normalizeFormulaLine('  sumifs  '), 'SUMIFS');
  assert.equal(normalizeFormulaLine('=INDEX(A1:B10, 1, 2)'), 'INDEX');
  assert.equal(normalizeFormulaLine('- xlookup()'), 'XLOOKUP');
  assert.equal(normalizeFormulaLine('1. NETWORKDAYS.INTL'), 'NETWORKDAYS.INTL');
  assert.equal(normalizeFormulaLine('_xlfn.FILTER(A1:A5, B1:B5>0)'), 'FILTER');
  assert.equal(normalizeFormulaLine('   '), '');
});

test('parseBulkFormulaLines separates new, already linked, duplicate, and unmatched lines', () => {
  const input = [
    'SUMIFS',
    '  index  ',
    '=MATCH(A1, B1:B10, 0)',
    'sumifs',
    '',
    '2. IFERROR',
    'UNKNOWN_FUNC_999',
    'unknown_func_999',
  ].join('\n');

  const result = parseBulkFormulaLines(input, BASE_FORMULAS, ['MATCH']);

  assert.equal(result.totalLines, 7);
  assert.deepEqual(
    result.toAdd.map((f) => f.id),
    ['SUMIFS', 'INDEX', 'IFERROR']
  );
  assert.deepEqual(
    result.alreadyLinked.map((f) => f.id),
    ['MATCH']
  );
  assert.deepEqual(result.unmatched, ['UNKNOWN_FUNC_999']);
  assert.equal(result.duplicateCount, 2);
});

test('parseBulkFormulaLines handles empty input cleanly', () => {
  const result = parseBulkFormulaLines('  \n\n  ', BASE_FORMULAS, []);
  assert.equal(result.totalLines, 0);
  assert.deepEqual(result.toAdd, []);
  assert.deepEqual(result.alreadyLinked, []);
  assert.deepEqual(result.unmatched, []);
  assert.equal(result.duplicateCount, 0);
});

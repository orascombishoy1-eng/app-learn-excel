import test from 'node:test';
import assert from 'node:assert/strict';
import { BASE_FORMULAS, REQUIRED_PRIORITY_NAMES } from './formulas';
import { FORMULA_CATEGORIES } from './categories';
import { getFormulaExampleBank } from './exampleBank';
import { smartSearchFormulas } from '../utils/smartSearch';
import { FORMULA_ALTERNATE_SYNTAXES } from './formulaSyntaxes';

test('all 87 requested priority formulas exist with zero duplicates', () => {
  const ids = BASE_FORMULAS.map((f) => f.id);
  const uniqueIds = new Set(ids);
  assert.equal(ids.length, uniqueIds.size, 'Found duplicate formula IDs');

  const missing = REQUIRED_PRIORITY_NAMES.filter((name) => !uniqueIds.has(name.toUpperCase()));
  assert.deepEqual(missing, [], `Missing priority formulas: ${missing.join(', ')}`);

  for (const name of REQUIRED_PRIORITY_NAMES) {
    const f = BASE_FORMULAS.find((x) => x.id === name.toUpperCase());
    assert.equal(f?.isPriority, true, `${name} should be marked isPriority=true`);
  }
});

test('every formula belongs to a valid category and generates 50 diverse evaluated examples', () => {
  const validCatIds = new Set(FORMULA_CATEGORIES.map((c) => c.id));
  assert.equal(FORMULA_CATEGORIES.length, 13);

  for (const f of BASE_FORMULAS) {
    assert.ok(validCatIds.has(f.categoryId), `Invalid category ${f.categoryId} on ${f.name}`);
    assert.ok(f.shortDesc.length > 5, `Short desc missing on ${f.name}`);
    assert.ok(f.syntax.includes(f.name) || f.syntax.includes('('), `Syntax invalid on ${f.name}`);
    const bank = getFormulaExampleBank(f);
    assert.ok(bank.length >= 50, `${f.name} has only ${bank.length} examples (expected >= 50)`);
    const domains = new Set(bank.map((e) => e.domain));
    assert.ok(domains.size >= 8, `${f.name} examples should span diverse domains`);
  }
});

test('Egyptian Arabic smart search recommends SUMIFS for sales-by-employee intent', () => {
  const matches = smartSearchFormulas('عايز أجمع المبيعات حسب اسم الموظف', BASE_FORMULAS);
  assert.ok(matches.length >= 2);
  const topNames = matches.slice(0, 3).map((m) => m.formula.name);
  assert.ok(topNames.includes('SUMIFS') || topNames.includes('SUMIF'), `Expected SUMIFS/SUMIF in ${topNames}`);
});

test('Egyptian Arabic smart search recommends NETWORKDAYS.INTL for Egypt weekend', () => {
  const matches = smartSearchFormulas('أيام عمل جمعة وسبت أجازات', BASE_FORMULAS);
  assert.ok(matches.length >= 1);
  assert.equal(matches[0].formula.name, 'NETWORKDAYS.INTL');
});

test('all alternate syntax entries reference real formulas and include complete Egyptian Arabic details', () => {
  const idSet = new Set(BASE_FORMULAS.map((f) => f.id));
  for (const [id, variants] of Object.entries(FORMULA_ALTERNATE_SYNTAXES)) {
    assert.ok(idSet.has(id), `Unknown formula id in FORMULA_ALTERNATE_SYNTAXES: ${id}`);
    assert.ok(variants.length >= 2, `${id} should define at least 2 syntax variants`);
    for (const v of variants) {
      assert.ok(v.label.trim().length > 3, `Missing label on ${id}`);
      assert.ok(v.syntax.includes('(') && v.syntax.includes(')'), `Invalid syntax on ${id}: ${v.syntax}`);
      assert.ok(v.description.trim().length > 10, `Missing description on ${id}`);
      assert.ok(!v.description.includes('**'), `Literal markdown ** in description on ${id}`);
    }
  }
  const indexFormula = BASE_FORMULAS.find((f) => f.id === 'INDEX');
  assert.ok(indexFormula?.alternateSyntaxes && indexFormula.alternateSyntaxes.length >= 2);
  const lookupFormula = BASE_FORMULAS.find((f) => f.id === 'LOOKUP');
  assert.ok(lookupFormula?.alternateSyntaxes && lookupFormula.alternateSyntaxes.length >= 2);
  const aggFormula = BASE_FORMULAS.find((f) => f.id === 'AGGREGATE');
  assert.ok(aggFormula?.alternateSyntaxes && aggFormula.alternateSyntaxes.length >= 2);
});

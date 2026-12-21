import test from 'node:test';
import assert from 'node:assert/strict';
import { evaluateFormula, suggestFormulaFix } from './formulaEngine';
import type { CellPrimitive } from '../types/academy';

const salesGrid: CellPrimitive[][] = [
  ['الموظف', 'الفرع', 'القسم', 'المبيعات', 'التاريخ'],
  ['أحمد علي', 'القاهرة', 'إلكترونيات', 15000, '2026-01-10'],
  ['سارة محمود', 'الجيزة', 'موبايلات', 22000, '2026-01-15'],
  ['أحمد علي', 'القاهرة', 'موبايلات', 18000, '2026-02-05'],
  ['منى حسن', 'إسكندرية', 'إلكترونيات', 9500, '2026-02-18'],
  ['كريم سامي', 'القاهرة', 'أجهزة منزلية', 31000, '2026-03-01'],
  ['سارة محمود', 'الجيزة', 'إلكترونيات', 14000, '2026-03-12'],
];

const dbCriteria: CellPrimitive[][] = [
  ['الفرع', 'المبيعات'],
  ['القاهرة', '>16000'],
];

test('conditional aggregation: SUMIF, SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS', () => {
  assert.equal(evaluateFormula('=SUMIF(A2:A7,"أحمد علي",D2:D7)', salesGrid).displayValue, '33000');
  assert.equal(evaluateFormula('=SUMIFS(D2:D7,B2:B7,"القاهرة",C2:C7,"موبايلات")', salesGrid).displayValue, '18000');
  assert.equal(evaluateFormula('=COUNTIFS(B2:B7,"القاهرة",D2:D7,">15000")', salesGrid).displayValue, '2');
  assert.equal(evaluateFormula('=AVERAGEIFS(D2:D7,B2:B7,"الجيزة")', salesGrid).displayValue, '18000');
  assert.equal(evaluateFormula('=MAXIFS(D2:D7,B2:B7,"القاهرة")', salesGrid).displayValue, '31000');
  assert.equal(evaluateFormula('=MINIFS(D2:D7,B2:B7,"القاهرة")', salesGrid).displayValue, '15000');
});

test('lookup & reference: VLOOKUP, INDEX+MATCH, XMATCH, OFFSET, INDIRECT', () => {
  assert.equal(evaluateFormula('=VLOOKUP("كريم سامي",A2:D7,4,FALSE)', salesGrid).displayValue, '31000');
  assert.equal(evaluateFormula('=INDEX(D2:D7,MATCH("منى حسن",A2:A7,0))', salesGrid).displayValue, '9500');
  assert.equal(evaluateFormula('=XMATCH("سارة محمود",A2:A7,0,-1)', salesGrid).displayValue, '6');
  assert.equal(evaluateFormula('=OFFSET(A1,2,3)', salesGrid).displayValue, '22000');
  assert.equal(evaluateFormula('=INDIRECT("D5")', salesGrid).displayValue, '9500');
});

test('dynamic arrays: FILTER, SORT, UNIQUE, SEQUENCE, CHOOSEROWS, CHOOSECOLS', () => {
  const f = evaluateFormula('=FILTER(A2:D7,B2:B7="الجيزة")', salesGrid);
  assert.equal(f.isArray, true);
  assert.equal(f.arrayRows?.length, 2);

  const u = evaluateFormula('=UNIQUE(B2:B7)', salesGrid);
  assert.equal(u.arrayRows?.length, 3);

  const seq = evaluateFormula('=SEQUENCE(3,1,10,5)', salesGrid);
  assert.deepEqual(seq.arrayRows, [[10], [15], [20]]);

  const cr = evaluateFormula('=CHOOSEROWS(A2:D7,1,-1)', salesGrid);
  assert.equal(cr.arrayRows?.length, 2);

  const cc = evaluateFormula('=CHOOSECOLS(A2:D7,1,4)', salesGrid);
  assert.equal(cc.arrayRows?.[0]?.length, 2);
});

test('logic & error guards: IF, IFS, AND, OR, XOR, NOT, IFERROR, IFNA', () => {
  assert.equal(evaluateFormula('=IF(D2>10000,"ممتاز","ضعيف")', salesGrid).displayValue, 'ممتاز');
  assert.equal(evaluateFormula('=IFS(D5>20000,"عالي",D5>8000,"متوسط",TRUE,"قليل")', salesGrid).displayValue, 'متوسط');
  assert.equal(evaluateFormula('=AND(D2>10000,B2="القاهرة")', salesGrid).displayValue, 'TRUE');
  assert.equal(evaluateFormula('=OR(B2="أسوان",D2>14000)', salesGrid).displayValue, 'TRUE');
  assert.equal(evaluateFormula('=XOR(TRUE,FALSE)', salesGrid).displayValue, 'TRUE');
  assert.equal(evaluateFormula('=NOT(FALSE)', salesGrid).displayValue, 'TRUE');
  assert.equal(evaluateFormula('=IFERROR(10/0,"مينفعش")', salesGrid).displayValue, 'مينفعش');
  assert.equal(evaluateFormula('=IFNA(VLOOKUP("مش موجود",A2:D7,4,FALSE),"غير موجود")', salesGrid).displayValue, 'غير موجود');
});

test('text functions: LEFT, RIGHT, MID, LEN, SEARCH, REPLACE, SUBSTITUTE, CONCAT', () => {
  assert.equal(evaluateFormula('=LEFT("EGY-2026-01",3)', salesGrid).displayValue, 'EGY');
  assert.equal(evaluateFormula('=RIGHT("EGY-2026-01",2)', salesGrid).displayValue, '01');
  assert.equal(evaluateFormula('=MID("EGY-2026-01",5,4)', salesGrid).displayValue, '2026');
  assert.equal(evaluateFormula('=LEN("إكسل")', salesGrid).displayValue, '4');
  assert.equal(evaluateFormula('=SEARCH("2026","egy-2026-01")', salesGrid).displayValue, '5');
  assert.equal(evaluateFormula('=REPLACE("01012345678",4,5,"*****")', salesGrid).displayValue, '010*****678');
  assert.equal(evaluateFormula('=SUBSTITUTE("أحمد-علي-أحمد","أحمد","محمد",2)', salesGrid).displayValue, 'أحمد-علي-محمد');
  assert.equal(evaluateFormula('=CONCAT("القاهرة"," - ","مصر")', salesGrid).displayValue, 'القاهرة - مصر');
});

test('rounding, info & database functions', () => {
  assert.equal(evaluateFormula('=ROUND(12.3456,2)', salesGrid).displayValue, '12.35');
  assert.equal(evaluateFormula('=ROUNDUP(12.31,1)', salesGrid).displayValue, '12.4');
  assert.equal(evaluateFormula('=ROUNDDOWN(12.39,1)', salesGrid).displayValue, '12.3');
  assert.equal(evaluateFormula('=LARGE(D2:D7,2)', salesGrid).displayValue, '22000');
  assert.equal(evaluateFormula('=SMALL(D2:D7,1)', salesGrid).displayValue, '9500');
  assert.equal(evaluateFormula('=ISNUMBER(D2)', salesGrid).displayValue, 'TRUE');
  assert.equal(evaluateFormula('=ISTEXT(A2)', salesGrid).displayValue, 'TRUE');
  assert.equal(evaluateFormula('=ISBLANK(Z9)', salesGrid).displayValue, 'TRUE');
  assert.equal(evaluateFormula('=ISERROR(1/0)', salesGrid).displayValue, 'TRUE');
  assert.equal(evaluateFormula('=ISERR(NA())', salesGrid).displayValue, 'FALSE');

  // Database functions combining grid
  const combined: CellPrimitive[][] = salesGrid.map((r, i) => [
    ...r,
    null,
    dbCriteria[i]?.[0] ?? null,
    dbCriteria[i]?.[1] ?? null,
  ]);
  assert.equal(evaluateFormula('=DSUM(A1:E7,"المبيعات",G1:H2)', combined).displayValue, '49000');
  assert.equal(evaluateFormula('=DCOUNT(A1:E7,"المبيعات",G1:H2)', combined).displayValue, '2');
  assert.equal(evaluateFormula('=DMAX(A1:E7,"المبيعات",G1:H2)', combined).displayValue, '31000');
  assert.equal(evaluateFormula('=DMIN(A1:E7,"المبيعات",G1:H2)', combined).displayValue, '18000');
});

test('date & time functions', () => {
  assert.equal(evaluateFormula('=DATE(2026,5,14)', salesGrid).displayValue, '2026-05-14');
  assert.equal(evaluateFormula('=YEAR("2026-05-14")', salesGrid).displayValue, '2026');
  assert.equal(evaluateFormula('=MONTH("2026-05-14")', salesGrid).displayValue, '5');
  assert.equal(evaluateFormula('=DAY("2026-05-14")', salesGrid).displayValue, '14');
  assert.equal(evaluateFormula('=EOMONTH("2026-02-10",0)', salesGrid).displayValue, '2026-02-28');
  assert.equal(evaluateFormula('=EDATE("2026-01-15",3)', salesGrid).displayValue, '2026-04-15');
  assert.equal(evaluateFormula('=DAYS("2026-03-10","2026-03-01")', salesGrid).displayValue, '9');
  assert.equal(evaluateFormula('=DATEDIF("2020-01-01","2026-01-01","Y")', salesGrid).displayValue, '6');
  assert.equal(evaluateFormula('=NETWORKDAYS.INTL("2026-03-01","2026-03-07",7)', salesGrid).displayValue, '5');
  assert.equal(evaluateFormula('=ISOWEEKNUM("2026-01-05")', salesGrid).displayValue, '2');
});

test('error diagnostics & offline fix suggestions', () => {
  const err = evaluateFormula('=10/0', salesGrid);
  assert.equal(err.displayValue, '#DIV/0!');
  assert.ok(err.errorAdvice && err.errorAdvice.includes('صفر'));

  const fix = suggestFormulaFix('VLOKUP("أحمد"، A2:D7، 4، FALSE');
  assert.equal(fix.fixed, '=VLOOKUP("أحمد", A2:D7, 4, FALSE)');
  assert.ok(fix.notes.length >= 3);
});

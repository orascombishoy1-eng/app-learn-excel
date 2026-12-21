import test from 'node:test';
import assert from 'node:assert/strict';
import {
  convertFormulaToSemicolon,
  hasArabicText,
  hasOutsideQuoteComma,
  splitStringTokenParts,
} from './formulaBidi';

test('hasArabicText detects Arabic strings accurately', () => {
  assert.equal(hasArabicText('حقق الهدف'), true);
  assert.equal(hasArabicText('SUMIFS(A1:A5)'), false);
});

test('splitStringTokenParts isolates Arabic content inside quotes', () => {
  assert.deepEqual(splitStringTokenParts('"حقق الهدف"'), {
    prefix: '"',
    content: 'حقق الهدف',
    suffix: '"',
    isArabic: true,
  });
  assert.deepEqual(splitStringTokenParts('"Target Met"'), {
    prefix: '"',
    content: 'Target Met',
    suffix: '"',
    isArabic: false,
  });
});

test('convertFormulaToSemicolon converts only separators outside quotes', () => {
  assert.equal(
    convertFormulaToSemicolon('=IF(C2>=12325,"حقق الهدف","محتاج تحسين")'),
    '=IF(C2>=12325;"حقق الهدف";"محتاج تحسين")'
  );
  assert.equal(
    convertFormulaToSemicolon('=IF(A2="القاهرة, مصر","صح","غلط")'),
    '=IF(A2="القاهرة, مصر";"صح";"غلط")'
  );
  assert.equal(
    convertFormulaToSemicolon('=IF(A2="قال ""نعم, أكيد""",1,2)'),
    '=IF(A2="قال ""نعم, أكيد""";1;2)'
  );
  assert.equal(hasOutsideQuoteComma('=SUM(A1:A5)'), false);
  assert.equal(hasOutsideQuoteComma('=SUM(A1,B1)'), true);
  assert.equal(hasOutsideQuoteComma('=LEN("أ, ب")'), false);
});

test('parseOuterFormulaCall preserves exact ordered arguments with Arabic text and nesting', async () => {
  const { parseOuterFormulaCall } = await import('./formulaBidi');
  assert.deepEqual(parseOuterFormulaCall('=IF(d4>=181050,"حقق الهدف","محتاج تحسين")'), {
    fnName: 'IF',
    args: ['d4>=181050', '"حقق الهدف"', '"محتاج تحسين"'],
  });
  assert.deepEqual(
    parseOuterFormulaCall('=IFERROR(VLOOKUP("شاشة, كبيرة",A2:C5,3,FALSE),"غير موجود")'),
    {
      fnName: 'IFERROR',
      args: ['VLOOKUP("شاشة, كبيرة",A2:C5,3,FALSE)', '"غير موجود"'],
    }
  );
  assert.deepEqual(parseOuterFormulaCall('=IF(C2>=10;"صح";"غلط")'), {
    fnName: 'IF',
    args: ['C2>=10', '"صح"', '"غلط"'],
  });
  assert.equal(parseOuterFormulaCall('=A1+B1'), null);
});

test('parseOuterFormulaDetails and rebuildOuterFormulaCall round-trip cleanly', async () => {
  const { parseOuterFormulaDetails, rebuildOuterFormulaCall } = await import('./formulaBidi');
  const src = '=IF(d4>=181050,"حقق الهدف","محتاج تحسين")';
  const details = parseOuterFormulaDetails(src);
  assert.deepEqual(details, {
    hasEquals: true,
    fnName: 'IF',
    separator: ',',
    args: ['d4>=181050', '"حقق الهدف"', '"محتاج تحسين"'],
  });
  assert.equal(rebuildOuterFormulaCall(details!), src);

  const semi = '=IF(C2>=10;"صح";"غلط")';
  const semiDetails = parseOuterFormulaDetails(semi);
  assert.equal(semiDetails?.separator, ';');
  assert.equal(rebuildOuterFormulaCall(semiDetails!), semi);

  // Unbalanced quotes or parentheses return null so raw text stays safe
  assert.equal(parseOuterFormulaDetails('=IF(C2>=10,"صح"'), null);
  assert.equal(parseOuterFormulaDetails('=IF(C2>=10,"صح","غلط)'), null);
});

test('parseStringArg and formatStringArg distinguish quoted literals from expressions', async () => {
  const { parseStringArg, formatStringArg, shouldDefaultToArgEditor } = await import(
    './formulaBidi'
  );
  assert.deepEqual(parseStringArg('"حقق الهدف"'), {
    isString: true,
    value: 'حقق الهدف',
    isArabic: true,
  });
  assert.deepEqual(parseStringArg('"قال ""نعم"""'), {
    isString: true,
    value: 'قال "نعم"',
    isArabic: true,
  });
  assert.deepEqual(parseStringArg('"A"&"B"'), {
    isString: false,
    value: '"A"&"B"',
    isArabic: false,
  });
  assert.deepEqual(parseStringArg('d4>=181050'), {
    isString: false,
    value: 'd4>=181050',
    isArabic: false,
  });
  assert.equal(formatStringArg('ممتاز "جداً"'), '"ممتاز ""جداً"""');
  assert.equal(shouldDefaultToArgEditor('=IF(d4>=181050,"حقق الهدف","محتاج تحسين")'), true);
  assert.equal(shouldDefaultToArgEditor('=IF(d4>=181050,"Yes","No")'), false);
  assert.equal(shouldDefaultToArgEditor('=LEN("أحمد")'), false);
});

test('buildHighlightedFormulaHtml isolates Arabic literals and escapes HTML safely', async () => {
  const { buildHighlightedFormulaHtml, normalizeFormulaInputText } = await import(
    './formulaBidi'
  );
  const html = buildHighlightedFormulaHtml('=IF(C3>=14025,"حقق الهدف","محتاج تحسين")');
  const firstIdx = html.indexOf('<bdi dir="rtl" class="font-sans">حقق الهدف</bdi>');
  const secondIdx = html.indexOf('<bdi dir="rtl" class="font-sans">محتاج تحسين</bdi>');
  assert.ok(firstIdx > 0, 'first Arabic literal should be wrapped in <bdi dir="rtl">');
  assert.ok(secondIdx > firstIdx, 'second Arabic literal should follow the first in DOM order');
  assert.ok(html.includes('&gt;'), 'comparison operator should be HTML-escaped');
  assert.ok(!html.includes('>=14025'), 'raw > must not appear unescaped');

  // XSS characters inside strings or formulas must be escaped
  const xssHtml = buildHighlightedFormulaHtml('=IF(A1<5,"<script>","ok")');
  assert.ok(!xssHtml.includes('<script>'));
  assert.ok(xssHtml.includes('&lt;script&gt;'));

  // Normalization strips non-breaking spaces, newlines, tabs, and hidden BiDi marks
  assert.equal(
    normalizeFormulaInputText('=IF(C3>=14025,\u00A0\u200E"حقق الهدف"\u200F,\n"محتاج تحسين")'),
    '=IF(C3>=14025, "حقق الهدف","محتاج تحسين")'
  );
});


import { useState, useMemo } from 'react';
import {
  CheckCircle2,
  XCircle,
  Download,
  FlaskConical,
  Search,
  Trophy,
  Wrench,
} from 'lucide-react';
import type { ExcelFormula, ProgressRecord } from '../types/academy';
import { DIFFICULTY_LABELS, STATUS_LABELS } from '../types/academy';
import {
  DAILY_CHALLENGES,
  ERROR_GUIDE_ITEMS,
  GLOSSARY_ITEMS,
  NESTED_BREAKDOWNS,
  QUIZ_QUESTIONS,
  SHORTCUTS_LIST,
  TEMPLATES_LIST,
} from '../data/academyContent';
import { evaluateFormula, suggestFormulaFix } from '../engine/formulaEngine';
import { smartSearchFormulas } from '../utils/smartSearch';
import { exportSheetToXlsx } from '../utils/excelExport';
import { FormulaCode, FormulaText } from './FormulaCode';
import { InlineFormulaInput } from './InlineFormulaInput';
import { SpreadsheetTable } from './SpreadsheetTable';

// ================= 1. COMPARE FORMULAS =================
export function CompareView({
  formulas,
  onOpenFormula,
}: {
  formulas: ExcelFormula[];
  onOpenFormula: (id: string) => void;
}) {
  const [leftId, setLeftId] = useState('VLOOKUP');
  const [rightId, setRightId] = useState('XMATCH');

  const left = formulas.find((f) => f.id === leftId) || formulas[0];
  const right = formulas.find((f) => f.id === rightId) || formulas[1];

  return (
    <div className="space-y-6">
      <div className="border-b border-slate-200 dark:border-slate-800 pb-4 space-y-1">
        <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">مقارنة المعادلات</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300">
          اختار أي معادلتين وشوف الفرق العملي بينهم، الإصدارات، مستوى الصعوبة، وأمتى تستخدم كل واحدة.
        </p>
      </div>

      <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
        <select
          value={leftId}
          onChange={(e) => setLeftId(e.target.value)}
          aria-label="اختار المعادلة الأولى"
          className="w-full min-w-0 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-4 py-2.5 text-sm font-mono font-semibold"
        >
          {formulas.map((f) => (
            <option key={f.id} value={f.id}>
              {f.name}
            </option>
          ))}
        </select>
        <select
          value={rightId}
          onChange={(e) => setRightId(e.target.value)}
          aria-label="اختار المعادلة التانية"
          className="w-full min-w-0 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-4 py-2.5 text-sm font-mono font-semibold"
        >
          {formulas.map((f) => (
            <option key={f.id} value={f.id}>
              {f.name}
            </option>
          ))}
        </select>
      </div>

      <div className="overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19]">
        <table className="w-full text-right text-sm">
          <thead className="bg-slate-50 dark:bg-[#172320]">
            <tr>
              <th className="px-4 py-3 w-36 text-xs text-slate-500">وجه المقارنة</th>
              <th className="px-4 py-3 font-mono text-emerald-700 dark:text-emerald-400 text-base">
                <button type="button" onClick={() => onOpenFormula(left.id)} className="hover:underline cursor-pointer" dir="ltr">
                  {left.name}
                </button>
              </th>
              <th className="px-4 py-3 font-mono text-sky-700 dark:text-sky-400 text-base">
                <button type="button" onClick={() => onOpenFormula(right.id)} className="hover:underline cursor-pointer" dir="ltr">
                  {right.name}
                </button>
              </th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
            <tr>
              <td className="px-4 py-3 text-xs font-semibold text-slate-500">الوظيفة المختصرة</td>
              <td className="px-4 py-3">{left.shortDesc}</td>
              <td className="px-4 py-3">{right.shortDesc}</td>
            </tr>
            <tr>
              <td className="px-4 py-3 text-xs font-semibold text-slate-500">الصيغة الأساسية</td>
              <td className="px-4 py-3">
                <code dir="ltr" className="block text-left font-mono text-xs text-emerald-700 dark:text-emerald-300 break-words">
                  {left.syntax}
                </code>
              </td>
              <td className="px-4 py-3">
                <code dir="ltr" className="block text-left font-mono text-xs text-sky-700 dark:text-sky-300 break-words">
                  {right.syntax}
                </code>
              </td>
            </tr>
            <tr>
              <td className="px-4 py-3 text-xs font-semibold text-slate-500">مستوى الصعوبة</td>
              <td className="px-4 py-3">{DIFFICULTY_LABELS[left.difficulty]}</td>
              <td className="px-4 py-3">{DIFFICULTY_LABELS[right.difficulty]}</td>
            </tr>
            <tr>
              <td className="px-4 py-3 text-xs font-semibold text-slate-500">الإصدارات المدعومة</td>
              <td className="px-4 py-3 text-xs">{left.versions}</td>
              <td className="px-4 py-3 text-xs">{right.versions}</td>
            </tr>
            <tr>
              <td className="px-4 py-3 text-xs font-semibold text-slate-500">عدد المعاملات</td>
              <td className="px-4 py-3 tabular-nums">{left.parameters.length}</td>
              <td className="px-4 py-3 tabular-nums">{right.parameters.length}</td>
            </tr>
            <tr>
              <td className="px-4 py-3 text-xs font-semibold text-slate-500">أهم نصيحة</td>
              <td className="px-4 py-3 text-xs">{left.tips[0] || '—'}</td>
              <td className="px-4 py-3 text-xs">{right.tips[0] || '—'}</td>
            </tr>
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ================= 2. FORMULA GENERATOR (100% OFFLINE) =================
export function GeneratorView({
  formulas,
  onTryInLab,
}: {
  formulas: ExcelFormula[];
  onTryInLab: (formula: string) => void;
}) {
  const [goal, setGoal] = useState('');
  const [submittedGoal, setSubmittedGoal] = useState('');

  const activeQuery = submittedGoal || goal;
  const localMatches = useMemo(
    () => (activeQuery.trim() ? smartSearchFormulas(activeQuery, formulas).slice(0, 6) : []),
    [activeQuery, formulas]
  );

  const handleGenerate = (e: React.FormEvent) => {
    e.preventDefault();
    setSubmittedGoal(goal.trim());
  };

  return (
    <div className="space-y-6">
      <div className="border-b border-slate-200 dark:border-slate-800 pb-4 space-y-1">
        <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">مولّد ومقترح المعادلات</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300">
          اوصف اللي عايز تعمله بالعامية المصرية وهنرشحلك أنسب المعادلات والأمثلة الجاهزة فوراً من غير أي إنترنت.
        </p>
      </div>

      <form onSubmit={handleGenerate} className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-6 space-y-4">
        <label className="block space-y-1.5 text-sm">
          <span className="font-semibold text-slate-800 dark:text-slate-200">عايز المعادلة تعمل إيه بالظبط؟</span>
          <textarea
            rows={3}
            required
            value={goal}
            onChange={(e) => {
              setGoal(e.target.value);
              if (submittedGoal) setSubmittedGoal('');
            }}
            placeholder="مثال: عايز أجمع المبيعات اللي في فرع القاهرة بشرط تكون أكبر من 15000 جنيه"
            className="w-full rounded-lg border border-slate-300 dark:border-slate-700 bg-transparent px-3.5 py-2.5 text-sm focus:outline-none focus:border-emerald-600"
          />
        </label>
        <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 dark:text-slate-400">
          <span>أمثلة سريعة:</span>
          {[
            'أجمع المبيعات حسب اسم الموظف',
            'أيام عمل جمعة وسبت أجازات',
            'أجيب سعر المنتج بالكود بدون أخطاء',
            'فلتر الجدول بشرطين مع بعض',
          ].map((ex) => (
            <button
              key={ex}
              type="button"
              onClick={() => {
                setGoal(ex);
                setSubmittedGoal(ex);
              }}
              className="underline decoration-slate-300 dark:decoration-slate-600 hover:text-emerald-700 dark:hover:text-emerald-400 cursor-pointer"
            >
              {ex}
            </button>
          ))}
        </div>
        <button
          type="submit"
          className="inline-flex items-center gap-2 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] px-5 py-2.5 text-sm font-semibold text-white cursor-pointer"
        >
          <Search className="w-4 h-4" />
          <span>اعرض أنسب معادلة فوراً</span>
        </button>
      </form>

      {activeQuery.trim() && localMatches.length === 0 && (
        <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 text-sm text-slate-600 dark:text-slate-300">
          ملقيناش معادلة مباشرة للوصف ده. جرّب كلمات أوضح زي: «جمع»، «عد»، «متوسط»، «بحث»، «تاريخ»، «أيام عمل»، أو «فلتر».
        </div>
      )}

      {localMatches.length > 0 && (
        <div className="space-y-4">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">
            أنسب المعادلات لطلبك ({localMatches.length}):
          </h2>
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            {localMatches.map((m, idx) => {
              const sampleFormula = m.formula.flagshipExamples[0]?.formula || `=${m.formula.name}()`;
              return (
                <div
                  key={m.formula.id}
                  className={`rounded-xl border bg-white dark:bg-[#121C19] p-5 space-y-3 ${
                    idx === 0
                      ? 'border-emerald-500/80 dark:border-emerald-700'
                      : 'border-slate-200 dark:border-slate-800'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <span dir="ltr" className="font-mono font-bold text-lg text-emerald-700 dark:text-emerald-400">
                      {m.formula.name}
                    </span>
                    <span className="text-xs text-slate-500 dark:text-slate-400">
                      {idx === 0 ? 'أنسب اختيار' : 'بديل مقترح'} · {DIFFICULTY_LABELS[m.formula.difficulty]}
                    </span>
                  </div>
                  <p className="text-xs text-slate-600 dark:text-slate-300 leading-relaxed">{m.reason}</p>
                  <FormulaCode formula={sampleFormula} compact />
                  <div className="flex items-center justify-between text-xs pt-1">
                    <span className="text-slate-500 dark:text-slate-400">{m.formula.versions}</span>
                    <button
                      type="button"
                      onClick={() => onTryInLab(sampleFormula)}
                      className="inline-flex items-center gap-1 font-semibold text-emerald-700 dark:text-emerald-400 hover:underline cursor-pointer"
                    >
                      <FlaskConical className="w-3.5 h-3.5" />
                      <span>جرّبها في المعمل</span>
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
}

// ================= 3. FORMULA DEBUGGER (100% OFFLINE) =================
export function DebuggerView({
  onTryInLab,
}: {
  formulas?: ExcelFormula[];
  onTryInLab: (formula: string) => void;
}) {
  const [formula, setFormula] = useState('=VLOKUP("أحمد"، A2:D9، 4، FALSE');
  const [localFix, setLocalFix] = useState<{ fixed: string; notes: string[] } | null>(null);

  const handleQuickCheck = () => {
    setLocalFix(suggestFormulaFix(formula));
  };

  return (
    <div className="space-y-6">
      <div className="border-b border-slate-200 dark:border-slate-800 pb-4 space-y-1">
        <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">مصحّح المعادلات</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300">
          الزق أي معادلة بايظة أو بتطلع خطأ، والمحرك المحلي هيكشفلك الغلطة ويصلحهالك فوراً من غير إنترنت.
        </p>
      </div>

      <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-6 space-y-4">
        <div className="block space-y-1.5 text-sm">
          <label htmlFor="debugger-formula-input" className="font-semibold block">
            المعادلة اللي فيها مشكلة
          </label>
          <div className="flex items-center rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-[#0D1613] px-3.5 py-2.5 focus-within:border-emerald-600 focus-within:ring-2 focus-within:ring-emerald-600/20">
            <InlineFormulaInput
              id="debugger-formula-input"
              value={formula}
              onChange={setFormula}
              onSubmit={handleQuickCheck}
              ariaLabel="المعادلة اللي فيها مشكلة"
              className="text-sm"
            />
          </div>
        </div>
        <div className="flex flex-wrap gap-2.5">
          <button
            type="button"
            onClick={handleQuickCheck}
            className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] px-4 py-2.5 text-xs font-semibold text-white cursor-pointer"
          >
            <Wrench className="w-4 h-4" />
            <span>فحص وتصحيح فوري</span>
          </button>
          <button
            type="button"
            onClick={() => onTryInLab(formula)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 dark:border-slate-700 px-4 py-2.5 text-xs font-semibold hover:border-emerald-600 cursor-pointer"
          >
            <FlaskConical className="w-4 h-4 text-emerald-700 dark:text-emerald-400" />
            <span>جرّبها في المعمل</span>
          </button>
        </div>
      </div>

      {localFix && (
        <div className="rounded-xl border border-emerald-200 dark:border-emerald-800 bg-white dark:bg-[#121C19] p-5 space-y-3">
          <div className="flex items-center justify-between">
            <h2 className="text-base font-bold text-slate-900 dark:text-white">النسخة المصلّحة:</h2>
            <button type="button" onClick={() => onTryInLab(localFix.fixed)} className="text-xs font-semibold text-emerald-700 dark:text-emerald-400 hover:underline cursor-pointer">
              جرّبها في المعمل
            </button>
          </div>
          <FormulaCode formula={localFix.fixed} />
          <ul className="text-xs text-slate-600 dark:text-slate-300 list-disc list-inside space-y-1">
            {localFix.notes.length > 0 ? localFix.notes.map((n, i) => <li key={i}>{n}</li>) : <li>الصيغة شكلها سليم — تأكد من أسماء الخلايا والنطاقات.</li>}
          </ul>
        </div>
      )}
    </div>
  );
}

// ================= 4. GLOSSARY =================
export function GlossaryView() {
  const [q, setQ] = useState('');
  const list = GLOSSARY_ITEMS.filter((g) =>
    `${g.termEn} ${g.termAr} ${g.explanation}`.toLowerCase().includes(q.toLowerCase())
  );
  return (
    <div className="space-y-6">
      <div className="border-b border-slate-200 dark:border-slate-800 pb-4 space-y-1">
        <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">قاموس مصطلحات Excel</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300">كل المصطلحات الإنجليزية المشهورة مترجمة ومشروحة بالعامية المصرية.</p>
      </div>
      <div className="flex items-center gap-2 max-w-md rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#121C19] px-3 py-2">
        <Search className="w-4 h-4 text-slate-400" />
        <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="ابحث عن مصطلح..." className="w-full bg-transparent text-sm focus:outline-none" />
      </div>
      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        {list.map((g) => (
          <div key={g.id} className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <h2 className="font-bold text-slate-900 dark:text-white text-sm">{g.termAr}</h2>
              <span className="formula-ltr text-xs font-semibold text-emerald-700 dark:text-emerald-400">{g.termEn}</span>
            </div>
            <p className="text-xs text-slate-600 dark:text-slate-300 leading-relaxed">{g.explanation}</p>
            <div className="text-xs bg-slate-50 dark:bg-[#0D1613] rounded px-3 py-1.5 text-slate-700 dark:text-slate-300 overflow-x-auto">
              <FormulaText formula={g.example} colored={false} />
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// ================= 5. ERRORS LIBRARY =================
export function ErrorsView() {
  return (
    <div className="space-y-6">
      <div className="border-b border-slate-200 dark:border-slate-800 pb-4 space-y-1">
        <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">مكتبة الأخطاء وحلولها</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300">كل أخطاء Excel اللي ممكن تقابلك، معناها، أسبابها، وإزاي تخلص منها نهائياً.</p>
      </div>
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        {ERROR_GUIDE_ITEMS.map((err) => (
          <div key={err.code} className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-3">
            <div className="flex items-center justify-between gap-2">
              <h2 className="font-bold text-slate-900 dark:text-white">{err.title}</h2>
              <code className="formula-ltr font-bold text-red-600 dark:text-red-400 bg-red-50 dark:bg-red-950/40 px-2.5 py-0.5 rounded text-sm">
                {err.code}
              </code>
            </div>
            <p className="text-sm text-slate-700 dark:text-slate-300">{err.meaning}</p>
            <div className="space-y-1 text-xs">
              <p className="font-semibold text-slate-800 dark:text-slate-200">أشهر الأسباب:</p>
              <ul className="list-disc list-inside text-slate-600 dark:text-slate-400 space-y-0.5">
                {err.commonCauses.map((c, i) => <li key={i}>{c}</li>)}
              </ul>
            </div>
            <div className="space-y-1 text-xs">
              <p className="font-semibold text-emerald-700 dark:text-emerald-400">الحلول:</p>
              <ul className="list-disc list-inside text-slate-700 dark:text-slate-300 space-y-0.5">
                {err.fixes.map((fx, i) => <li key={i}>{fx}</li>)}
              </ul>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// ================= 6. SHORTCUTS =================
export function ShortcutsView() {
  const [cat, setCat] = useState('الكل');
  const cats = ['الكل', ...Array.from(new Set(SHORTCUTS_LIST.map((s) => s.category)))];
  const filtered = cat === 'الكل' ? SHORTCUTS_LIST : SHORTCUTS_LIST.filter((s) => s.category === cat);
  return (
    <div className="space-y-6">
      <div className="border-b border-slate-200 dark:border-slate-800 pb-4 space-y-1">
        <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">مكتبة اختصارات Excel</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300">الاختصارات اللي هتخلّيك تخلص شغلك في نص الوقت!</p>
      </div>
      <div className="flex flex-wrap gap-1.5">
        {cats.map((c) => (
          <button
            key={c}
            type="button"
            onClick={() => setCat(c)}
            className={`px-3.5 py-1.5 rounded-lg text-xs font-semibold cursor-pointer ${
              cat === c ? 'bg-[#0F7652] text-white' : 'bg-slate-100 dark:bg-[#172320] text-slate-600 dark:text-slate-300'
            }`}
          >
            {c}
          </button>
        ))}
      </div>
      <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] divide-y divide-slate-100 dark:divide-slate-800">
        {filtered.map((s) => (
          <div key={s.keys} className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 px-5 py-3.5">
            <div>
              <p className="text-sm font-semibold text-slate-900 dark:text-white">{s.action}</p>
              {s.tip && <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">{s.tip}</p>}
            </div>
            <kbd className="formula-ltr rounded-md border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-[#0D1613] px-3 py-1 text-xs font-semibold text-slate-800 dark:text-slate-200 whitespace-nowrap shrink-0 w-fit">
              {s.keys}
            </kbd>
          </div>
        ))}
      </div>
    </div>
  );
}

// ================= 7. TEMPLATES =================
export function TemplatesView() {
  return (
    <div className="space-y-6">
      <div className="border-b border-slate-200 dark:border-slate-800 pb-4 space-y-1">
        <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">مكتبة القوالب الجاهزة</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300">حمّل شيتات Excel جاهزة للشغل والتدريب بصيغة .xlsx فوراً.</p>
      </div>
      <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
        {TEMPLATES_LIST.map((tpl) => (
          <div key={tpl.id} className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-4 flex flex-col justify-between">
            <div className="space-y-2.5">
              <p className="text-xs text-slate-500 dark:text-slate-400">{tpl.domain} · {tpl.formulasUsed.join(' / ')}</p>
              <h2 className="text-base font-bold text-slate-900 dark:text-white">{tpl.title}</h2>
              <p className="text-xs text-slate-600 dark:text-slate-300">{tpl.description}</p>
              <SpreadsheetTable rows={tpl.rows.slice(0, 4)} compact />
            </div>
            <button
              type="button"
              onClick={() => exportSheetToXlsx(tpl.rows, `${tpl.id}.xlsx`, tpl.domain)}
              className="inline-flex items-center justify-center gap-2 rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] px-4 py-2.5 text-xs font-semibold text-white cursor-pointer"
            >
              <Download className="w-4 h-4" />
              <span>تحميل القالب بصيغة Excel</span>
            </button>
          </div>
        ))}
      </div>
    </div>
  );
}

// ================= 8. QUIZZES =================
export function QuizView({
  onAnswerResult,
}: {
  onAnswerResult: (isCorrect: boolean) => void;
}) {
  const [idx, setIdx] = useState(0);
  const [selected, setSelected] = useState<number | null>(null);
  const [score, setScore] = useState(0);
  const [finished, setFinished] = useState(false);

  const q = QUIZ_QUESTIONS[idx];

  const handleChoose = (optIdx: number) => {
    if (selected !== null) return;
    setSelected(optIdx);
    const ok = optIdx === q.correctIndex;
    if (ok) setScore((s) => s + 1);
    onAnswerResult(ok);
  };

  const handleNext = () => {
    if (idx + 1 >= QUIZ_QUESTIONS.length) setFinished(true);
    else {
      setIdx((i) => i + 1);
      setSelected(null);
    }
  };

  return (
    <div className="space-y-6 max-w-2xl">
      <div className="border-b border-slate-200 dark:border-slate-800 pb-4 space-y-1">
        <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">التدريبات والاختبارات</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300">اختبر فهمك للمعادلات العملية وشوف إجاباتك بتتحسب في سجل تقدمك.</p>
      </div>

      {finished ? (
        <div className="rounded-xl border border-emerald-300 dark:border-emerald-800 bg-white dark:bg-[#121C19] p-8 text-center space-y-4">
          <Trophy className="w-10 h-10 text-amber-500 mx-auto" />
          <h2 className="text-2xl font-bold text-slate-900 dark:text-white">
            جبت {score} من {QUIZ_QUESTIONS.length}
          </h2>
          <p className="text-sm text-slate-600 dark:text-slate-300">
            {score >= 6 ? 'عاش يا بطل! مستواك ممتاز في Excel.' : 'بداية حلوة! راجع المعادلات المطلوبة والصعبة وجرب تاني.'}
          </p>
          <button
            type="button"
            onClick={() => {
              setIdx(0);
              setSelected(null);
              setScore(0);
              setFinished(false);
            }}
            className="rounded-lg bg-[#0F7652] px-5 py-2.5 text-sm font-semibold text-white cursor-pointer"
          >
            إعادة الاختبار
          </button>
        </div>
      ) : (
        <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-6 space-y-5">
          <p className="text-xs text-slate-500 dark:text-slate-400">
            سؤال {idx + 1} من {QUIZ_QUESTIONS.length} · المستوى: {DIFFICULTY_LABELS[q.level]}
          </p>
          <h2 className="text-lg font-bold text-slate-900 dark:text-white leading-relaxed">{q.question}</h2>
          <div className="space-y-2.5">
            {q.options.map((opt, optIdx) => {
              const isRight = optIdx === q.correctIndex;
              const isChosen = selected === optIdx;
              let cls = 'border-slate-200 dark:border-slate-700 hover:border-emerald-600';
              if (selected !== null) {
                if (isRight) cls = 'border-emerald-600 bg-emerald-50 dark:bg-emerald-950/40 text-emerald-900 dark:text-emerald-200';
                else if (isChosen) cls = 'border-red-500 bg-red-50 dark:bg-red-950/40 text-red-900 dark:text-red-200';
              }
              return (
                <button
                  key={opt}
                  type="button"
                  onClick={() => handleChoose(optIdx)}
                  className={`w-full text-right rounded-lg border px-4 py-3 text-sm font-medium transition-colors flex items-center justify-between gap-2 cursor-pointer ${cls}`}
                >
                  <span>{opt}</span>
                  {selected !== null && isRight && <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />}
                  {selected !== null && isChosen && !isRight && <XCircle className="w-4 h-4 text-red-600 shrink-0" />}
                </button>
              );
            })}
          </div>
          {selected !== null && (
            <div className="space-y-3 pt-2 border-t border-slate-100 dark:border-slate-800">
              <p className="text-sm text-slate-700 dark:text-slate-300 leading-relaxed">{q.explanation}</p>
              <button
                type="button"
                onClick={handleNext}
                className="rounded-lg bg-[#0F7652] px-5 py-2 text-xs font-semibold text-white cursor-pointer"
              >
                {idx + 1 >= QUIZ_QUESTIONS.length ? 'عرض النتيجة النهائية' : 'السؤال اللي بعده'}
              </button>
            </div>
          )}
        </div>
      )}
    </div>
  );
}

// ================= 9. DAILY CHALLENGES =================
export function ChallengesView({
  completedIds,
  onCompleteChallenge,
}: {
  formulas?: ExcelFormula[];
  completedIds: string[];
  onCompleteChallenge: (id: string) => void;
}) {
  const [answers, setAnswers] = useState<Record<string, string>>({});
  const [feedback, setFeedback] = useState<Record<string, { ok: boolean; msg: string }>>({});

  const checkChallenge = (chId: string) => {
    const ch = DAILY_CHALLENGES.find((c) => c.id === chId);
    if (!ch) return;
    const raw = answers[chId] || '';
    const res = evaluateFormula(raw, ch.table);
    if (res.displayValue === ch.expectedValue) {
      setFeedback((prev) => ({
        ...prev,
        [chId]: { ok: true, msg: `الله ينور عليك! معادلتك طلعت النتيجة المظبوطة (${res.displayValue}).` },
      }));
      onCompleteChallenge(chId);
    } else {
      setFeedback((prev) => ({
        ...prev,
        [chId]: {
          ok: false,
          msg: `نتيجة معادلتك طلعت "${res.displayValue || 'فاضي'}" والمطلوب "${ch.expectedValue}". ${res.errorAdvice || ch.hint}`,
        },
      }));
    }
  };

  return (
    <div className="space-y-6">
      <div className="border-b border-slate-200 dark:border-slate-800 pb-4 space-y-1">
        <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">التحديات اليومية</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300">اكتب المعادلة الصح والمحرك الفعلي هيختبر إجابتك على الجدول مباشرة!</p>
      </div>

      <div className="space-y-5">
        {DAILY_CHALLENGES.map((ch) => {
          const done = completedIds.includes(ch.id);
          const fb = feedback[ch.id];
          return (
            <div key={ch.id} className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-6 space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <p className="text-xs text-slate-500 dark:text-slate-400">
                    {DIFFICULTY_LABELS[ch.difficulty]} {done ? '· اتحل بنجاح' : ''}
                  </p>
                  <h2 className="text-lg font-bold text-slate-900 dark:text-white">{ch.title}</h2>
                </div>
                {done && <CheckCircle2 className="w-5 h-5 text-emerald-600" />}
              </div>
              <p className="text-sm text-slate-700 dark:text-slate-300">{ch.story}</p>
              <SpreadsheetTable rows={ch.table} compact />
              <p className="text-xs font-semibold text-emerald-700 dark:text-emerald-400">المطلوب: {ch.goal}</p>

              <div className="flex flex-col sm:flex-row gap-2">
                <div className="flex-1 min-w-0 flex items-center rounded-lg border border-slate-300 dark:border-slate-700 bg-slate-50 dark:bg-[#0D1613] px-3.5 py-2 focus-within:border-emerald-600 focus-within:ring-2 focus-within:ring-emerald-600/20">
                  <InlineFormulaInput
                    value={answers[ch.id] || ''}
                    onChange={(next) => setAnswers((p) => ({ ...p, [ch.id]: next }))}
                    onSubmit={() => checkChallenge(ch.id)}
                    placeholder="= اكتب معادلتك هنا..."
                    ariaLabel={`إجابة تحدي ${ch.title}`}
                    className="text-sm"
                  />
                </div>
                <button
                  type="button"
                  onClick={() => checkChallenge(ch.id)}
                  className="rounded-lg bg-[#0F7652] hover:bg-[#0B5D40] px-5 py-2 text-xs font-semibold text-white cursor-pointer shrink-0"
                >
                  اختبر الحل
                </button>
                <button
                  type="button"
                  onClick={() => setAnswers((p) => ({ ...p, [ch.id]: ch.expectedFormulaSample }))}
                  className="rounded-lg border border-slate-300 dark:border-slate-700 px-3 py-2 text-xs font-medium cursor-pointer shrink-0"
                >
                  اعرض الحل
                </button>
              </div>

              {fb && (
                <div
                  className={`rounded-lg p-3 text-xs font-medium ${
                    fb.ok
                      ? 'bg-emerald-50 dark:bg-emerald-950/40 text-emerald-800 dark:text-emerald-200 border border-emerald-200 dark:border-emerald-800'
                      : 'bg-amber-50 dark:bg-amber-950/40 text-amber-900 dark:text-amber-200 border border-amber-200 dark:border-amber-800'
                  }`}
                >
                  {fb.msg}
                </div>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}

// ================= 10. NESTED FORMULAS BREAKDOWN =================
export function NestedView({ onTryInLab }: { onTryInLab: (formula: string) => void }) {
  return (
    <div className="space-y-6">
      <div className="border-b border-slate-200 dark:border-slate-800 pb-4 space-y-1">
        <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">شرح المعادلات المركبة</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300">
          بنفككلك المعادلات اللي جواها أكتر من دالة طبقة طبقة عشان تفهمها وتكتب زيها بسهولة.
        </p>
      </div>
      <div className="space-y-5">
        {NESTED_BREAKDOWNS.map((nb) => (
          <div key={nb.id} className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-6 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <p className="text-xs text-slate-500 dark:text-slate-400">المستوى: {nb.level}</p>
                <h2 className="text-lg font-bold text-slate-900 dark:text-white">{nb.title}</h2>
              </div>
              <button
                type="button"
                onClick={() => onTryInLab(nb.formula)}
                className="inline-flex items-center gap-1.5 text-xs font-semibold text-emerald-700 dark:text-emerald-400 hover:underline cursor-pointer"
              >
                <FlaskConical className="w-3.5 h-3.5" />
                <span>جرّبها في المعمل</span>
              </button>
            </div>
            <FormulaCode formula={nb.formula} />
            <p className="text-sm text-slate-600 dark:text-slate-300">{nb.goal}</p>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
              {nb.layers.map((layer) => (
                <div key={layer.step} className="rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-[#0D1613] p-4 space-y-2">
                  <p className="text-xs font-bold text-emerald-700 dark:text-emerald-400">{layer.step}</p>
                  <code className="block text-xs font-semibold text-slate-900 dark:text-white overflow-x-auto">
                    <FormulaText formula={layer.snippet} colored={false} />
                  </code>
                  <p className="text-xs text-slate-600 dark:text-slate-300 leading-relaxed">{layer.explanation}</p>
                </div>
              ))}
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// ================= 11. PROGRESS & HISTORY =================
export function ProgressView({
  progress,
  quizStats,
  history,
  totalPriorityCount,
  onOpenFormula,
}: {
  progress: Record<string, ProgressRecord>;
  quizStats: { answered: number; correct: number; completedChallenges: string[]; streakDays: number };
  history: { id: string; query: string; type: 'search' | 'lab' | 'formula'; timestamp: string }[];
  totalPriorityCount: number;
  onOpenFormula: (id: string) => void;
}) {
  const entries = Object.values(progress);
  const mastered = entries.filter((p) => p.status === 'mastered').length;
  const understood = entries.filter((p) => p.status === 'understood').length;
  const practicing = entries.filter((p) => p.status === 'practicing').length;
  const needVideo = entries.filter((p) => p.status === 'need_video').length;
  const needLearn = entries.filter((p) => p.status === 'need_learn').length;

  return (
    <div className="space-y-6">
      <div className="border-b border-slate-200 dark:border-slate-800 pb-4 space-y-1">
        <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 dark:text-white">سجل التعلم والتقدم</h1>
        <p className="text-sm text-slate-600 dark:text-slate-300">تابع المعادلات اللي أتقنتها، نتائج اختباراتك، وآخر نشاط ليك.</p>
      </div>

      <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-4">
        {[
          { label: STATUS_LABELS.mastered, val: mastered, color: 'text-emerald-700 dark:text-emerald-400' },
          { label: STATUS_LABELS.understood, val: understood, color: 'text-sky-700 dark:text-sky-400' },
          { label: STATUS_LABELS.practicing, val: practicing, color: 'text-amber-700 dark:text-amber-400' },
          { label: STATUS_LABELS.need_video, val: needVideo, color: 'text-purple-700 dark:text-purple-400' },
          { label: STATUS_LABELS.need_learn, val: needLearn, color: 'text-slate-700 dark:text-slate-300' },
        ].map((s) => (
          <div key={s.label} className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-1">
            <p className="text-xs text-slate-500 dark:text-slate-400">{s.label}</p>
            <p className={`text-3xl font-display font-bold tabular-nums ${s.color}`}>{s.val}</p>
          </div>
        ))}
      </div>

      <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-3">
        <div className="flex items-center justify-between text-sm">
          <span className="font-bold">تقدمك في المعادلات المطلوبة والصعبة ({totalPriorityCount})</span>
          <span className="tabular-nums font-semibold text-emerald-700 dark:text-emerald-400">
            {Math.min(100, Math.round(((mastered + understood) / Math.max(1, totalPriorityCount)) * 100))}%
          </span>
        </div>
        <div className="h-2.5 w-full rounded-full bg-slate-100 dark:bg-slate-800 overflow-hidden">
          <div
            className="h-full bg-[#0F7652] transition-all"
            style={{
              width: `${Math.min(100, Math.round(((mastered + understood) / Math.max(1, totalPriorityCount)) * 100))}%`,
            }}
          />
        </div>
        <p className="text-xs text-slate-500 dark:text-slate-400">
          الاختبارات: {quizStats.correct} صح من {quizStats.answered} · التحديات المحلولة: {quizStats.completedChallenges.length}
        </p>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
        <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-3">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">حالة المعادلات المسجلة</h2>
          {entries.length === 0 ? (
            <p className="text-xs text-slate-500">لسه مفيش معادلات متتابعة.</p>
          ) : (
            <div className="divide-y divide-slate-100 dark:divide-slate-800">
              {entries.slice(0, 15).map((p) => (
                <button
                  key={p.formulaId}
                  type="button"
                  onClick={() => onOpenFormula(p.formulaId)}
                  className="w-full py-2.5 flex items-center justify-between text-sm hover:text-emerald-700 cursor-pointer"
                >
                  <span className="font-mono font-semibold" dir="ltr">{p.formulaId}</span>
                  <span className="text-xs text-slate-500 dark:text-slate-400">{STATUS_LABELS[p.status]}</span>
                </button>
              ))}
            </div>
          )}
        </div>

        <div className="rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-[#121C19] p-5 space-y-3">
          <h2 className="text-base font-bold text-slate-900 dark:text-white">آخر النشاطات</h2>
          {history.length === 0 ? (
            <p className="text-xs text-slate-500">ابدأ البحث أو تجربة المعادلات وهيتسجل هنا تلقائي.</p>
          ) : (
            <div className="divide-y divide-slate-100 dark:divide-slate-800">
              {history.slice(0, 12).map((h) => (
                <div key={h.id} className="py-2 flex items-center justify-between gap-2 text-xs">
                  <span className="truncate text-slate-700 dark:text-slate-300">{h.query}</span>
                  <span className="text-slate-400 shrink-0">
                    {h.type === 'search' ? 'بحث' : h.type === 'lab' ? 'المعمل' : 'معادلة'}
                  </span>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

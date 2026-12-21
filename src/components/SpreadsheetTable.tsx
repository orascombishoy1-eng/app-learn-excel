import type { CellPrimitive } from '../types/academy';
import { colIndexToLetters } from '../engine/formulaEngine';

interface SpreadsheetTableProps {
  rows: CellPrimitive[][];
  editable?: boolean;
  onChangeCell?: (rowIdx: number, colIdx: number, value: CellPrimitive) => void;
  maxCols?: number;
  highlightHeader?: boolean;
  compact?: boolean;
}

function parseUserCellInput(raw: string): CellPrimitive {
  if (raw === '') return null;
  if (raw.toUpperCase() === 'TRUE') return true;
  if (raw.toUpperCase() === 'FALSE') return false;
  if (/^-?\d+(\.\d+)?$/.test(raw.trim())) return Number(raw.trim());
  return raw;
}

export function SpreadsheetTable({
  rows,
  editable = false,
  onChangeCell,
  maxCols,
  highlightHeader = true,
  compact = false,
}: SpreadsheetTableProps) {
  const colCount = Math.min(
    maxCols ?? 12,
    Math.max(1, ...rows.map((r) => r.length))
  );

  return (
    <div dir="ltr" className="overflow-x-auto rounded-lg border border-slate-200 dark:border-slate-700/80 bg-white dark:bg-[#111B18]">
      <table className="w-full border-collapse text-left font-mono text-xs tabular-nums">
        <thead>
          <tr className="bg-slate-100 dark:bg-[#172320] text-slate-500 dark:text-slate-400">
            <th className="w-9 border-b border-r border-slate-200 dark:border-slate-700/80 px-2 py-1.5 text-center font-medium select-none" />
            {Array.from({ length: colCount }, (_, c) => (
              <th
                key={c}
                className="border-b border-r last:border-r-0 border-slate-200 dark:border-slate-700/80 px-3 py-1.5 text-center font-semibold select-none"
              >
                {colIndexToLetters(c)}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.map((row, rIdx) => {
            const isHeader = highlightHeader && rIdx === 0;
            return (
              <tr
                key={rIdx}
                className={
                  isHeader
                    ? 'bg-emerald-50/70 dark:bg-emerald-950/35 font-sans font-semibold text-slate-900 dark:text-slate-100'
                    : 'hover:bg-slate-50 dark:hover:bg-slate-800/30 text-slate-800 dark:text-slate-200'
                }
              >
                <td className="border-b border-r border-slate-200 dark:border-slate-700/80 bg-slate-50 dark:bg-[#141F1C] px-2 py-1.5 text-center text-slate-500 dark:text-slate-400 font-medium select-none">
                  {rIdx + 1}
                </td>
                {Array.from({ length: colCount }, (_, cIdx) => {
                  const val = row[cIdx] ?? null;
                  const strVal = val === null ? '' : typeof val === 'boolean' ? (val ? 'TRUE' : 'FALSE') : String(val);
                  const isNumeric = typeof val === 'number';
                  return (
                    <td
                      key={cIdx}
                      className={`border-b border-r last:border-r-0 border-slate-200 dark:border-slate-700/80 ${
                        compact ? 'p-0' : 'p-0'
                      } ${isNumeric ? 'text-right' : 'text-left'}`}
                    >
                      {editable && onChangeCell ? (
                        <input
                          type="text"
                          value={strVal}
                          onChange={(e) => onChangeCell(rIdx, cIdx, parseUserCellInput(e.target.value))}
                          aria-label={`الخلية ${colIndexToLetters(cIdx)}${rIdx + 1}`}
                          dir="auto"
                          className={`w-full min-w-[92px] bg-transparent ${
                            compact ? 'px-2 py-1.5 text-xs' : 'px-3 py-2 text-xs'
                          } ${isNumeric ? 'text-right font-mono' : 'text-left font-sans'} focus:outline-none focus:bg-emerald-50/70 dark:focus:bg-emerald-950/50 focus:ring-1 focus:ring-inset focus:ring-emerald-600`}
                        />
                      ) : (
                        <div
                          dir="auto"
                          className={`${compact ? 'px-2 py-1.5' : 'px-3 py-2'} whitespace-nowrap ${
                            isNumeric ? 'font-mono text-right' : 'font-sans'
                          }`}
                        >
                          {strVal === '' ? <span className="text-slate-300 dark:text-slate-700">—</span> : strVal}
                        </div>
                      )}
                    </td>
                  );
                })}
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}

import * as XLSX from 'xlsx';
import type {
  CellPrimitive,
  ExcelFormula,
  NotebookFolder,
  NotebookItem,
  AcademyDatabaseState,
  ProgressRecord,
} from '../types/academy';
import { STATUS_LABELS } from '../types/academy';

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export function buildSheetXlsxBlob(rows: CellPrimitive[][], sheetName = 'البيانات'): Blob {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
  return new Blob([out], { type: XLSX_MIME });
}

export function exportSheetToXlsx(rows: CellPrimitive[][], filename: string, sheetName = 'البيانات') {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
  XLSX.writeFile(wb, filename.endsWith('.xlsx') ? filename : `${filename}.xlsx`);
}

function getNotebookRows(items: NotebookItem[], folderMap: Record<string, string>): CellPrimitive[][] {
  return [
    ['المعادلة', 'العنوان', 'الصيغة', 'المجلد', 'الأولوية', 'الحالة', 'مثبتة', 'الملاحظات الشخصية', 'الشرح الخاص', 'آخر تعديل'],
    ...items.map((it) => [
      it.formulaName,
      it.title,
      it.formulaSyntax,
      folderMap[it.folderId] || 'عام',
      it.priority === 'high' ? 'عالية' : it.priority === 'medium' ? 'متوسطة' : 'عادية',
      STATUS_LABELS[it.status] || it.status,
      it.pinned ? 'نعم' : 'لا',
      it.notes,
      it.customExplanation,
      it.updatedAt.slice(0, 10),
    ]),
  ];
}

export function exportNotebookToXlsx(items: NotebookItem[], folderMap: Record<string, string>) {
  exportSheetToXlsx(getNotebookRows(items, folderMap), 'معادلاتي_المهمة.xlsx', 'معادلاتي');
}

export function buildNotebookXlsxBlob(items: NotebookItem[], folderMap: Record<string, string>): Blob {
  return buildSheetXlsxBlob(getNotebookRows(items, folderMap), 'معادلاتي');
}

export function buildFoldersXlsxBlob(
  folders: NotebookFolder[],
  folderLinks: Record<string, string[]>,
  formulas: ExcelFormula[],
  progress: Record<string, ProgressRecord>
): Blob {
  const formulaMap = Object.fromEntries(formulas.map((f) => [f.id, f]));
  const rows: CellPrimitive[][] = [['المجلد', 'المعادلة', 'الحالة']];
  for (const fld of folders) {
    const ids = (folderLinks[fld.id] || []).filter((id) => Boolean(formulaMap[id]));
    if (ids.length === 0) {
      rows.push([fld.name, '—', 'بدون معادلات']);
      continue;
    }
    for (const id of ids) {
      const f = formulaMap[id];
      const st = progress[f.id]?.status;
      rows.push([fld.name, f.name, st ? STATUS_LABELS[st] : 'غير محددة']);
    }
  }
  return buildSheetXlsxBlob(rows, 'المجلدات');
}

export function buildSingleFolderXlsxBlob(
  folder: NotebookFolder,
  linkedFormulaIds: string[],
  formulas: ExcelFormula[],
  progress: Record<string, ProgressRecord>
): Blob {
  const formulaMap = Object.fromEntries(formulas.map((f) => [f.id, f]));
  const rows: CellPrimitive[][] = [['المعادلة', 'الحالة']];
  for (const id of linkedFormulaIds) {
    const f = formulaMap[id];
    if (!f) continue;
    const st = progress[f.id]?.status;
    rows.push([f.name, st ? STATUS_LABELS[st] : 'غير محددة']);
  }
  return buildSheetXlsxBlob(rows, folder.name || 'المجلد');
}

export function buildFullBackupJsonBlob(state: AcademyDatabaseState): Blob {
  return new Blob([JSON.stringify(state, null, 2)], { type: 'application/json;charset=utf-8' });
}

export function exportFullBackupJson(state: AcademyDatabaseState) {
  const blob = buildFullBackupJsonBlob(state);
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `excel_academy_backup_${new Date().toISOString().slice(0, 10)}.json`;
  a.click();
  URL.revokeObjectURL(url);
}

export async function importXlsxToRows(file: File): Promise<CellPrimitive[][]> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  const firstSheet = wb.Sheets[wb.SheetNames[0]];
  const aoa = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: null }) as CellPrimitive[][];
  return aoa.slice(0, 30).map((row) => row.slice(0, 12));
}

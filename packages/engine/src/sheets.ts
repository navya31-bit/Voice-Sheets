import { recalculateWorkbook } from "./dag.js";
import type { SheetData, WorkbookState } from "./types.js";

function nextSheetId(sheets: readonly SheetData[]): string {
  const existingIds = new Set(sheets.map((s) => s.id));
  let index = sheets.length + 1;
  while (existingIds.has(`sheet-${index}`)) {
    index += 1;
  }
  return `sheet-${index}`;
}

function nextSheetName(sheets: readonly SheetData[]): string {
  const existingNames = new Set(sheets.map((s) => s.name.toLowerCase()));
  let index = sheets.length + 1;
  while (existingNames.has(`sheet${index}`)) {
    index += 1;
  }
  return `Sheet${index}`;
}

export function addSheet(
  workbook: WorkbookState,
  name?: string,
): WorkbookState {
  const trimmed = name?.trim();
  const sheetName =
    trimmed && trimmed.length > 0 ? trimmed : nextSheetName(workbook.sheets);
  const newSheet: SheetData = {
    id: nextSheetId(workbook.sheets),
    name: sheetName,
    cells: {},
    rowCount: 50,
    colCount: 26,
  };

  return recalculateWorkbook({
    activeSheetId: newSheet.id,
    sheets: [...workbook.sheets, newSheet],
  });
}

export function renameSheet(
  workbook: WorkbookState,
  sheetId: string,
  name: string,
): WorkbookState {
  const trimmed = name.trim();
  if (trimmed.length === 0) {
    return workbook;
  }

  const target = workbook.sheets.find((s) => s.id === sheetId);
  if (!target || target.name === trimmed) {
    return workbook;
  }

  return recalculateWorkbook({
    ...workbook,
    sheets: workbook.sheets.map((sheet) =>
      sheet.id === sheetId ? { ...sheet, name: trimmed } : sheet,
    ),
  });
}

export function deleteSheet(
  workbook: WorkbookState,
  sheetId: string,
): WorkbookState {
  if (workbook.sheets.length <= 1) {
    return workbook;
  }

  const targetIndex = workbook.sheets.findIndex((s) => s.id === sheetId);
  if (targetIndex === -1) {
    return workbook;
  }

  const nextSheets = workbook.sheets.filter((s) => s.id !== sheetId);
  const nextActiveSheetId =
    workbook.activeSheetId === sheetId
      ? nextSheets[Math.min(targetIndex, nextSheets.length - 1)].id
      : workbook.activeSheetId;

  return recalculateWorkbook({
    activeSheetId: nextActiveSheetId,
    sheets: nextSheets,
  });
}

export function setActiveSheet(
  workbook: WorkbookState,
  sheetId: string,
): WorkbookState {
  if (workbook.activeSheetId === sheetId) {
    return workbook;
  }

  if (!workbook.sheets.some((s) => s.id === sheetId)) {
    return workbook;
  }

  return {
    ...workbook,
    activeSheetId: sheetId,
  };
}

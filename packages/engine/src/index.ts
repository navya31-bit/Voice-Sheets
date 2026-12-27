export * from "./types.js";
export {
  colToLabel,
  labelToCol,
  toCellRef,
  parseCellRef,
  tokenize,
  expandRange,
  parseFormula,
  evaluateFormulaAst,
  evaluateFormula,
  evaluateCellData,
  parseLiteralValue,
  FormulaError,
  type ArithmeticOp,
  type ComparisonOp,
  type CellRefResolver,
  type Token,
  type FormulaNode,
} from "./formula.js";
export {
  extractAstRefTargets,
  extractFormulaRefTargets,
  extractAstDependencies,
  extractFormulaDependencies,
  buildDependencyGraph,
  getAffectedCells,
  computeEvaluationPlan,
  recalculateAffectedCells,
  recalculateCells,
  makeWorkbookCellKey,
  parseWorkbookCellKey,
  findSheetByName,
  buildWorkbookDependencyGraph,
  recalculateWorkbookAffected,
  recalculateWorkbook,
  type CellRefTarget,
  type DependencyGraph,
  type EvaluationPlan,
  type SheetBounds,
} from "./dag.js";
export {
  formatPrimitiveValue,
  formatCellValue,
  normalizeCellFormat,
  cloneCellFormat,
  areCellFormatsEqual,
  setCellFormat,
  copyFormat,
} from "./format.js";
export {
  sortRows,
  matchesFilter,
  isRowVisible,
  getVisibleRows,
  setColumnFilter,
  removeColumnFilter,
  clearFilters,
  type SortOptions,
} from "./sortFilter.js";
export { sheetToCsv } from "./csv.js";
export {
  addSheet,
  renameSheet,
  deleteSheet,
  setActiveSheet,
} from "./sheets.js";
export { WorkbookHistory } from "./history.js";

import {
  makeWorkbookCellKey,
  recalculateAffectedCells,
  recalculateWorkbookAffected,
} from "./dag.js";
import { parseCellRef, toCellRef } from "./formula.js";
import type { CellData, SheetData, WorkbookState } from "./types.js";

export function createInitialWorkbook(): WorkbookState {
  return {
    activeSheetId: "sheet-1",
    sheets: [
      {
        id: "sheet-1",
        name: "Sheet1",
        cells: {},
        rowCount: 50,
        colCount: 26,
      },
    ],
  };
}

export function getActiveSheet(workbook: WorkbookState): SheetData {
  const active = workbook.sheets.find(
    (sheet) => sheet.id === workbook.activeSheetId,
  );
  return active ?? workbook.sheets[0];
}

export function normalizeCellRef(ref: string): string {
  const coord = parseCellRef(ref);
  return coord ? toCellRef(coord.row, coord.col) : ref.trim().toUpperCase();
}

export function getCell(
  sheet: SheetData,
  ref: string,
): CellData | undefined {
  return sheet.cells[normalizeCellRef(ref)];
}

function buildUpdatedRawCells(
  cells: Record<string, CellData>,
  normalizedRef: string,
  raw: string,
): Record<string, CellData> | null {
  const existing = cells[normalizedRef];

  if (raw === "" ? existing === undefined || existing.raw === "" : existing?.raw === raw) {
    return null;
  }

  const nextRawCells: Record<string, CellData> = { ...cells };

  if (raw === "") {
    if (existing?.format) {
      nextRawCells[normalizedRef] = {
        raw: "",
        value: null,
        format: existing.format,
      };
    } else {
      delete nextRawCells[normalizedRef];
    }
  } else {
    nextRawCells[normalizedRef] = existing?.format
      ? { raw, value: null, format: existing.format }
      : { raw, value: null };
  }

  return nextRawCells;
}

export function setSheetCellRaw(
  sheet: SheetData,
  ref: string,
  raw: string,
): SheetData {
  const normalizedRef = normalizeCellRef(ref);
  const nextRawCells = buildUpdatedRawCells(sheet.cells, normalizedRef, raw);

  if (!nextRawCells) {
    return sheet;
  }

  return {
    ...sheet,
    cells: recalculateAffectedCells(
      nextRawCells,
      [normalizedRef],
      { rowCount: sheet.rowCount, colCount: sheet.colCount },
      sheet.name,
    ),
  };
}

export function setCellRaw(
  workbook: WorkbookState,
  ref: string,
  raw: string,
  sheetId?: string,
): WorkbookState {
  const targetSheet =
    sheetId !== undefined
      ? workbook.sheets.find((s) => s.id === sheetId)
      : getActiveSheet(workbook);

  if (!targetSheet) {
    return workbook;
  }

  const normalizedRef = normalizeCellRef(ref);
  const nextRawCells = buildUpdatedRawCells(
    targetSheet.cells,
    normalizedRef,
    raw,
  );

  if (!nextRawCells) {
    return workbook;
  }

  const stagedWorkbook: WorkbookState = {
    ...workbook,
    sheets: workbook.sheets.map((sheet) =>
      sheet.id === targetSheet.id ? { ...sheet, cells: nextRawCells } : sheet,
    ),
  };

  return recalculateWorkbookAffected(stagedWorkbook, [
    makeWorkbookCellKey(targetSheet.id, normalizedRef),
  ]);
}

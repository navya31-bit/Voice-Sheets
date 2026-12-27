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
  type Token,
  type FormulaNode,
} from "./formula.js";
export {
  extractAstDependencies,
  extractFormulaDependencies,
  buildDependencyGraph,
  getAffectedCells,
  computeEvaluationPlan,
  recalculateAffectedCells,
  recalculateCells,
  type DependencyGraph,
  type EvaluationPlan,
  type SheetBounds,
} from "./dag.js";
export { formatCellValue, sheetToCsv } from "./csv.js";
export {
  addSheet,
  renameSheet,
  deleteSheet,
  setActiveSheet,
} from "./sheets.js";
export { WorkbookHistory } from "./history.js";

import { recalculateAffectedCells } from "./dag.js";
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

export function setSheetCellRaw(
  sheet: SheetData,
  ref: string,
  raw: string,
): SheetData {
  const normalizedRef = normalizeCellRef(ref);
  const existing = sheet.cells[normalizedRef];

  if (raw === "" ? existing === undefined : existing?.raw === raw) {
    return sheet;
  }

  const nextRawCells: Record<string, CellData> = { ...sheet.cells };

  if (raw === "") {
    delete nextRawCells[normalizedRef];
  } else {
    nextRawCells[normalizedRef] = { raw, value: null };
  }

  return {
    ...sheet,
    cells: recalculateAffectedCells(nextRawCells, [normalizedRef], {
      rowCount: sheet.rowCount,
      colCount: sheet.colCount,
    }),
  };
}

export function setCellRaw(
  workbook: WorkbookState,
  ref: string,
  raw: string,
): WorkbookState {
  const activeSheet = getActiveSheet(workbook);
  const updatedSheet = setSheetCellRaw(activeSheet, ref, raw);

  if (updatedSheet === activeSheet) {
    return workbook;
  }

  return {
    ...workbook,
    sheets: workbook.sheets.map((sheet) =>
      sheet.id === updatedSheet.id ? updatedSheet : sheet,
    ),
  };
}

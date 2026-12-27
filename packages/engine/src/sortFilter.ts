import { recalculateWorkbook } from "./dag.js";
import { formatCellValue } from "./format.js";
import { parseCellRef, toCellRef, tokenize, type Token } from "./formula.js";
import type {
  CellData,
  ColumnFilter,
  SheetData,
  SortSpec,
  WorkbookState,
} from "./types.js";

export interface SortOptions {
  startRow?: number;
  endRow?: number;
  hasHeader?: boolean;
  sheetId?: string;
}

function getValueRank(cell: CellData | undefined): number {
  if (!cell || (cell.raw === "" && cell.value === null && !cell.error)) {
    return 4; // empty
  }
  if (cell.error) {
    return 3;
  }
  if (cell.value === null || cell.value === "") {
    return 4;
  }
  if (typeof cell.value === "number") {
    return 0;
  }
  if (typeof cell.value === "string") {
    return 1;
  }
  if (typeof cell.value === "boolean") {
    return 2;
  }
  return 4;
}

function compareCellsForSort(
  a: CellData | undefined,
  b: CellData | undefined,
  direction: "asc" | "desc",
): number {
  const rankA = getValueRank(a);
  const rankB = getValueRank(b);

  // Empty cells always sort last regardless of direction.
  if (rankA === 4 && rankB === 4) {
    return 0;
  }
  if (rankA === 4) {
    return 1;
  }
  if (rankB === 4) {
    return -1;
  }

  const sign = direction === "asc" ? 1 : -1;

  if (rankA !== rankB) {
    return (rankA - rankB) * sign;
  }

  if (rankA === 0) {
    return ((a!.value as number) - (b!.value as number)) * sign;
  }
  if (rankA === 1) {
    const strA = a!.value as string;
    const strB = b!.value as string;
    const ci = strA.toLowerCase().localeCompare(strB.toLowerCase());
    if (ci !== 0) {
      return ci * sign;
    }
    return strA.localeCompare(strB) * sign;
  }
  if (rankA === 2) {
    return ((a!.value ? 1 : 0) - (b!.value ? 1 : 0)) * sign;
  }
  return (a!.error ?? "").localeCompare(b!.error ?? "") * sign;
}

function rewriteMovedFormulaRowRefs(
  raw: string,
  rowMap: ReadonlyMap<number, number>,
): string {
  if (!raw.startsWith("=") || rowMap.size === 0) {
    return raw;
  }

  const expr = raw.slice(1);
  let tokens: Token[];
  try {
    tokens = tokenize(expr);
  } catch {
    return raw;
  }

  const replacements: Array<{ start: number; end: number; text: string }> = [];

  for (let i = 0; i < tokens.length; i += 1) {
    const tok = tokens[i];
    if (tok.type !== "ident") {
      continue;
    }
    const prev = tokens[i - 1];
    const next = tokens[i + 1];
    if (
      prev?.type === "bang" ||
      prev?.type === "colon" ||
      next?.type === "colon" ||
      next?.type === "lparen"
    ) {
      continue;
    }
    const coord = parseCellRef(tok.value);
    if (!coord) {
      continue;
    }
    const mappedRow = rowMap.get(coord.row);
    if (mappedRow === undefined || mappedRow === coord.row) {
      continue;
    }
    replacements.push({
      start: tok.pos,
      end: tok.pos + tok.value.length,
      text: toCellRef(mappedRow, coord.col),
    });
  }

  if (replacements.length === 0) {
    return raw;
  }

  let rebuilt = "";
  let cursor = 0;
  for (const rep of replacements) {
    rebuilt += expr.slice(cursor, rep.start) + rep.text;
    cursor = rep.end;
  }
  rebuilt += expr.slice(cursor);

  return `=${rebuilt}`;
}

function getMaxPopulatedRow(sheet: SheetData): number {
  let maxRow = -1;
  for (const [ref, cell] of Object.entries(sheet.cells)) {
    if (cell.raw === "" && cell.value === null && !cell.error && !cell.format) {
      continue;
    }
    const coord = parseCellRef(ref);
    if (coord && coord.row < sheet.rowCount && coord.row > maxRow) {
      maxRow = coord.row;
    }
  }
  return maxRow;
}

export function sortRows(
  workbook: WorkbookState,
  specs: readonly SortSpec[],
  options: SortOptions = {},
): WorkbookState {
  if (specs.length === 0) {
    return workbook;
  }

  const targetSheet =
    options.sheetId !== undefined
      ? workbook.sheets.find((s) => s.id === options.sheetId)
      : workbook.sheets.find((s) => s.id === workbook.activeSheetId) ??
        workbook.sheets[0];

  if (!targetSheet) {
    return workbook;
  }

  const validSpecs = specs.filter(
    (s) => s.col >= 0 && s.col < targetSheet.colCount,
  );
  if (validSpecs.length === 0) {
    return workbook;
  }

  const startRow = Math.max(
    0,
    options.startRow ?? (options.hasHeader ? 1 : 0),
  );
  const maxPopulated = getMaxPopulatedRow(targetSheet);
  const endRow = Math.min(
    targetSheet.rowCount - 1,
    options.endRow ?? maxPopulated,
  );

  if (endRow <= startRow) {
    return workbook;
  }

  const rowIndices: number[] = [];
  for (let r = startRow; r <= endRow; r += 1) {
    rowIndices.push(r);
  }

  const sortedIndices = [...rowIndices].sort((rowA, rowB) => {
    for (const spec of validSpecs) {
      const cellA = targetSheet.cells[toCellRef(rowA, spec.col)];
      const cellB = targetSheet.cells[toCellRef(rowB, spec.col)];
      const cmp = compareCellsForSort(cellA, cellB, spec.direction);
      if (cmp !== 0) {
        return cmp;
      }
    }
    return rowA - rowB;
  });

  const rowMap = new Map<number, number>();
  let orderChanged = false;
  for (let i = 0; i < sortedIndices.length; i += 1) {
    const oldRow = sortedIndices[i];
    const newRow = startRow + i;
    rowMap.set(oldRow, newRow);
    if (oldRow !== newRow) {
      orderChanged = true;
    }
  }

  const sortSpecsCopy = validSpecs.map((s) => ({ ...s }));

  if (!orderChanged) {
    const sameSpecs =
      targetSheet.sortState?.length === sortSpecsCopy.length &&
      targetSheet.sortState.every(
        (s, idx) =>
          s.col === sortSpecsCopy[idx].col &&
          s.direction === sortSpecsCopy[idx].direction,
      );
    if (sameSpecs) {
      return workbook;
    }
    return {
      ...workbook,
      sheets: workbook.sheets.map((s) =>
        s.id === targetSheet.id ? { ...s, sortState: sortSpecsCopy } : s,
      ),
    };
  }

  const nextCells: Record<string, CellData> = {};

  // Preserve cells outside the sorted row window untouched.
  for (const [ref, cell] of Object.entries(targetSheet.cells)) {
    const coord = parseCellRef(ref);
    if (!coord || coord.row < startRow || coord.row > endRow) {
      nextCells[ref] = cell;
    }
  }

  // Move sorted rows to their new positions while preserving raw/format and updating moved row refs.
  for (let i = 0; i < sortedIndices.length; i += 1) {
    const oldRow = sortedIndices[i];
    const newRow = startRow + i;

    for (let col = 0; col < targetSheet.colCount; col += 1) {
      const oldRef = toCellRef(oldRow, col);
      const cell = targetSheet.cells[oldRef];
      if (!cell) {
        continue;
      }
      const newRef = toCellRef(newRow, col);
      const rewrittenRaw = rewriteMovedFormulaRowRefs(cell.raw, rowMap);
      nextCells[newRef] = {
        ...cell,
        raw: rewrittenRaw,
      };
    }
  }

  const updatedWorkbook: WorkbookState = {
    ...workbook,
    sheets: workbook.sheets.map((s) =>
      s.id === targetSheet.id
        ? { ...s, cells: nextCells, sortState: sortSpecsCopy }
        : s,
    ),
  };

  return recalculateWorkbook(updatedWorkbook);
}

function parseNumericFilterTarget(value: string): number | null {
  const trimmed = value.trim();
  if (trimmed === "") {
    return null;
  }
  const n = Number(trimmed);
  return Number.isFinite(n) ? n : null;
}

export function matchesFilter(
  cell: CellData | undefined,
  filter: ColumnFilter,
): boolean {
  const target = filter.value;
  const targetTrimmed = target.trim();

  const isEmpty =
    !cell ||
    (cell.raw === "" && cell.value === null && !cell.error) ||
    (!cell.error && (cell.value === null || cell.value === ""));

  if (filter.operator === "contains") {
    if (target === "") {
      return true;
    }
    if (!cell || (!cell.error && (cell.value === null || cell.value === ""))) {
      return false;
    }
    const needle = target.toLowerCase();
    const display = formatCellValue(cell).toLowerCase();
    const rawValue = cell.error
      ? cell.error.toLowerCase()
      : String(cell.value).toLowerCase();
    return display.includes(needle) || rawValue.includes(needle);
  }

  if (filter.operator === "eq" || filter.operator === "neq") {
    let equals = false;
    if (isEmpty) {
      equals = targetTrimmed === "";
    } else if (cell.error) {
      equals = cell.error.toLowerCase() === targetTrimmed.toLowerCase();
    } else if (typeof cell.value === "number") {
      const targetNum = parseNumericFilterTarget(target);
      equals =
        targetNum !== null
          ? cell.value === targetNum
          : String(cell.value).toLowerCase() === targetTrimmed.toLowerCase();
    } else {
      equals =
        String(cell.value).toLowerCase() === targetTrimmed.toLowerCase();
    }
    return filter.operator === "eq" ? equals : !equals;
  }

  // gt / lt
  if (isEmpty || cell.error) {
    return false;
  }

  const targetNum = parseNumericFilterTarget(target);
  if (typeof cell.value === "number" && targetNum !== null) {
    return filter.operator === "gt"
      ? cell.value > targetNum
      : cell.value < targetNum;
  }

  const leftStr = String(cell.value).toLowerCase();
  const rightStr = targetTrimmed.toLowerCase();
  return filter.operator === "gt" ? leftStr > rightStr : leftStr < rightStr;
}

export function isRowVisible(sheet: SheetData, row: number): boolean {
  const filters = sheet.filters;
  if (!filters || filters.length === 0) {
    return true;
  }

  for (const filter of filters) {
    const cell = sheet.cells[toCellRef(row, filter.col)];
    if (!matchesFilter(cell, filter)) {
      return false;
    }
  }
  return true;
}

export function getVisibleRows(sheet: SheetData): number[] {
  const rows: number[] = [];
  const filters = sheet.filters;

  if (!filters || filters.length === 0) {
    for (let r = 0; r < sheet.rowCount; r += 1) {
      rows.push(r);
    }
    return rows;
  }

  for (let r = 0; r < sheet.rowCount; r += 1) {
    if (isRowVisible(sheet, r)) {
      rows.push(r);
    }
  }
  return rows;
}

export function setColumnFilter(
  workbook: WorkbookState,
  filter: ColumnFilter,
  sheetId?: string,
): WorkbookState {
  const targetSheet =
    sheetId !== undefined
      ? workbook.sheets.find((s) => s.id === sheetId)
      : workbook.sheets.find((s) => s.id === workbook.activeSheetId) ??
        workbook.sheets[0];

  if (!targetSheet || filter.col < 0 || filter.col >= targetSheet.colCount) {
    return workbook;
  }

  const existing = targetSheet.filters ?? [];
  const prevMatch = existing.find((f) => f.col === filter.col);
  if (
    prevMatch &&
    prevMatch.operator === filter.operator &&
    prevMatch.value === filter.value
  ) {
    return workbook;
  }

  const nextFilters = [
    ...existing.filter((f) => f.col !== filter.col),
    { ...filter },
  ].sort((a, b) => a.col - b.col);

  return {
    ...workbook,
    sheets: workbook.sheets.map((s) =>
      s.id === targetSheet.id ? { ...s, filters: nextFilters } : s,
    ),
  };
}

export function removeColumnFilter(
  workbook: WorkbookState,
  col: number,
  sheetId?: string,
): WorkbookState {
  const targetSheet =
    sheetId !== undefined
      ? workbook.sheets.find((s) => s.id === sheetId)
      : workbook.sheets.find((s) => s.id === workbook.activeSheetId) ??
        workbook.sheets[0];

  if (!targetSheet || !targetSheet.filters || targetSheet.filters.length === 0) {
    return workbook;
  }

  const nextFilters = targetSheet.filters.filter((f) => f.col !== col);
  if (nextFilters.length === targetSheet.filters.length) {
    return workbook;
  }

  return {
    ...workbook,
    sheets: workbook.sheets.map((s) => {
      if (s.id !== targetSheet.id) {
        return s;
      }
      if (nextFilters.length === 0) {
        const { filters: _removed, ...rest } = s;
        void _removed;
        return rest;
      }
      return { ...s, filters: nextFilters };
    }),
  };
}

export function clearFilters(
  workbook: WorkbookState,
  sheetId?: string,
): WorkbookState {
  const targetSheet =
    sheetId !== undefined
      ? workbook.sheets.find((s) => s.id === sheetId)
      : workbook.sheets.find((s) => s.id === workbook.activeSheetId) ??
        workbook.sheets[0];

  if (!targetSheet || !targetSheet.filters || targetSheet.filters.length === 0) {
    return workbook;
  }

  return {
    ...workbook,
    sheets: workbook.sheets.map((s) => {
      if (s.id !== targetSheet.id) {
        return s;
      }
      const { filters: _removed, ...rest } = s;
      void _removed;
      return rest;
    }),
  };
}

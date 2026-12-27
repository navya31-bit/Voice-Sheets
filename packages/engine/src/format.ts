import { parseCellRef, toCellRef } from "./formula.js";
import type {
  CellBorders,
  CellData,
  CellFormat,
  CellPrimitive,
  SheetData,
  WorkbookState,
} from "./types.js";

function normalizeRefKey(ref: string): string {
  const coord = parseCellRef(ref);
  return coord ? toCellRef(coord.row, coord.col) : ref.trim().toUpperCase();
}

const NUMBER_FORMATTER = new Intl.NumberFormat("en-US", {
  minimumFractionDigits: 2,
  maximumFractionDigits: 2,
});

const CURRENCY_FORMATTER = new Intl.NumberFormat("en-US", {
  style: "currency",
  currency: "USD",
});

const PERCENT_FORMATTER = new Intl.NumberFormat("en-US", {
  style: "percent",
  minimumFractionDigits: 0,
  maximumFractionDigits: 2,
});

const DATE_FORMATTER = new Intl.DateTimeFormat("en-US", {
  year: "numeric",
  month: "short",
  day: "numeric",
  timeZone: "UTC",
});

const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86_400_000;

function formatDateValue(value: number | string): string | null {
  if (typeof value === "number") {
    if (!Number.isFinite(value)) {
      return null;
    }
    // Treat small positive numbers as spreadsheet serial dates and large numbers as Unix ms timestamps.
    const ms =
      Math.abs(value) >= 1_000_000_000_000
        ? value
        : EXCEL_EPOCH_UTC + Math.trunc(value) * MS_PER_DAY;
    const date = new Date(ms);
    if (Number.isNaN(date.getTime())) {
      return null;
    }
    return DATE_FORMATTER.format(date);
  }

  const trimmed = value.trim();
  if (trimmed === "") {
    return null;
  }
  const isoDateOnly = /^(\d{4})-(\d{2})-(\d{2})$/.exec(trimmed);
  if (isoDateOnly) {
    const year = Number.parseInt(isoDateOnly[1], 10);
    const month = Number.parseInt(isoDateOnly[2], 10) - 1;
    const day = Number.parseInt(isoDateOnly[3], 10);
    const date = new Date(Date.UTC(year, month, day));
    if (
      !Number.isNaN(date.getTime()) &&
      date.getUTCFullYear() === year &&
      date.getUTCMonth() === month &&
      date.getUTCDate() === day
    ) {
      return DATE_FORMATTER.format(date);
    }
    return null;
  }

  const parsed = Date.parse(trimmed);
  if (Number.isNaN(parsed)) {
    return null;
  }
  return DATE_FORMATTER.format(new Date(parsed));
}

function toFiniteNumber(value: CellPrimitive): number | null {
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : null;
  }
  if (typeof value === "string") {
    const trimmed = value.trim();
    if (trimmed === "") {
      return null;
    }
    const parsed = Number(trimmed);
    return Number.isFinite(parsed) ? parsed : null;
  }
  return null;
}

export function formatPrimitiveValue(
  value: CellPrimitive,
  format?: CellFormat,
): string {
  if (value === null || value === "") {
    return "";
  }

  const numberFormat = format?.numberFormat ?? "general";
  if (numberFormat === "general") {
    return String(value);
  }

  if (numberFormat === "date") {
    if (typeof value === "number" || typeof value === "string") {
      const formatted = formatDateValue(value);
      if (formatted !== null) {
        return formatted;
      }
    }
    return String(value);
  }

  const numeric = toFiniteNumber(value);
  if (numeric === null) {
    return String(value);
  }

  switch (numberFormat) {
    case "number":
      return NUMBER_FORMATTER.format(numeric);
    case "currency":
      return CURRENCY_FORMATTER.format(numeric);
    case "percentage":
      return PERCENT_FORMATTER.format(numeric);
    default:
      return String(value);
  }
}

export function formatCellValue(cell: CellData | undefined): string;
export function formatCellValue(
  value: CellPrimitive,
  format?: CellFormat,
): string;
export function formatCellValue(
  cellOrValue: CellData | CellPrimitive | undefined,
  format?: CellFormat,
): string {
  if (
    cellOrValue !== null &&
    typeof cellOrValue === "object" &&
    "raw" in cellOrValue &&
    "value" in cellOrValue
  ) {
    if (cellOrValue.error) {
      return cellOrValue.error;
    }
    return formatPrimitiveValue(cellOrValue.value, cellOrValue.format);
  }

  if (cellOrValue === undefined) {
    return "";
  }

  return formatPrimitiveValue(cellOrValue, format);
}

function normalizeBorders(
  borders: boolean | CellBorders | undefined,
): boolean | CellBorders | undefined {
  if (!borders) {
    return undefined;
  }
  if (borders === true) {
    return true;
  }
  const normalized: CellBorders = {};
  if (borders.top) normalized.top = true;
  if (borders.right) normalized.right = true;
  if (borders.bottom) normalized.bottom = true;
  if (borders.left) normalized.left = true;
  return Object.keys(normalized).length > 0 ? normalized : undefined;
}

export function normalizeCellFormat(
  format: CellFormat | undefined,
): CellFormat | undefined {
  if (!format) {
    return undefined;
  }

  const normalized: CellFormat = {};
  if (format.numberFormat && format.numberFormat !== "general") {
    normalized.numberFormat = format.numberFormat;
  }
  if (format.fillColor && format.fillColor.trim() !== "") {
    normalized.fillColor = format.fillColor.trim();
  }
  if (format.textColor && format.textColor.trim() !== "") {
    normalized.textColor = format.textColor.trim();
  }
  if (format.bold) {
    normalized.bold = true;
  }
  if (format.italic) {
    normalized.italic = true;
  }
  if (format.align) {
    normalized.align = format.align;
  }
  const borders = normalizeBorders(format.borders);
  if (borders !== undefined) {
    normalized.borders = borders;
  }

  return Object.keys(normalized).length > 0 ? normalized : undefined;
}

export function cloneCellFormat(
  format: CellFormat | undefined,
): CellFormat | undefined {
  const normalized = normalizeCellFormat(format);
  if (!normalized) {
    return undefined;
  }
  return {
    ...normalized,
    ...(typeof normalized.borders === "object"
      ? { borders: { ...normalized.borders } }
      : {}),
  };
}

export function areCellFormatsEqual(
  a: CellFormat | undefined,
  b: CellFormat | undefined,
): boolean {
  const na = normalizeCellFormat(a);
  const nb = normalizeCellFormat(b);
  if (na === nb) {
    return true;
  }
  if (!na || !nb) {
    return false;
  }
  if (
    na.numberFormat !== nb.numberFormat ||
    na.fillColor !== nb.fillColor ||
    na.textColor !== nb.textColor ||
    na.bold !== nb.bold ||
    na.italic !== nb.italic ||
    na.align !== nb.align
  ) {
    return false;
  }
  if (na.borders === nb.borders) {
    return true;
  }
  if (
    typeof na.borders === "object" &&
    typeof nb.borders === "object" &&
    na.borders !== null &&
    nb.borders !== null
  ) {
    return (
      Boolean(na.borders.top) === Boolean(nb.borders.top) &&
      Boolean(na.borders.right) === Boolean(nb.borders.right) &&
      Boolean(na.borders.bottom) === Boolean(nb.borders.bottom) &&
      Boolean(na.borders.left) === Boolean(nb.borders.left)
    );
  }
  return false;
}

function applyFormatToSheet(
  sheet: SheetData,
  normalizedRef: string,
  nextFormat: CellFormat | undefined,
): SheetData {
  const existing = sheet.cells[normalizedRef];
  const cleanFormat = cloneCellFormat(nextFormat);

  if (areCellFormatsEqual(existing?.format, cleanFormat)) {
    return sheet;
  }

  const nextCells: Record<string, CellData> = { ...sheet.cells };

  if (!cleanFormat && (!existing || existing.raw === "")) {
    delete nextCells[normalizedRef];
  } else {
    const baseCell: CellData = existing ?? { raw: "", value: null };
    if (cleanFormat) {
      nextCells[normalizedRef] = { ...baseCell, format: cleanFormat };
    } else {
      const { format: _removed, ...rest } = baseCell;
      void _removed;
      nextCells[normalizedRef] = rest;
    }
  }

  return {
    ...sheet,
    cells: nextCells,
  };
}

export function setCellFormat(
  workbook: WorkbookState,
  ref: string,
  patch: Partial<CellFormat>,
  sheetId?: string,
): WorkbookState {
  const targetSheet =
    sheetId !== undefined
      ? workbook.sheets.find((s) => s.id === sheetId)
      : workbook.sheets.find((s) => s.id === workbook.activeSheetId) ??
        workbook.sheets[0];

  if (!targetSheet) {
    return workbook;
  }

  const normalizedRef = normalizeRefKey(ref);
  const existing = targetSheet.cells[normalizedRef];
  const merged = normalizeCellFormat({
    ...existing?.format,
    ...patch,
  });

  const updatedSheet = applyFormatToSheet(targetSheet, normalizedRef, merged);
  if (updatedSheet === targetSheet) {
    return workbook;
  }

  return {
    ...workbook,
    sheets: workbook.sheets.map((s) =>
      s.id === updatedSheet.id ? updatedSheet : s,
    ),
  };
}

export function copyFormat(
  workbook: WorkbookState,
  fromRef: string,
  toRef: string,
  fromSheetId?: string,
  toSheetId?: string,
): WorkbookState {
  const activeSheet =
    workbook.sheets.find((s) => s.id === workbook.activeSheetId) ??
    workbook.sheets[0];

  const sourceSheet =
    fromSheetId !== undefined
      ? workbook.sheets.find((s) => s.id === fromSheetId)
      : activeSheet;
  const targetSheet =
    toSheetId !== undefined
      ? workbook.sheets.find((s) => s.id === toSheetId)
      : activeSheet;

  if (!sourceSheet || !targetSheet) {
    return workbook;
  }

  const sourceCell = sourceSheet.cells[normalizeRefKey(fromRef)];
  const sourceFormat = cloneCellFormat(sourceCell?.format);
  const targetRef = normalizeRefKey(toRef);

  const updatedTarget = applyFormatToSheet(targetSheet, targetRef, sourceFormat);
  if (updatedTarget === targetSheet) {
    return workbook;
  }

  return {
    ...workbook,
    sheets: workbook.sheets.map((s) =>
      s.id === updatedTarget.id ? updatedTarget : s,
    ),
  };
}

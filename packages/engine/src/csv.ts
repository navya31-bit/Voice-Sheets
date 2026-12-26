import { parseCellRef, toCellRef } from "./formula.js";
import type { CellData, SheetData } from "./types.js";

export function formatCellValue(cell: CellData | undefined): string {
  if (!cell) {
    return "";
  }
  if (cell.error) {
    return cell.error;
  }
  if (cell.value === null) {
    return "";
  }
  return String(cell.value);
}

function escapeCsvField(field: string): string {
  if (
    field.includes(",") ||
    field.includes('"') ||
    field.includes("\n") ||
    field.includes("\r")
  ) {
    return `"${field.replaceAll('"', '""')}"`;
  }
  return field;
}

export function sheetToCsv(sheet: SheetData): string {
  let maxRow = -1;
  let maxCol = -1;

  for (const [ref, cell] of Object.entries(sheet.cells)) {
    const display = formatCellValue(cell);
    if (display === "" && cell.raw === "") {
      continue;
    }
    const coord = parseCellRef(ref);
    if (!coord) {
      continue;
    }
    if (coord.row < sheet.rowCount && coord.col < sheet.colCount) {
      if (coord.row > maxRow) {
        maxRow = coord.row;
      }
      if (coord.col > maxCol) {
        maxCol = coord.col;
      }
    }
  }

  if (maxRow < 0 || maxCol < 0) {
    return "";
  }

  const lines: string[] = [];
  for (let r = 0; r <= maxRow; r += 1) {
    const fields: string[] = [];
    for (let c = 0; c <= maxCol; c += 1) {
      const ref = toCellRef(r, c);
      fields.push(escapeCsvField(formatCellValue(sheet.cells[ref])));
    }
    lines.push(fields.join(","));
  }

  return lines.join("\r\n");
}

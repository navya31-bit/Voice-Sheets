export type CellPrimitive = string | number | boolean | null;

export interface CellData {
  raw: string;
  value: CellPrimitive;
  error?: string;
}

export interface SheetData {
  id: string;
  name: string;
  cells: Record<string, CellData>; // key: "A1", "B2", etc.
  rowCount: number;
  colCount: number;
}

export interface WorkbookState {
  activeSheetId: string;
  sheets: SheetData[];
}

export interface CellCoord {
  row: number; // 0-based
  col: number; // 0-based
}

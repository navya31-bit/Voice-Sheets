export type CellPrimitive = string | number | boolean | null;

export type NumberFormatType =
  | "general"
  | "number"
  | "currency"
  | "percentage"
  | "date";

export type CellAlign = "left" | "center" | "right";

export interface CellBorders {
  top?: boolean;
  right?: boolean;
  bottom?: boolean;
  left?: boolean;
}

export interface CellFormat {
  numberFormat?: NumberFormatType;
  fillColor?: string;
  textColor?: string;
  bold?: boolean;
  italic?: boolean;
  align?: CellAlign;
  borders?: boolean | CellBorders;
}

export interface CellData {
  raw: string;
  value: CellPrimitive;
  error?: string;
  format?: CellFormat;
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

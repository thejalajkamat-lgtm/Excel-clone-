export type CellValue = string | number | boolean | null;

export type BorderSide = { style: "thin" | "medium" | "thick"; color?: string };

export type CellStyle = {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontSize?: number;
  fontFamily?: string;
  color?: string;
  fill?: string;
  align?: "left" | "center" | "right";
  vAlign?: "top" | "middle" | "bottom";
  wrap?: boolean;
  border?: { top?: BorderSide; bottom?: BorderSide; left?: BorderSide; right?: BorderSide };
  numFmt?: string;
};

export const NUMBER_FORMATS = [
  "General",
  "0.00",
  "#,##0",
  "#,##0.00",
  "$#,##0.00",
  "€#,##0.00",
  "£#,##0.00",
  "0%",
  "0.00%",
  "0.000",
  "m/d/yy",
  "m/d/yyyy",
  "yyyy-mm-dd",
  "h:mm AM/PM",
  "@",
] as const;

export type CellRecord = {
  value: CellValue;
  formula?: string;
  style?: CellStyle;
};

export type CellRange = { r1: number; c1: number; r2: number; c2: number };

export type AutoFilter = {
  range: CellRange;
  criteria: Record<number, string>;
  hidden: number[];
};

export type Worksheet = {
  id: string;
  name: string;
  cells: Record<string, CellRecord>;
  columnWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  rowCount: number;
  columnCount: number;
  merges?: string[];
  frozenRows?: number;
  frozenColumns?: number;
  tabColor?: string;
  autoFilter?: AutoFilter;
};

export type Workbook = {
  name: string;
  sheets: Worksheet[];
  activeSheetId: string;
};

export type CellAddress = {
  row: number;
  column: number;
};

export const DEFAULT_ROW_HEIGHT = 24;
export const DEFAULT_COLUMN_WIDTH = 100;

export function createSheet(name: string, id: string = crypto.randomUUID()): Worksheet {
  return {
    id,
    name,
    cells: {},
    columnWidths: {},
    rowHeights: {},
    rowCount: 1000,
    columnCount: 100,
  };
}

export function createBlankWorkbook(): Workbook {
  const first = createSheet("Sheet1", "sheet-1");
  const second = createSheet("Sheet2", "sheet-2");
  return { name: "Book1", sheets: [first, second], activeSheetId: first.id };
}

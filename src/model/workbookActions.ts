import {
  addressFromIndexes,
  boundsFromRange,
  normalizeAddress,
  parseAddress,
  rangeFromBounds,
} from "./address";
import type { CellRecord, CellStyle, CellValue, Workbook, Worksheet } from "./types";
import { adjustFormulaForStructure, translateFormula, type StructureChange } from "../formula/translateFormula";
import { isErrorMessage } from "../formula/functions";
import { recalculateWorksheet } from "../formula/dependencyGraph";

export function activeSheet(workbook: Workbook): Worksheet {
  return workbook.sheets.find((sheet) => sheet.id === workbook.activeSheetId) ?? workbook.sheets[0];
}

export function withActiveSheet(workbook: Workbook, update: (sheet: Worksheet) => Worksheet): Workbook {
  return {
    ...workbook,
    sheets: workbook.sheets.map((sheet) => sheet.id === workbook.activeSheetId ? update(sheet) : sheet),
  };
}

function parseLiteral(input: string): CellValue {
  if (input === "") return null;
  if (/^(true|false)$/i.test(input)) return input.toLowerCase() === "true";
  if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(input)) return Number(input);
  return input;
}

function writeCell(cells: Record<string, CellRecord>, address: string, input: string): void {
  const prior = cells[address];
  const formula = input.startsWith("=") ? input.slice(1) : undefined;
  if (input === "") {
    delete cells[address];
    return;
  }
  cells[address] = {
    ...(prior?.style ? { style: prior.style } : {}),
    value: formula === undefined ? parseLiteral(input) : "",
    ...(formula !== undefined ? { formula } : {}),
  };
}

export function setCellInput(sheet: Worksheet, address: string, input: string): Worksheet {
  const cells = { ...sheet.cells };
  writeCell(cells, normalizeAddress(address), input);
  return recalculateWorksheet({ ...sheet, cells });
}

export function setCellInputs(sheet: Worksheet, inputs: Array<{ address: string; input: string }>): Worksheet {
  const cells = { ...sheet.cells };
  for (const { address, input } of inputs) writeCell(cells, normalizeAddress(address), input);
  return recalculateWorksheet({ ...sheet, cells });
}

export function updateCellStyle(sheet: Worksheet, address: string, update: Partial<CellStyle>): Worksheet {
  return updateCellStyles(sheet, [address], update);
}

export function updateCellStyles(sheet: Worksheet, addresses: string[], update: Partial<CellStyle>): Worksheet {
  const cells = { ...sheet.cells };
  for (const address of addresses) {
    const prior: CellRecord = cells[address] ?? { value: null };
    const style = { ...prior.style, ...update };
    if (style.border && Object.values(style.border).every((side) => !side)) delete style.border;
    cells[address] = { ...prior, style };
  }
  return { ...sheet, cells };
}

export function clearCells(sheet: Worksheet, addresses: string[], mode: "contents" | "formatting" | "all" = "contents"): Worksheet {
  let cells = { ...sheet.cells };
  for (const address of addresses) {
    const prior = cells[address];
    if (!prior) continue;
    if (mode === "contents") {
      if (prior.style) cells[address] = { value: null, style: prior.style };
      else delete cells[address];
    } else if (mode === "formatting") {
      if (prior.formula !== undefined || prior.value !== null) cells[address] = { value: prior.value, formula: prior.formula };
      else delete cells[address];
    } else {
      delete cells[address];
    }
  }
  return { ...sheet, cells };
}

export function resizeColumn(sheet: Worksheet, index: number, width: number): Worksheet {
  return { ...sheet, columnWidths: { ...sheet.columnWidths, [index]: Math.max(40, Math.min(520, width)) } };
}

export function resizeRow(sheet: Worksheet, index: number, height: number): Worksheet {
  return { ...sheet, rowHeights: { ...sheet.rowHeights, [index]: Math.max(18, Math.min(400, height)) } };
}

export function cellInput(cell: CellRecord | undefined): string {
  if (!cell) return "";
  if (cell.formula !== undefined) return `=${cell.formula}`;
  return cell.value === null ? "" : String(cell.value);
}

function remapKeys<T>(record: Record<number, T>, change: StructureChange): Record<number, T> {
  const isRow = change.op === "insertRow" || change.op === "deleteRow";
  const output: Record<number, T> = {};
  for (const [raw, value] of Object.entries(record)) {
    let index = Number(raw);
    if (isRow) {
      if (change.op === "insertRow") { if (index >= change.index) index += change.count; }
      else {
        if (index >= change.index + change.count) index -= change.count;
        else if (index >= change.index) continue;
      }
    } else {
      if (change.op === "insertColumn") { if (index >= change.index) index += change.count; }
      else {
        if (index >= change.index + change.count) index -= change.count;
        else if (index >= change.index) continue;
      }
    }
    output[index] = value;
  }
  return output;
}

function remapCells(cells: Record<string, CellRecord>, change: StructureChange): Record<string, CellRecord> {
  const isRow = change.op === "insertRow" || change.op === "deleteRow";
  const output: Record<string, CellRecord> = {};
  for (const [address, record] of Object.entries(cells)) {
    const parsed = parseAddress(address);
    if (!parsed) continue;
    let { row, column } = parsed;
    if (isRow) {
      if (change.op === "insertRow") { if (row >= change.index) row += change.count; }
      else {
        if (row >= change.index + change.count) row -= change.count;
        else if (row >= change.index) continue;
      }
    } else {
      if (change.op === "insertColumn") { if (column >= change.index) column += change.count; }
      else {
        if (column >= change.index + change.count) column -= change.count;
        else if (column >= change.index) continue;
      }
    }
    if (row < 0 || column < 0) continue;
    output[addressFromIndexes(row, column)] = record;
  }
  return output;
}

/** Applies a row/column insert or delete to one sheet and rewrites every formula in the workbook. */
export function withStructureChange(workbook: Workbook, sheetId: string, change: StructureChange): Workbook {
  const changed = workbook.sheets.find((sheet) => sheet.id === sheetId);
  if (!changed) return workbook;
  const sheets = workbook.sheets.map((sheet) => {
    if (sheet.id === sheetId) {
      return {
        ...sheet,
        cells: remapCells(sheet.cells, change),
        rowHeights: change.op.includes("Row") ? remapKeys(sheet.rowHeights, change) : sheet.rowHeights,
        columnWidths: change.op.includes("Column") ? remapKeys(sheet.columnWidths, change) : sheet.columnWidths,
        merges: (sheet.merges ?? []).map((merge) => adjustFormulaForStructure(merge, change, sheet.name)).filter((merge) => !merge.includes("#REF!")),
        autoFilter: undefined,
      };
    }
    const cells = Object.fromEntries(Object.entries(sheet.cells).map(([address, record]) => [
      address,
      record.formula !== undefined ? { ...record, formula: adjustFormulaForStructure(record.formula, change, changed.name) } : record,
    ]));
    return { ...sheet, cells };
  });
  return { ...workbook, sheets };
}

export function mergeCells(sheet: Worksheet, range: string): Worksheet {
  const bounds = boundsFromRange(range);
  if (!bounds) return sheet;
  const overlaps = (other: string): boolean => {
    const target = boundsFromRange(other);
    if (!target) return false;
    return !(bounds.r2 < target.r1 || target.r2 < bounds.r1 || bounds.c2 < target.c1 || target.c2 < bounds.c1);
  };
  const merges = (sheet.merges ?? []).filter((merge) => !overlaps(merge));
  merges.push(rangeFromBounds(bounds.r1, bounds.c1, bounds.r2, bounds.c2));
  return { ...sheet, merges };
}

export function unmergeCells(sheet: Worksheet, range: string): Worksheet {
  const bounds = boundsFromRange(range);
  if (!bounds) return { ...sheet, merges: [] };
  const merges = (sheet.merges ?? []).filter((merge) => {
    const target = boundsFromRange(merge);
    if (!target) return false;
    return target.r2 < bounds.r1 || bounds.r2 < target.r1 || target.c2 < bounds.c1 || bounds.c2 < target.c1;
  });
  return { ...sheet, merges };
}

export function setFreeze(sheet: Worksheet, rows: number, columns: number): Worksheet {
  return { ...sheet, frozenRows: rows, frozenColumns: columns };
}

export function renameWorksheet(workbook: Workbook, sheetId: string, name: string): Workbook {
  const prior = workbook.sheets.find((sheet) => sheet.id === sheetId);
  const clean = name.trim().slice(0, 31) || prior?.name || "Sheet";
  if (!prior || prior.name === clean) return workbook;
  const escaped = prior.name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const referencePattern = new RegExp(`(?:'${escaped}'|${escaped})!`, "gi");
  const sheets = workbook.sheets.map((sheet) => ({
    ...sheet,
    cells: Object.fromEntries(Object.entries(sheet.cells).map(([address, record]) => [
      address,
      record.formula !== undefined ? { ...record, formula: record.formula.replace(referencePattern, `'${clean}'!`) } : record,
    ])),
  }));
  return {
    ...workbook,
    sheets: sheets.map((sheet) => (sheet.id === sheetId ? { ...sheet, name: clean } : sheet)),
  };
}

export function deleteWorksheet(workbook: Workbook, sheetId: string): Workbook {
  if (workbook.sheets.length <= 1) return workbook;
  const target = workbook.sheets.find((sheet) => sheet.id === sheetId);
  if (!target) return workbook;
  const escaped = target.name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const referencePattern = new RegExp(`(?:'${escaped}'|${escaped})!(\\$?[A-Z]{1,3}\\$?[1-9]\\d*)`, "gi");
  const sheets = workbook.sheets.filter((sheet) => sheet.id !== sheetId).map((sheet) => ({
    ...sheet,
    cells: Object.fromEntries(Object.entries(sheet.cells).map(([address, record]) => [
      address,
      record.formula !== undefined ? { ...record, formula: record.formula.replace(referencePattern, "#REF!") } : record,
    ])),
  }));
  return { ...workbook, sheets, activeSheetId: workbook.activeSheetId === sheetId ? sheets[0].id : workbook.activeSheetId };
}

export function moveWorksheet(workbook: Workbook, sheetId: string, delta: number): Workbook {
  const index = workbook.sheets.findIndex((sheet) => sheet.id === sheetId);
  const target = index + delta;
  if (index < 0 || target < 0 || target >= workbook.sheets.length) return workbook;
  const sheets = [...workbook.sheets];
  const [sheet] = sheets.splice(index, 1);
  sheets.splice(target, 0, sheet);
  return { ...workbook, sheets };
}

export function addWorksheet(workbook: Workbook): Workbook {
  let index = workbook.sheets.length + 1;
  while (workbook.sheets.some((sheet) => sheet.name === `Sheet${index}`)) index += 1;
  const sheet: Worksheet = {
    id: crypto.randomUUID(),
    name: `Sheet${index}`,
    cells: {},
    columnWidths: {},
    rowHeights: {},
    rowCount: 1000,
    columnCount: 100,
  };
  return { ...workbook, sheets: [...workbook.sheets, sheet], activeSheetId: sheet.id };
}

/** Sorts the rows of a range by one column, moving values, formulas and styles together. */
export function sortRange(sheet: Worksheet, range: string, byColumn: number, ascending: boolean): Worksheet {
  const bounds = boundsFromRange(range);
  if (!bounds) return sheet;
  const { r1, c1, r2, c2 } = bounds;
  const rows: CellRecord[][] = [];
  for (let row = r1; row <= r2; row += 1) {
    const line: CellRecord[] = [];
    for (let column = c1; column <= c2; column += 1) line.push(sheet.cells[addressFromIndexes(row, column)] ?? { value: null });
    rows.push(line);
  }
  const sortIndex = Math.max(0, Math.min(c2 - c1, byColumn - c1));
  const rank = (record: CellRecord): number => {
    const value = record.value;
    if (value === null || value === "") return 3;
    if (typeof value === "number") return 0;
    if (typeof value === "boolean") return 2;
    if (isErrorMessage(value)) return 4;
    return 1;
  };
  rows.sort((a, b) => {
    const [left, right] = [a[sortIndex], b[sortIndex]];
    const [leftRank, rightRank] = [rank(left), rank(right)];
    if (leftRank !== rightRank) return ascending ? leftRank - rightRank : rightRank - leftRank;
    if (leftRank === 0) return ascending ? (left.value as number) - (right.value as number) : (right.value as number) - (left.value as number);
    const comparison = String(left.value ?? "").localeCompare(String(right.value ?? ""), undefined, { numeric: true, sensitivity: "base" });
    return ascending ? comparison : -comparison;
  });
  const cells = { ...sheet.cells };
  rows.forEach((line, rowOffset) => {
    line.forEach((record, columnOffset) => {
      const address = addressFromIndexes(r1 + rowOffset, c1 + columnOffset);
      if (record.value === null && record.formula === undefined && !record.style) delete cells[address];
      else cells[address] = record;
    });
  });
  return { ...sheet, cells };
}

function matchesCriteria(value: CellValue, criteria: string): boolean {
  const match = /^(<=|>=|<>|=|<|>)(.*)$/.exec(criteria.trim());
  const operator = match ? match[1] : "=";
  const target = (match ? match[2] : criteria).trim();
  if (operator === "<>") return !matchesCriteria(value, target);
  const targetNumber = Number(target);
  const targetIsNumber = target !== "" && Number.isFinite(targetNumber);
  if (targetIsNumber && typeof value === "number") {
    switch (operator) {
      case ">": return value > targetNumber;
      case "<": return value < targetNumber;
      case ">=": return value >= targetNumber;
      case "<=": return value <= targetNumber;
      default: return value === targetNumber;
    }
  }
  if (operator !== "=") {
    const comparison = String(value ?? "").localeCompare(target, undefined, { sensitivity: "base" });
    switch (operator) {
      case ">": return comparison > 0;
      case "<": return comparison < 0;
      case ">=": return comparison >= 0;
      case "<=": return comparison <= 0;
      default: return false;
    }
  }
  if (target === "") return value === null || value === "";
  const pattern = target.replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/\\\*/g, ".*").replace(/\\\?/g, ".");
  return new RegExp(`^${pattern}$`, "i").test(String(value ?? ""));
}

export function applyAutoFilter(sheet: Worksheet, range: string, criteria: Record<number, string>): Worksheet {
  const bounds = boundsFromRange(range);
  if (!bounds) return sheet;
  const hidden: number[] = [];
  const active = Object.entries(criteria).filter(([, value]) => value.trim() !== "");
  for (let row = bounds.r1 + 1; row <= bounds.r2; row += 1) {
    const fails = active.some(([column, value]) => {
      const cell = sheet.cells[addressFromIndexes(row, Number(column))];
      return !matchesCriteria(cell?.value ?? null, value);
    });
    if (fails) hidden.push(row);
  }
  return { ...sheet, autoFilter: { range: bounds, criteria, hidden } };
}

export function clearAutoFilter(sheet: Worksheet): Worksheet {
  return { ...sheet, autoFilter: undefined };
}

export type ClipboardMatrix = { origin: { row: number; column: number }; rows: Array<Array<{ input: string; style?: CellStyle }>> };

/** Writes a copied matrix at a target position, translating relative formulas. */
export function pasteMatrix(sheet: Worksheet, targetRow: number, targetColumn: number, matrix: ClipboardMatrix, options: { valuesOnly?: boolean; formatsOnly?: boolean; translate?: boolean } = {}): Worksheet {
  let next = sheet;
  if (!options.formatsOnly) {
    const cells = { ...next.cells };
    matrix.rows.forEach((line, rowOffset) => line.forEach((entry, columnOffset) => {
      const address = addressFromIndexes(targetRow + rowOffset, targetColumn + columnOffset);
      const rowDelta = options.translate === false ? 0 : targetRow - matrix.origin.row;
      const columnDelta = options.translate === false ? 0 : targetColumn - matrix.origin.column;
      const input = entry.input.startsWith("=")
        ? `=${translateFormula(entry.input.slice(1), rowDelta, columnDelta)}`
        : entry.input;
      writeCell(cells, address, input);
    }));
    next = { ...next, cells };
  }
  if (!options.valuesOnly) {
    const cells = { ...next.cells };
    matrix.rows.forEach((line, rowOffset) => line.forEach((entry, columnOffset) => {
      if (!entry.style) return;
      const address = addressFromIndexes(targetRow + rowOffset, targetColumn + columnOffset);
      const prior: CellRecord = cells[address] ?? { value: null };
      cells[address] = { ...prior, style: { ...entry.style } };
    }));
    next = { ...next, cells };
  }
  return next;
}

/** Excel-style fill: copies with translation, or extends a linear series from 2+ numeric source cells. */
export function fillRange(sheet: Worksheet, source: { r1: number; c1: number; r2: number; c2: number }, target: { r1: number; c1: number; r2: number; c2: number }): Worksheet {
  const cells = { ...sheet.cells };
  const down = target.r2 > source.r2 && target.r1 >= source.r1;
  const up = target.r1 < source.r1 && target.r2 <= source.r2;
  const right = target.c2 > source.c2 && target.c1 >= source.c1;
  const left = target.c1 < source.c1 && target.c2 <= source.c2;
  const sourceRows: CellRecord[][] = [];
  for (let row = source.r1; row <= source.r2; row += 1) {
    const line: CellRecord[] = [];
    for (let column = source.c1; column <= source.c2; column += 1) line.push(sheet.cells[addressFromIndexes(row, column)] ?? { value: null });
    sourceRows.push(line);
  }
  const along = down || up
    ? sourceRows.map((line) => line[0] ?? { value: null })
    : (sourceRows[0] ?? []).map((record) => record ?? { value: null });
  const series = along.map((record) => record.value).filter((value): value is number => typeof value === "number");
  const useSeries = series.length >= 2 && series.length === along.length;
  const step = useSeries ? series[1] - series[0] : 0;
  const writeAt = (row: number, column: number, record: CellRecord, input: string): void => {
    if (input === "" && !record.style) {
      delete cells[addressFromIndexes(row, column)];
      return;
    }
    cells[addressFromIndexes(row, column)] = {
      ...(record.style ? { style: { ...record.style } } : {}),
      value: record.formula !== undefined ? "" : parseLiteral(input),
      ...(record.formula !== undefined ? { formula: input.slice(1) } : {}),
    };
  };
  const templateAt = (index: number): CellRecord => along[index] ?? { value: null };
  if (down || up) {
    const [from, to, forward] = down ? [source.r2 + 1, target.r2, true] : [target.r1, source.r1 - 1, false];
    for (let row = from; forward ? row <= to : row >= to; forward ? row += 1 : row -= 1) {
      const distance = Math.abs(row - (forward ? source.r2 : source.r1));
      for (let offset = 0; offset < source.c2 - source.c1 + 1; offset += 1) {
        if (down) {
          const templateIndex = (distance - 1) % along.length;
          const template = templateAt(templateIndex);
          const rowDelta = row - (source.r1 + templateIndex);
          const input = template.formula !== undefined
            ? `=${translateFormula(template.formula, rowDelta, 0)}`
            : useSeries ? String((series.at(-1) as number) + step * distance) : cellInput(template);
          writeAt(row, source.c1 + offset, template, input);
        } else {
          const templateIndex = along.length - 1 - ((distance - 1) % along.length);
          const template = templateAt(templateIndex);
          const rowDelta = row - (source.r1 + templateIndex);
          const input = template.formula !== undefined
            ? `=${translateFormula(template.formula, rowDelta, 0)}`
            : useSeries ? String((series[0] as number) - step * distance) : cellInput(template);
          writeAt(row, source.c1 + offset, template, input);
        }
      }
    }
  } else if (right || left) {
    const [from, to, forward] = right ? [source.c2 + 1, target.c2, true] : [target.c1, source.c1 - 1, false];
    for (let column = from; forward ? column <= to : column >= to; forward ? column += 1 : column -= 1) {
      const distance = Math.abs(column - (forward ? source.c2 : source.c1));
      for (let offset = 0; offset < source.r2 - source.r1 + 1; offset += 1) {
        if (right) {
          const templateIndex = (distance - 1) % along.length;
          const template = templateAt(templateIndex);
          const columnDelta = column - (source.c1 + templateIndex);
          const input = template.formula !== undefined
            ? `=${translateFormula(template.formula, 0, columnDelta)}`
            : useSeries ? String((series.at(-1) as number) + step * distance) : cellInput(template);
          writeAt(source.r1 + offset, column, template, input);
        } else {
          const templateIndex = along.length - 1 - ((distance - 1) % along.length);
          const template = templateAt(templateIndex);
          const columnDelta = column - (source.c1 + templateIndex);
          const input = template.formula !== undefined
            ? `=${translateFormula(template.formula, 0, columnDelta)}`
            : useSeries ? String((series[0] as number) - step * distance) : cellInput(template);
          writeAt(source.r1 + offset, column, template, input);
        }
      }
    }
  }
  return { ...sheet, cells };
}

/** Finds the contiguous data block around a cell (for sort/filter without a selection). */
export function dataBlockAround(sheet: Worksheet, row: number, column: number): { r1: number; c1: number; r2: number; c2: number } {
  const has = (r: number, c: number): boolean => sheet.cells[addressFromIndexes(r, c)] !== undefined;
  if (!has(row, column)) return { r1: row, c1: column, r2: row, c2: column };
  let r1 = row;
  let r2 = row;
  let c1 = column;
  let c2 = column;
  const rowHasData = (r: number): boolean => {
    for (let c = c1; c <= c2; c += 1) if (has(r, c)) return true;
    return false;
  };
  const columnHasData = (c: number): boolean => {
    for (let r = r1; r <= r2; r += 1) if (has(r, c)) return true;
    return false;
  };
  while (r1 > 0 && rowHasData(r1 - 1)) r1 -= 1;
  while (r2 < sheet.rowCount - 1 && rowHasData(r2 + 1)) r2 += 1;
  while (c1 > 0 && columnHasData(c1 - 1)) c1 -= 1;
  while (c2 < sheet.columnCount - 1 && columnHasData(c2 + 1)) c2 += 1;
  return { r1, c1, r2, c2 };
}

export function lastUsedCell(sheet: Worksheet): { row: number; column: number } {
  let maxRow = 0;
  let maxColumn = 0;
  for (const address of Object.keys(sheet.cells)) {
    const parsed = parseAddress(address);
    if (!parsed) continue;
    maxRow = Math.max(maxRow, parsed.row);
    maxColumn = Math.max(maxColumn, parsed.column);
  }
  return { row: maxRow, column: maxColumn };
}

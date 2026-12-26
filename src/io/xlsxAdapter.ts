import type ExcelJS from "exceljs";
import { addressFromIndexes, parseRange } from "../model/address";
import { recalculateWorkbook } from "../formula/dependencyGraph";
import { createSheet, type CellRecord, type CellStyle, type CellValue, type Workbook } from "../model/types";

function colorHex(color: Partial<ExcelJS.Color> | undefined): string | undefined {
  if (!color?.argb) return undefined;
  const hex = color.argb.length === 8 ? color.argb.slice(2) : color.argb;
  return `#${hex}`;
}

function styleFromExcel(cell: ExcelJS.Cell): CellStyle | undefined {
  const style: CellStyle = {};
  if (cell.font?.bold) style.bold = true;
  if (cell.font?.italic) style.italic = true;
  if (cell.font?.underline) style.underline = true;
  if (cell.font?.strike) style.strike = true;
  if (cell.font?.size) style.fontSize = cell.font.size;
  if (cell.font?.name) style.fontFamily = cell.font.name;
  const color = colorHex(cell.font?.color);
  if (color) style.color = color;
  const fill = cell.fill && "fgColor" in cell.fill ? colorHex(cell.fill.fgColor) : undefined;
  if (fill) style.fill = fill;
  if (cell.alignment?.horizontal === "left" || cell.alignment?.horizontal === "center" || cell.alignment?.horizontal === "right") {
    style.align = cell.alignment.horizontal;
  }
  if (cell.alignment?.vertical === "top" || cell.alignment?.vertical === "middle" || cell.alignment?.vertical === "bottom") style.vAlign = cell.alignment.vertical;
  if (cell.alignment?.wrapText) style.wrap = true;
  const border: NonNullable<CellStyle["border"]> = {};
  for (const side of ["top", "bottom", "left", "right"] as const) {
    const value = cell.border?.[side];
    if (value?.style === "thin" || value?.style === "medium" || value?.style === "thick") border[side] = { style: value.style, ...(colorHex(value.color) ? { color: colorHex(value.color) } : {}) };
  }
  if (Object.keys(border).length) style.border = border;
  if (cell.numFmt) style.numFmt = cell.numFmt;
  return Object.keys(style).length ? style : undefined;
}

function dateToSerial(date: Date): number {
  return (date.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
}

function readValue(cell: ExcelJS.Cell): { value: CellValue; formula?: string } {
  const value = cell.value;
  if (cell.formula) {
    const result = cell.result;
    return { formula: cell.formula, value: result instanceof Date ? dateToSerial(result) : (typeof result === "string" || typeof result === "number" || typeof result === "boolean" ? result : null) };
  }
  if (value instanceof Date) return { value: dateToSerial(value) };
  if (value && typeof value === "object") {
    if ("formula" in value && typeof value.formula === "string") {
      const result = "result" in value ? value.result : null;
      return { formula: value.formula, value: result instanceof Date ? result.toISOString() : (typeof result === "string" || typeof result === "number" || typeof result === "boolean" ? result : null) };
    }
    if ("sharedFormula" in value && typeof value.sharedFormula === "string") {
      return { formula: value.sharedFormula, value: null };
    }
    if ("text" in value && typeof value.text === "string") return { value: value.text };
    if ("error" in value && typeof value.error === "string") return { value: value.error };
    return { value: null };
  }
  return { value: typeof value === "string" || typeof value === "number" || typeof value === "boolean" ? value : null };
}

export async function importXlsx(buffer: ArrayBuffer): Promise<Workbook> {
  const { default: ExcelJSRuntime } = await import("exceljs");
  const source = new ExcelJSRuntime.Workbook();
  await source.xlsx.load(buffer);
  const sheets = source.worksheets.map((worksheet) => {
    const sheet = createSheet(worksheet.name, `sheet-${worksheet.id}`);
    sheet.rowCount = Math.max(1000, worksheet.rowCount);
    sheet.columnCount = Math.max(100, worksheet.columnCount);
    sheet.merges = [...(worksheet.model.merges ?? [])];
    const frozen = (worksheet.views ?? []).find((view) => view.state === "frozen");
    if (frozen?.state === "frozen") {
      sheet.frozenRows = frozen.ySplit ?? 0;
      sheet.frozenColumns = frozen.xSplit ?? 0;
    }
    const filter = worksheet.autoFilter;
    if (filter) {
      const filterRange = typeof filter === "string"
        ? parseRange(filter)
        : typeof filter.from === "string" && typeof filter.to === "string"
          ? parseRange(`${filter.from}:${filter.to}`)
          : null;
      if (filterRange) {
        const range = { r1: filterRange.start.row, c1: filterRange.start.column, r2: filterRange.end.row, c2: filterRange.end.column };
        const hidden: number[] = [];
        worksheet.eachRow({ includeEmpty: true }, (row, rowNumber) => { if (row.hidden) hidden.push(rowNumber - 1); });
        sheet.autoFilter = { range, criteria: {}, hidden };
      }
    }
    if (worksheet.properties.tabColor) sheet.tabColor = colorHex(worksheet.properties.tabColor);
    (worksheet.columns ?? []).forEach((column, index) => {
      if (column.width) sheet.columnWidths[index] = Math.max(48, column.width * 7 + 12);
    });
    worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (row.height) sheet.rowHeights[rowNumber - 1] = row.height * 1.33;
      row.eachCell({ includeEmpty: false }, (cell, columnNumber) => {
        const address = addressFromIndexes(rowNumber - 1, columnNumber - 1);
        const parsed = readValue(cell);
        const record: CellRecord = { value: parsed.value };
        if (parsed.formula !== undefined) record.formula = parsed.formula.replace(/^=/, "");
        const style = styleFromExcel(cell);
        if (style) record.style = style;
        sheet.cells[address] = record;
      });
    });
    return sheet;
  });
  const selected = sheets[0];
  return recalculateWorkbook({ name: source.title || "Book1", sheets: sheets.length ? sheets : [createSheet("Sheet1")], activeSheetId: selected?.id ?? "sheet-1" });
}

function excelColor(color: string | undefined): { argb: string } | undefined {
  if (!color) return undefined;
  const hex = color.replace(/^#/, "").toUpperCase();
  return { argb: hex.length === 6 ? `FF${hex}` : hex };
}

export async function exportXlsx(source: Workbook): Promise<Blob> {
  const { default: ExcelJSRuntime } = await import("exceljs");
  const workbook = new ExcelJSRuntime.Workbook();
  workbook.creator = "Excel Clone";
  workbook.title = source.name || "Workbook";
  workbook.calcProperties.fullCalcOnLoad = true;
  for (const sourceSheet of source.sheets) {
    const worksheet = workbook.addWorksheet(sourceSheet.name.slice(0, 31) || "Sheet");
    for (const [index, width] of Object.entries(sourceSheet.columnWidths)) {
      worksheet.getColumn(Number(index) + 1).width = Math.max(4, (width - 12) / 7);
    }
    for (const [index, height] of Object.entries(sourceSheet.rowHeights)) {
      worksheet.getRow(Number(index) + 1).height = height / 1.33;
    }
    for (const row of sourceSheet.autoFilter?.hidden ?? []) worksheet.getRow(row + 1).hidden = true;
    if (sourceSheet.autoFilter) {
      const { r1, c1, r2, c2 } = sourceSheet.autoFilter.range;
      worksheet.autoFilter = { from: { row: r1 + 1, column: c1 + 1 }, to: { row: r2 + 1, column: c2 + 1 } };
    }
    for (const merge of sourceSheet.merges ?? []) worksheet.mergeCells(merge);
    if (sourceSheet.frozenRows || sourceSheet.frozenColumns) {
      const rows = sourceSheet.frozenRows ?? 0;
      const columns = sourceSheet.frozenColumns ?? 0;
      worksheet.views = [{ state: "frozen", ySplit: rows, xSplit: columns, topLeftCell: addressFromIndexes(rows, columns), activeCell: addressFromIndexes(rows, columns), showGridLines: true }];
    }
    if (sourceSheet.tabColor) {
      const tabColor = excelColor(sourceSheet.tabColor);
      if (tabColor) worksheet.properties.tabColor = tabColor;
    }
    for (const [address, record] of Object.entries(sourceSheet.cells)) {
      const cell = worksheet.getCell(address);
      if (record.formula !== undefined) {
        const formulaValue: ExcelJS.CellFormulaValue = { formula: record.formula };
        if (record.value !== null) formulaValue.result = record.value;
        cell.value = formulaValue;
      } else {
        cell.value = record.value;
      }
      const style = record.style;
      if (!style) continue;
      const fontColor = style.color ? excelColor(style.color) : undefined;
      cell.font = {
        ...(style.bold !== undefined ? { bold: style.bold } : {}),
        ...(style.italic !== undefined ? { italic: style.italic } : {}),
        ...(style.underline !== undefined ? { underline: style.underline } : {}),
        ...(style.strike !== undefined ? { strike: style.strike } : {}),
        ...(style.fontSize ? { size: style.fontSize } : {}),
        ...(style.fontFamily ? { name: style.fontFamily } : {}),
        ...(fontColor ? { color: fontColor } : {}),
      };
      if (style.fill) {
        const fillColor = excelColor(style.fill);
        if (fillColor) cell.fill = { type: "pattern", pattern: "solid", fgColor: fillColor };
      }
      if (style.align || style.vAlign || style.wrap) cell.alignment = { ...(style.align ? { horizontal: style.align } : {}), ...(style.vAlign ? { vertical: style.vAlign } : {}), ...(style.wrap ? { wrapText: true } : {}) };
      if (style.border) {
        cell.border = Object.fromEntries(Object.entries(style.border).filter(([, side]) => side).map(([side, value]) => [side, { style: value!.style, ...(value!.color && excelColor(value!.color) ? { color: excelColor(value!.color) } : {}) }])) as unknown as ExcelJS.Borders;
      }
      if (style.numFmt) cell.numFmt = style.numFmt;
    }
  }
  const bytes = await workbook.xlsx.writeBuffer();
  return new Blob([bytes as BlobPart], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

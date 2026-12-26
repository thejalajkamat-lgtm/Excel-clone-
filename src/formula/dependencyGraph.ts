import { evaluateFormula } from "./evaluator";
import { normalizeAddress } from "../model/address";
import type { CellValue, Workbook } from "../model/types";

type QualifiedKey = string;

export function recalculateWorkbook(workbook: Workbook): Workbook {
  const values = new Map<QualifiedKey, CellValue>();
  const formulas = new Map<QualifiedKey, { sheetName: string; address: string; source: string }>();
  const resolved = new Set<QualifiedKey>();
  for (const sheet of workbook.sheets) {
    for (const [address, cell] of Object.entries(sheet.cells)) {
      if (cell.formula !== undefined) {
        formulas.set(`${sheet.name.toLowerCase()}!${address}`, { sheetName: sheet.name, address, source: cell.formula });
      } else {
        values.set(`${sheet.name.toLowerCase()}!${address}`, cell.value);
      }
    }
  }
  const resolving: QualifiedKey[] = [];
  const lookup = (sheetName: string | null, address: string): CellValue => {
    const key = `${(sheetName ?? "").toLowerCase()}!${normalizeAddress(address)}`;
    if (formulas.has(key)) return resolve(key);
    return values.get(key) ?? null;
  };
  const resolve = (key: QualifiedKey): CellValue => {
    if (values.has(key)) return values.get(key)!;
    if (resolved.has(key)) return values.get(key) ?? "#CIRCULAR!";
    const formula = formulas.get(key);
    if (!formula) return null;
    const cycleStart = resolving.indexOf(key);
    if (cycleStart >= 0) {
      for (const cycleKey of resolving.slice(cycleStart)) {
        values.set(cycleKey, "#CIRCULAR!");
        resolved.add(cycleKey);
      }
      return "#CIRCULAR!";
    }
    resolving.push(key);
    const value = evaluateFormula(formula.source, (sheet, address) => lookup(sheet ?? formula.sheetName, address));
    resolving.pop();
    values.set(key, value);
    resolved.add(key);
    return value;
  };
  for (const key of formulas.keys()) resolve(key);
  const sheets = workbook.sheets.map((sheet) => {
    let changed = false;
    const cells = Object.fromEntries(Object.entries(sheet.cells).map(([address, cell]) => {
      if (cell.formula === undefined) return [address, cell];
      const value = values.get(`${sheet.name.toLowerCase()}!${address}`) ?? null;
      if (value === cell.value) return [address, cell];
      changed = true;
      return [address, { ...cell, value }];
    }));
    return changed ? { ...sheet, cells } : sheet;
  });
  return { ...workbook, sheets };
}

/** Recalculates a single sheet in isolation (used by import and tests). */
export function recalculateWorksheet(sheet: import("../model/types").Worksheet): import("../model/types").Worksheet {
  const workbook = recalculateWorkbook({ name: "Book", sheets: [sheet], activeSheetId: sheet.id });
  return workbook.sheets[0];
}

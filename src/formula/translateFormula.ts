import { columnToLetters, lettersToColumn, quoteSheetName } from "../model/address";

export type StructureChange =
  | { op: "insertRow"; index: number; count: number }
  | { op: "deleteRow"; index: number; count: number }
  | { op: "insertColumn"; index: number; count: number }
  | { op: "deleteColumn"; index: number; count: number };

const REF_PATTERN = /(?:('(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?(\$?)([A-Z]{1,3})(\$?)([1-9]\d*)/gi;

function maskStrings(formula: string): { masked: string; strings: string[] } {
  const strings: string[] = [];
  const masked = formula.replace(/"(?:""|[^"])*"/g, (match) => {
    strings.push(match);
    return `\u0000${strings.length - 1}\u0000`;
  });
  return { masked, strings };
}

function unmaskStrings(masked: string, strings: string[]): string {
  return masked.replace(/\u0000(\d+)\u0000/g, (_match, index: string) => strings[Number(index)]);
}

/** Shifts relative references by a delta, honoring $ locks. Keeps sheet qualifiers. */
export function translateFormula(formula: string, rowDelta: number, columnDelta: number): string {
  const { masked, strings } = maskStrings(formula);
  const translated = masked.replace(REF_PATTERN, (_match, sheet: string | undefined, columnLock: string, letters: string, rowLock: string, rowText: string) => {
    const column = lettersToColumn(letters) + (columnLock ? 0 : columnDelta);
    const row = Number(rowText) - 1 + (rowLock ? 0 : rowDelta);
    if (column < 0 || row < 0) return "#REF!";
    const prefix = sheet ? `${sheet}!` : "";
    return `${prefix}${columnLock}${columnToLetters(column)}${rowLock}${row + 1}`;
  });
  return unmaskStrings(translated, strings);
}

/** Rewrites references after a row/column insert or delete on the given sheet. */
export function adjustFormulaForStructure(formula: string, change: StructureChange, changedSheet: string): string {
  const { masked, strings } = maskStrings(formula);
  const adjusted = masked.replace(REF_PATTERN, (match, sheetRaw: string | undefined, columnLock: string, letters: string, rowLock: string, rowText: string) => {
    const sheet = sheetRaw ? sheetRaw.replace(/''/g, "'") : null;
    if (sheet && sheet !== changedSheet) return match;
    const isRowChange = change.op === "insertRow" || change.op === "deleteRow";
    let row = Number(rowText) - 1;
    let column = lettersToColumn(letters);
    if (isRowChange) {
      if (change.op === "insertRow") {
        if (row >= change.index) row += change.count;
      } else {
        if (row >= change.index + change.count) row -= change.count;
        else if (row >= change.index) return "#REF!";
      }
    } else {
      if (change.op === "insertColumn") {
        if (column >= change.index) column += change.count;
      } else {
        if (column >= change.index + change.count) column -= change.count;
        else if (column >= change.index) return "#REF!";
      }
    }
    if (column < 0 || row < 0) return "#REF!";
    const prefix = sheet ? `${quoteSheetName(sheet)}!` : "";
    return `${prefix}${columnLock}${columnToLetters(column)}${rowLock}${row + 1}`;
  });
  return unmaskStrings(adjusted, strings);
}

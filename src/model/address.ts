import type { CellAddress, CellRange } from "./types";

export function columnToLetters(column: number): string {
  let value = column + 1;
  let letters = "";
  while (value > 0) {
    value -= 1;
    letters = String.fromCharCode(65 + (value % 26)) + letters;
    value = Math.floor(value / 26);
  }
  return letters;
}

export function lettersToColumn(letters: string): number {
  let value = 0;
  for (const char of letters.toUpperCase()) {
    value = value * 26 + char.charCodeAt(0) - 64;
  }
  return value - 1;
}

export function addressFromIndexes(row: number, column: number): string {
  return `${columnToLetters(column)}${row + 1}`;
}

export function parseAddress(address: string): CellAddress | null {
  const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)$/i.exec(address.trim());
  if (!match) return null;
  return { row: Number(match[2]) - 1, column: lettersToColumn(match[1]) };
}

export function normalizeAddress(address: string): string {
  const parsed = parseAddress(address);
  return parsed ? addressFromIndexes(parsed.row, parsed.column) : address.toUpperCase();
}

export function parseRange(range: string): { start: CellAddress; end: CellAddress } | null {
  const [left, right = left] = range.split(":");
  const start = parseAddress(left);
  const end = parseAddress(right);
  return start && end ? { start, end } : null;
}

export function rangeFromBounds(r1: number, c1: number, r2: number, c2: number): string {
  return `${addressFromIndexes(Math.min(r1, r2), Math.min(c1, c2))}:${addressFromIndexes(Math.max(r1, r2), Math.max(c1, c2))}`;
}

export function boundsFromRange(range: string): CellRange | null {
  const parsed = parseRange(range);
  if (!parsed) return null;
  return {
    r1: Math.min(parsed.start.row, parsed.end.row),
    c1: Math.min(parsed.start.column, parsed.end.column),
    r2: Math.max(parsed.start.row, parsed.end.row),
    c2: Math.max(parsed.start.column, parsed.end.column),
  };
}

export function expandRange(range: string): string[] | null {
  const bounds = boundsFromRange(range);
  if (!bounds) return [];
  const { r1, c1, r2, c2 } = bounds;
  if ((r2 - r1 + 1) * (c2 - c1 + 1) > 100000) return null;
  const cells: string[] = [];
  for (let row = r1; row <= r2; row += 1) {
    for (let column = c1; column <= c2; column += 1) {
      cells.push(addressFromIndexes(row, column));
    }
  }
  return cells;
}

/** Splits "Sheet1!A1" or "'My Sheet'!A1" into sheet name and address. */
export function splitSheetRef(reference: string): { sheet: string | null; address: string } {
  const match = /^(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!(.+)$/.exec(reference);
  if (!match) return { sheet: null, address: reference };
  return { sheet: (match[1] ?? match[2]).replace(/''/g, "'"), address: match[3] };
}

export function quoteSheetName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

export function joinSheetRef(sheet: string | null, address: string): string {
  return sheet ? `${quoteSheetName(sheet)}!${address}` : address;
}

import type { CellRecord, CellValue } from "./types";

const EPOCH = Date.UTC(1899, 11, 30);

function currency(value: number, symbol: string): string {
  const formatted = new Intl.NumberFormat("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }).format(Math.abs(value));
  return `${value < 0 ? "-" : ""}${symbol}${formatted}`;
}

function commas(value: number, decimals: number): string {
  return new Intl.NumberFormat("en-US", { minimumFractionDigits: decimals, maximumFractionDigits: decimals }).format(value);
}

function dateParts(serial: number): Date {
  return new Date(EPOCH + Math.floor(serial) * 86400000);
}

function timeParts(serial: number): { hours: number; minutes: number; ampm: string } {
  const fraction = serial - Math.floor(serial);
  const totalMinutes = Math.round(fraction * 24 * 60) % (24 * 60);
  const hours24 = Math.floor(totalMinutes / 60);
  const hours = hours24 % 12 === 0 ? 12 : hours24 % 12;
  return { hours, minutes: totalMinutes % 60, ampm: hours24 < 12 ? "AM" : "PM" };
}

/** Formats a numeric value with an Excel-style format string. Used by cell rendering and TEXT(). */
export function formatCellValueNumber(value: number, format: string | undefined): string {
  switch (format) {
    case "0.00": return value.toFixed(2);
    case "0.000": return value.toFixed(3);
    case "#,##0": return commas(value, 0);
    case "#,##0.00": return commas(value, 2);
    case "$#,##0.00": return currency(value, "$");
    case "€#,##0.00": return currency(value, "€");
    case "£#,##0.00": return currency(value, "£");
    case "0%": return `${(value * 100).toFixed(0)}%`;
    case "0.00%": return `${(value * 100).toFixed(2)}%`;
    case "m/d/yy": {
      const date = dateParts(value);
      return `${date.getUTCMonth() + 1}/${date.getUTCDate()}/${String(date.getUTCFullYear()).slice(-2)}`;
    }
    case "m/d/yyyy": {
      const date = dateParts(value);
      return `${date.getUTCMonth() + 1}/${date.getUTCDate()}/${date.getUTCFullYear()}`;
    }
    case "yyyy-mm-dd": {
      const date = dateParts(value);
      return `${date.getUTCFullYear()}-${String(date.getUTCMonth() + 1).padStart(2, "0")}-${String(date.getUTCDate()).padStart(2, "0")}`;
    }
    case "h:mm AM/PM": {
      const { hours, minutes, ampm } = timeParts(value);
      return `${hours}:${String(minutes).padStart(2, "0")} ${ampm}`;
    }
    default: return String(value);
  }
}

export function formatCellValue(cell: CellRecord | undefined): string {
  if (!cell) return "";
  const value = cell.value;
  if (value === null) return "";
  if (typeof value === "string") return value;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return formatCellValueNumber(value, cell.style?.numFmt);
}

export function valueForClipboard(cell: CellRecord | undefined): CellValue {
  return cell?.value ?? null;
}

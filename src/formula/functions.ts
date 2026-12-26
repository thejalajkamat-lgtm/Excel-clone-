import type { CellValue } from "../model/types";
import { formatCellValueNumber } from "../model/formatValue";

export type FormulaOutput = CellValue | CellValue[][];
export type RangeDims = { rows: number; cols: number };

const ERRORS = ["#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#NAME!", "#NUM!", "#CIRCULAR!", "#PARSE!", "#N/A", "#NULL!"];

export function isErrorMessage(value: CellValue): boolean {
  return typeof value === "string" && ERRORS.some((error) => value.toUpperCase().startsWith(error));
}

export function flatten(value: FormulaOutput | FormulaOutput[]): CellValue[] {
  if (!Array.isArray(value)) return [value];
  return value.flat(Infinity) as CellValue[];
}

function shape(value: FormulaOutput): RangeDims | null {
  if (!Array.isArray(value)) return null;
  return { rows: value.length, cols: Array.isArray(value[0]) ? (value[0] as CellValue[]).length : 1 };
}

function toNumber(value: CellValue): number | string {
  if (value === null || value === "") return 0;
  if (typeof value === "number") return value;
  if (typeof value === "boolean") return value ? 1 : 0;
  if (isErrorMessage(value)) return value;
  const result = Number(value);
  return Number.isFinite(result) ? result : "#VALUE!";
}

function toNumbers(values: CellValue[]): number[] | string {
  const output: number[] = [];
  for (const value of values) {
    const converted = toNumber(value);
    if (typeof converted === "string") return converted;
    output.push(converted);
  }
  return output;
}

function toText(value: CellValue): string {
  if (value === null) return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (Array.isArray(value)) return "";
  return String(value);
}

function truthy(value: CellValue): boolean {
  if (typeof value === "string") return value.length > 0 && value !== "0";
  return Boolean(value);
}

function serialToDate(serial: number): Date {
  return new Date(Math.round((serial - 25569) * 86400000));
}

function dateToSerial(date: Date): number {
  return date.getTime() / 86400000 + 25569;
}

const EPOCH = Date.UTC(1899, 11, 30);
function dateFromSerial(serial: number): Date {
  return new Date(EPOCH + Math.floor(serial) * 86400000);
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/** Excel-style criteria: ">5", "<>x", "abc", wildcards * and ? on text. */
function matchesCriteria(value: CellValue, criteria: CellValue): boolean {
  const raw = toText(criteria);
  const match = /^(<=|>=|<>|=|<|>)(.*)$/.exec(raw);
  const operator = match ? match[1] : "=";
  const target = match ? match[2] : raw;
  if (operator === "<>") {
    return !matchesCriteria(value, target);
  }
  const targetNumber = Number(target);
  const targetIsNumber = target !== "" && Number.isFinite(targetNumber);
  if (targetIsNumber && (typeof value === "number" || (typeof value === "string" && value !== "" && Number.isFinite(Number(value))))) {
    const left = typeof value === "number" ? value : Number(value);
    switch (operator) {
      case ">": return left > targetNumber;
      case "<": return left < targetNumber;
      case ">=": return left >= targetNumber;
      case "<=": return left <= targetNumber;
      default: return left === targetNumber;
    }
  }
  if (operator === ">" || operator === "<" || operator === ">=" || operator === "<=") {
    const comparison = toText(value ?? "").localeCompare(target, undefined, { sensitivity: "base" });
    switch (operator) {
      case ">": return comparison > 0;
      case "<": return comparison < 0;
      case ">=": return comparison >= 0;
      default: return comparison <= 0;
    }
  }
  const pattern = escapeRegExp(target).replace(/\\\*/g, ".*").replace(/\\\?/g, ".");
  return new RegExp(`^${pattern}$`, "i").test(toText(value ?? ""));
}

function pairByCriteria(range: FormulaOutput, criteria: CellValue): number[] {
  return flatten(range).map((value, index) => (matchesCriteria(value, criteria) ? index : -1)).filter((index) => index >= 0);
}

function numericStat(values: CellValue[], pick: (numbers: number[]) => number): FormulaOutput {
  const numbers = values.filter((value) => typeof value === "number" && Number.isFinite(value)) as number[];
  if (!numbers.length) return errorsFor(values) ?? pickFallback(pick, numbers);
  return pick(numbers);
}

function errorsFor(values: CellValue[]): string | null {
  const error = values.find((value) => isErrorMessage(value));
  return error ? toText(error) : null;
}

function pickFallback(pick: (numbers: number[]) => number, numbers: number[]): FormulaOutput {
  if (pick === arrayMin) return 0;
  if (pick === arrayMax) return 0;
  return numbers.length ? pick(numbers) : "#DIV/0!";
}

function arrayMin(numbers: number[]): number { return Math.min(...numbers); }
function arrayMax(numbers: number[]): number { return Math.max(...numbers); }

function lookupRow(value: CellValue, table: CellValue[][], exact: boolean): CellValue[] | null {
  if (exact) {
    for (const row of table) {
      const candidate = row[0];
      if (toText(candidate ?? "").toLowerCase() === toText(value ?? "").toLowerCase()) return row;
    }
    return null;
  }
  let best: CellValue[] | null = null;
  for (const row of table) {
    const candidate = row[0];
    if (typeof candidate === "number" && typeof value === "number" ? candidate <= value : toText(candidate ?? "").toLowerCase() <= toText(value ?? "").toLowerCase()) {
      best = row;
    }
  }
  return best;
}

function columnOf(table: CellValue[][], index: number): CellValue[] {
  return table.map((row) => (Array.isArray(row) ? row[index] ?? null : row));
}

function findMatch(value: CellValue, values: CellValue[], matchType: number): number | string {
  const error = errorsFor(values);
  if (error) return error;
  const compare = (a: CellValue, b: CellValue): number => {
    const an = typeof a === "number" ? a : NaN;
    const bn = typeof b === "number" ? b : NaN;
    if (!Number.isNaN(an) && !Number.isNaN(bn)) return an - bn;
    return toText(a ?? "").localeCompare(toText(b ?? ""), undefined, { sensitivity: "base" });
  };
  if (matchType === 0) {
    const index = values.findIndex((item) => matchesCriteria(item, value));
    return index >= 0 ? index + 1 : "#N/A";
  }
  if (matchType > 0) {
    let best = -1;
    values.forEach((item, index) => { if (compare(item, value) <= 0) best = index; });
    return best >= 0 ? best + 1 : "#N/A";
  }
  let best = -1;
  for (let index = values.length - 1; index >= 0; index -= 1) {
    if (compare(values[index], value) >= 0) { best = index; break; }
  }
  return best >= 0 ? best + 1 : "#N/A";
}

function variance(values: CellValue[], sample: boolean): FormulaOutput {
  const numbers = (values.filter((value) => typeof value === "number") as number[]);
  const error = errorsFor(values);
  if (error) return error;
  if (numbers.length < (sample ? 2 : 1)) return "#DIV/0!";
  const mean = numbers.reduce((sum, value) => sum + value, 0) / numbers.length;
  const total = numbers.reduce((sum, value) => sum + (value - mean) ** 2, 0);
  return total / (numbers.length - (sample ? 1 : 0));
}

function pmt(rate: number, periods: number, present: number, future = 0, type = 0): number {
  if (rate === 0) return -(present + future) / periods;
  const factor = (1 + rate) ** periods;
  return -(present * factor + future) * rate / ((factor - 1) * (1 + rate * type));
}

type Implementation = (args: FormulaOutput[], dims: (index: number) => RangeDims | null) => FormulaOutput;

const FUNCTIONS: Record<string, Implementation> = {
  SUM: (args) => flatten(args).reduce<number>((sum, value) => (typeof value === "number" ? sum + value : sum), 0),
  PRODUCT: (args) => {
    const values = flatten(args).filter((value) => typeof value === "number") as number[];
    return values.length ? values.reduce((product, value) => product * value, 1) : 0;
  },
  SUMSQ: (args) => flatten(args).reduce<number>((sum, value) => (typeof value === "number" ? sum + value * value : sum), 0),
  SUMPRODUCT: (args) => {
    const arrays = args.map((arg) => flatten(arg).map((value) => (typeof value === "number" ? value : 0)));
    if (!arrays.length) return 0;
    const length = arrays[0].length;
    let total = 0;
    for (let index = 0; index < length; index += 1) {
      total += arrays.reduce((product, array) => product * (array[index] ?? 0), 1);
    }
    return total;
  },
  AVERAGE: (args) => numericStat(flatten(args), (numbers) => numbers.reduce((sum, value) => sum + value, 0) / numbers.length),
  MEDIAN: (args) => numericStat(flatten(args), (numbers) => {
    const sorted = [...numbers].sort((a, b) => a - b);
    const middle = Math.floor(sorted.length / 2);
    return sorted.length % 2 ? sorted[middle] : (sorted[middle - 1] + sorted[middle]) / 2;
  }),
  MODE: (args) => {
    const numbers = flatten(args).filter((value) => typeof value === "number") as number[];
    if (!numbers.length) return "#N/A";
    const counts = new Map<number, number>();
    let best = numbers[0];
    let bestCount = 0;
    for (const value of numbers) {
      const count = (counts.get(value) ?? 0) + 1;
      counts.set(value, count);
      if (count > bestCount) { best = value; bestCount = count; }
    }
    return best;
  },
  MIN: (args) => numericStat(flatten(args), arrayMin),
  MAX: (args) => numericStat(flatten(args), arrayMax),
  COUNT: (args) => flatten(args).filter((value) => typeof value === "number").length,
  COUNTA: (args) => flatten(args).filter((value) => value !== null && value !== "").length,
  COUNTBLANK: (args) => flatten(args).filter((value) => value === null || value === "").length,
  LARGE: (args) => {
    const numbers = (flatten(args[0]).filter((value) => typeof value === "number") as number[]).sort((a, b) => b - a);
    const k = toNumber(flatten(args[1])[0] ?? null);
    if (typeof k === "string") return k;
    return numbers[k - 1] ?? "#NUM!";
  },
  SMALL: (args) => {
    const numbers = (flatten(args[0]).filter((value) => typeof value === "number") as number[]).sort((a, b) => a - b);
    const k = toNumber(flatten(args[1])[0] ?? null);
    if (typeof k === "string") return k;
    return numbers[k - 1] ?? "#NUM!";
  },
  RANK: (args) => {
    const value = toNumber(flatten(args[0])[0] ?? null);
    const numbers = flatten(args[1]).filter((item) => typeof item === "number") as number[];
    if (typeof value === "string") return value;
    const ascending = args[2] !== undefined && truthy(flatten(args[2])[0] ?? null);
    const sorted = [...numbers].sort((a, b) => (ascending ? a - b : b - a));
    const index = sorted.indexOf(value);
    return index >= 0 ? index + 1 : "#N/A";
  },
  STDEV: (args) => { const result = variance(flatten(args), true); return typeof result === "number" ? Math.sqrt(result) : result; },
  STDEVP: (args) => { const result = variance(flatten(args), false); return typeof result === "number" ? Math.sqrt(result) : result; },
  VAR: (args) => variance(flatten(args), true),
  VARP: (args) => variance(flatten(args), false),
  SUMIF: (args) => {
    const indexes = pairByCriteria(args[0], flatten(args[1])[0] ?? null);
    const targets = flatten(args[2] ?? args[0]);
    const error = errorsFor(indexes.map((index) => targets[index]));
    if (error) return error;
    return indexes.reduce((sum, index) => sum + (typeof targets[index] === "number" ? targets[index] as number : 0), 0);
  },
  COUNTIF: (args) => pairByCriteria(args[0], flatten(args[1])[0] ?? null).length,
  AVERAGEIF: (args) => {
    const indexes = pairByCriteria(args[0], flatten(args[1])[0] ?? null);
    const targets = flatten(args[2] ?? args[0]);
    const matched = indexes.map((index) => targets[index]).filter((value) => typeof value === "number") as number[];
    if (!matched.length) return "#DIV/0!";
    return matched.reduce((sum, value) => sum + value, 0) / matched.length;
  },
  SUMIFS: (args) => {
    const targets = flatten(args[0]);
    const indexes = criteriaIndexes(args.slice(1), targets.length);
    if (typeof indexes === "string") return indexes;
    return indexes.reduce((sum, index) => sum + (typeof targets[index] === "number" ? targets[index] as number : 0), 0);
  },
  COUNTIFS: (args) => {
    const first = flatten(args[0]);
    const indexes = criteriaIndexes(args, first.length);
    if (typeof indexes === "string") return indexes;
    return indexes.length;
  },
  AVERAGEIFS: (args) => {
    const targets = flatten(args[0]);
    const indexes = criteriaIndexes(args.slice(1), targets.length);
    if (typeof indexes === "string") return indexes;
    const matched = indexes.map((index) => targets[index]).filter((value) => typeof value === "number") as number[];
    if (!matched.length) return "#DIV/0!";
    return matched.reduce((sum, value) => sum + value, 0) / matched.length;
  },
  ABS: unaryNumeric((value) => Math.abs(value)),
  SQRT: unaryNumeric((value) => (value < 0 ? "#NUM!" : Math.sqrt(value))),
  POWER: binaryNumeric((left, right) => left ** right),
  EXP: unaryNumeric((value) => Math.exp(value)),
  LN: unaryNumeric((value) => (value <= 0 ? "#NUM!" : Math.log(value))),
  LOG: (args) => {
    const value = toNumber(flatten(args[0])[0] ?? null);
    const base = args[1] !== undefined ? toNumber(flatten(args[1])[0] ?? null) : 10;
    if (typeof value === "string") return value;
    if (typeof base === "string") return base;
    if (value <= 0 || base <= 0 || base === 1) return "#NUM!";
    return Math.log(value) / Math.log(base);
  },
  LOG10: unaryNumeric((value) => (value <= 0 ? "#NUM!" : Math.log10(value))),
  MOD: binaryNumeric((left, right) => (right === 0 ? "#DIV/0!" : ((left % right) + right) % right)),
  QUOTIENT: binaryNumeric((left, right) => (right === 0 ? "#DIV/0!" : Math.trunc(left / right))),
  INT: unaryNumeric((value) => Math.floor(value)),
  TRUNC: (args) => {
    const value = toNumber(flatten(args[0])[0] ?? null);
    const digits = args[1] !== undefined ? toNumber(flatten(args[1])[0] ?? null) : 0;
    if (typeof value === "string") return value;
    if (typeof digits === "string") return digits;
    const factor = 10 ** digits;
    return Math.trunc(value * factor) / factor;
  },
  ROUND: roundNumeric(Math.round),
  ROUNDUP: roundNumeric((value) => (value >= 0 ? Math.ceil(value) : Math.floor(value))),
  ROUNDDOWN: roundNumeric((value) => (value >= 0 ? Math.floor(value) : Math.ceil(value))),
  CEILING: (args) => {
    const value = toNumber(flatten(args[0])[0] ?? null);
    const significance = args[1] !== undefined ? toNumber(flatten(args[1])[0] ?? null) : 1;
    if (typeof value === "string") return value;
    if (typeof significance === "string") return significance;
    if (significance === 0) return 0;
    return Math.ceil(value / significance) * significance;
  },
  FLOOR: (args) => {
    const value = toNumber(flatten(args[0])[0] ?? null);
    const significance = args[1] !== undefined ? toNumber(flatten(args[1])[0] ?? null) : 1;
    if (typeof value === "string") return value;
    if (typeof significance === "string") return significance;
    if (significance === 0) return "#DIV/0!";
    return Math.floor(value / significance) * significance;
  },
  EVEN: unaryNumeric((value) => (value >= 0 ? Math.ceil(value / 2) * 2 : Math.floor(value / 2) * 2)),
  ODD: unaryNumeric((value) => {
    const result = value >= 0 ? Math.ceil((value - 1) / 2) * 2 + 1 : Math.floor((value + 1) / 2) * 2 - 1;
    return result === 0 ? 1 : result;
  }),
  SIGN: unaryNumeric((value) => Math.sign(value)),
  DEGREES: unaryNumeric((value) => (value * 180) / Math.PI),
  RADIANS: unaryNumeric((value) => (value * Math.PI) / 180),
  PI: () => Math.PI,
  RAND: () => Math.random(),
  RANDBETWEEN: (args) => {
    const low = toNumber(flatten(args[0])[0] ?? null);
    const high = toNumber(flatten(args[1])[0] ?? null);
    if (typeof low === "string") return low;
    if (typeof high === "string") return high;
    return Math.floor(Math.random() * (high - low + 1)) + low;
  },
  GCD: (args) => {
    const numbers = toNumbers(flatten(args).filter((value) => value !== null && value !== ""));
    if (typeof numbers === "string") return numbers;
    const gcd = (a: number, b: number): number => (b === 0 ? a : gcd(b, a % b));
    return numbers.reduce((current, value) => gcd(Math.round(current), Math.round(value)), 0);
  },
  LCM: (args) => {
    const numbers = toNumbers(flatten(args).filter((value) => value !== null && value !== ""));
    if (typeof numbers === "string") return numbers;
    const gcd = (a: number, b: number): number => (b === 0 ? a : gcd(b, a % b));
    return numbers.reduce((current, value) => Math.abs(Math.round(current) * Math.round(value)) / gcd(Math.round(current), Math.round(value)), 1);
  },
  AND: (args) => flatten(args).every((value) => truthy(value)),
  OR: (args) => flatten(args).some((value) => truthy(value)),
  XOR: (args) => flatten(args).filter((value) => truthy(value)).length % 2 === 1,
  NOT: (args) => !truthy(flatten(args)[0] ?? null),
  IFS: (args) => {
    for (let index = 0; index + 1 < args.length; index += 2) {
      if (truthy(flatten(args[index])[0] ?? null)) return flatten(args[index + 1])[0] ?? null;
    }
    return "#N/A";
  },
  SWITCH: (args) => {
    const value = flatten(args[0])[0] ?? null;
    for (let index = 1; index + 1 < args.length; index += 2) {
      if (matchesCriteria(value, flatten(args[index])[0] ?? null)) return flatten(args[index + 1])[0] ?? null;
    }
    return args.length % 2 === 0 ? flatten(args.at(-1) ?? null)[0] ?? null : "#N/A";
  },
  IFERROR: (args) => (isErrorMessage(flatten(args[0])[0] ?? null) ? flatten(args[1] ?? [null])[0] ?? null : flatten(args[0])[0] ?? null),
  IFNA: (args) => (toText(flatten(args[0])[0] ?? null) === "#N/A" ? flatten(args[1] ?? [null])[0] ?? null : flatten(args[0])[0] ?? null),
  NA: () => "#N/A",
  ISNUMBER: (args) => typeof flatten(args[0])[0] === "number",
  ISTEXT: (args) => typeof flatten(args[0])[0] === "string" && !isErrorMessage(flatten(args[0])[0] ?? null),
  ISBLANK: (args) => { const value = flatten(args[0])[0]; return value === null || value === ""; },
  ISERROR: (args) => isErrorMessage(flatten(args[0])[0] ?? null),
  ISLOGICAL: (args) => typeof flatten(args[0])[0] === "boolean",
  N: (args) => { const value = flatten(args[0])[0] ?? null; return typeof value === "number" ? value : 0; },
  T: (args) => { const value = flatten(args[0])[0] ?? null; return typeof value === "string" ? value : ""; },
  LEN: (args) => toText(flatten(args[0])[0] ?? null).length,
  LEFT: (args) => {
    const text = toText(flatten(args[0])[0] ?? null);
    const count = args[1] !== undefined ? toNumber(flatten(args[1])[0] ?? null) : 1;
    if (typeof count === "string") return count;
    return text.slice(0, count);
  },
  RIGHT: (args) => {
    const text = toText(flatten(args[0])[0] ?? null);
    const count = args[1] !== undefined ? toNumber(flatten(args[1])[0] ?? null) : 1;
    if (typeof count === "string") return count;
    return count <= 0 ? "" : text.slice(-count);
  },
  MID: (args) => {
    const text = toText(flatten(args[0])[0] ?? null);
    const start = toNumber(flatten(args[1])[0] ?? null);
    const length = toNumber(flatten(args[2])[0] ?? null);
    if (typeof start === "string") return start;
    if (typeof length === "string") return length;
    return text.slice(Math.max(0, start - 1), Math.max(0, start - 1) + Math.max(0, length));
  },
  LOWER: (args) => toText(flatten(args[0])[0] ?? null).toLowerCase(),
  UPPER: (args) => toText(flatten(args[0])[0] ?? null).toUpperCase(),
  PROPER: (args) => toText(flatten(args[0])[0] ?? null).replace(/\w\S*/g, (word) => word[0].toUpperCase() + word.slice(1).toLowerCase()),
  TRIM: (args) => toText(flatten(args[0])[0] ?? null).trim().replace(/\s+/g, " "),
  SUBSTITUTE: (args) => {
    const text = toText(flatten(args[0])[0] ?? null);
    const oldText = toText(flatten(args[1])[0] ?? null);
    const newText = toText(flatten(args[2])[0] ?? null);
    if (oldText === "") return text;
    if (args[3] !== undefined) {
      const instance = toNumber(flatten(args[3])[0] ?? null);
      if (typeof instance === "string") return instance;
      let seen = 0;
      return text.replace(new RegExp(escapeRegExp(oldText), "g"), (match) => {
        seen += 1;
        return seen === instance ? newText : match;
      });
    }
    return text.split(oldText).join(newText);
  },
  REPLACE: (args) => {
    const text = toText(flatten(args[0])[0] ?? null);
    const start = toNumber(flatten(args[1])[0] ?? null);
    const length = toNumber(flatten(args[2])[0] ?? null);
    const newText = toText(flatten(args[3])[0] ?? null);
    if (typeof start === "string") return start;
    if (typeof length === "string") return length;
    return text.slice(0, Math.max(0, start - 1)) + newText + text.slice(Math.max(0, start - 1) + Math.max(0, length));
  },
  FIND: (args) => {
    const needle = toText(flatten(args[0])[0] ?? null);
    const haystack = toText(flatten(args[1])[0] ?? null);
    const start = args[2] !== undefined ? toNumber(flatten(args[2])[0] ?? null) : 1;
    if (typeof start === "string") return start;
    const index = haystack.indexOf(needle, Math.max(0, start - 1));
    return index >= 0 ? index + 1 : "#VALUE!";
  },
  SEARCH: (args) => {
    const needle = escapeRegExp(toText(flatten(args[0])[0] ?? null)).replace(/\\\*/g, ".*").replace(/\\\?/g, ".");
    const haystack = toText(flatten(args[1])[0] ?? null);
    const start = args[2] !== undefined ? toNumber(flatten(args[2])[0] ?? null) : 1;
    if (typeof start === "string") return start;
    const match = new RegExp(needle, "i").exec(haystack.slice(Math.max(0, start - 1)));
    return match ? match.index + start : "#VALUE!";
  },
  REPT: (args) => {
    const text = toText(flatten(args[0])[0] ?? null);
    const count = toNumber(flatten(args[1])[0] ?? null);
    if (typeof count === "string") return count;
    return count < 0 ? "#VALUE!" : text.repeat(Math.min(10000, count));
  },
  CONCAT: (args) => flatten(args).map((value) => toText(value)).join(""),
  CONCATENATE: (args) => flatten(args).map((value) => toText(value)).join(""),
  TEXTJOIN: (args) => {
    const delimiter = toText(flatten(args[0])[0] ?? null);
    const ignoreEmpty = args[1] === undefined || truthy(flatten(args[1])[0] ?? null);
    const values = args.slice(2).flatMap((arg) => flatten(arg).map((value) => toText(value)));
    return values.filter((value) => !ignoreEmpty || value !== "").join(delimiter);
  },
  EXACT: (args) => toText(flatten(args[0])[0] ?? null) === toText(flatten(args[1])[0] ?? null),
  CHAR: (args) => {
    const code = toNumber(flatten(args[0])[0] ?? null);
    if (typeof code === "string") return code;
    return String.fromCharCode(code);
  },
  CODE: (args) => toText(flatten(args[0])[0] ?? null).charCodeAt(0) ?? "#VALUE!",
  VALUE: (args) => {
    const text = toText(flatten(args[0])[0] ?? null);
    const number = Number(text.replace(/[$,%\s]/g, "").replace(/,/g, ""));
    if (Number.isFinite(number) && text !== "") return text.includes("%") ? number / 100 : number;
    return "#VALUE!";
  },
  TEXT: (args) => {
    const value = flatten(args[0])[0] ?? null;
    const format = toText(flatten(args[1])[0] ?? null);
    if (typeof value === "number") return formatCellValueNumber(value, format);
    return toText(value);
  },
  TODAY: () => Math.floor(dateToSerial(new Date())),
  NOW: () => dateToSerial(new Date()),
  DATE: (args) => {
    const year = toNumber(flatten(args[0])[0] ?? null);
    const month = toNumber(flatten(args[1])[0] ?? null);
    const day = toNumber(flatten(args[2])[0] ?? null);
    if ([year, month, day].some((value) => typeof value === "string")) return "#VALUE!";
    return Math.floor(dateToSerial(new Date(year as number, (month as number) - 1, day as number)));
  },
  YEAR: (args) => dateFromSerial(toNumber(flatten(args[0])[0] ?? 0) as number).getUTCFullYear(),
  MONTH: (args) => dateFromSerial(toNumber(flatten(args[0])[0] ?? 0) as number).getUTCMonth() + 1,
  DAY: (args) => dateFromSerial(toNumber(flatten(args[0])[0] ?? 0) as number).getUTCDate(),
  HOUR: (args) => serialToDate(toNumber(flatten(args[0])[0] ?? 0) as number).getUTCHours(),
  MINUTE: (args) => serialToDate(toNumber(flatten(args[0])[0] ?? 0) as number).getUTCMinutes(),
  SECOND: (args) => serialToDate(toNumber(flatten(args[0])[0] ?? 0) as number).getUTCSeconds(),
  WEEKDAY: (args) => {
    const date = dateFromSerial(toNumber(flatten(args[0])[0] ?? 0) as number);
    const type = args[1] !== undefined ? toNumber(flatten(args[1])[0] ?? null) : 1;
    if (typeof type === "string") return type;
    const sunday = date.getUTCDay();
    if (type === 2) return ((sunday + 6) % 7) + 1;
    if (type === 3) return (sunday + 6) % 7;
    return sunday + 1;
  },
  DAYS: (args) => {
    const end = toNumber(flatten(args[0])[0] ?? null);
    const start = toNumber(flatten(args[1])[0] ?? null);
    if (typeof end === "string") return end;
    if (typeof start === "string") return start;
    return Math.floor(end) - Math.floor(start);
  },
  VLOOKUP: (args) => {
    const value = flatten(args[0])[0] ?? null;
    const table = args[1];
    const shaped = shape(table);
    if (!shaped) return "#VALUE!";
    const columnIndex = toNumber(flatten(args[2])[0] ?? null);
    if (typeof columnIndex === "string") return columnIndex;
    const exact = args[3] !== undefined && !truthy(flatten(args[3])[0] ?? null);
    const rows = (table as CellValue[][]).map((row) => (Array.isArray(row) ? row : [row]));
    const row = lookupRow(value, rows, exact);
    if (!row) return "#N/A";
    const result = row[columnIndex - 1] ?? null;
    return result === null || result === "" ? 0 : result;
  },
  HLOOKUP: (args) => {
    const value = flatten(args[0])[0] ?? null;
    const table = args[1];
    const shaped = shape(table);
    if (!shaped) return "#VALUE!";
    const rowIndex = toNumber(flatten(args[2])[0] ?? null);
    if (typeof rowIndex === "string") return rowIndex;
    const exact = args[3] !== undefined && !truthy(flatten(args[3])[0] ?? null);
    const rows = (table as CellValue[][]).map((row) => (Array.isArray(row) ? row : [row]));
    const transposed = columnOf(rows, 0).map((_, index) => rows.map((row) => row[index]));
    const row = lookupRow(value, transposed, exact);
    if (!row) return "#N/A";
    return row[rowIndex - 1] ?? null;
  },
  MATCH: (args) => {
    const value = flatten(args[0])[0] ?? null;
    const values = flatten(args[1]);
    const matchType = args[2] !== undefined ? toNumber(flatten(args[2])[0] ?? null) : 1;
    if (typeof matchType === "string") return matchType;
    return findMatch(value, values, matchType);
  },
  INDEX: (args) => {
    const table = args[0];
    const shaped = shape(table);
    if (!shaped) return flatten(table)[0] ?? null;
    const row = toNumber(flatten(args[1])[0] ?? null);
    if (typeof row === "string") return row;
    const column = args[2] !== undefined ? toNumber(flatten(args[2])[0] ?? null) : null;
    if (typeof column === "string") return column;
    const rows = table as CellValue[][];
    if (column === null && (shaped.rows === 1 || shaped.cols === 1)) {
      const flat = flatten(table);
      return flat[row - 1] ?? "#REF!";
    }
    const targetRow = rows[row - 1];
    if (!targetRow) return "#REF!";
    return targetRow[(column ?? 1) - 1] ?? null;
  },
  XLOOKUP: (args) => {
    const value = flatten(args[0])[0] ?? null;
    const lookup = flatten(args[1]);
    const returns = flatten(args[2]);
    const index = lookup.findIndex((item) => matchesCriteria(item, value));
    if (index >= 0) return returns[index] ?? null;
    return args[3] !== undefined ? flatten(args[3])[0] ?? null : "#N/A";
  },
  CHOOSE: (args) => {
    const index = toNumber(flatten(args[0])[0] ?? null);
    if (typeof index === "string") return index;
    return flatten(args[index] ?? [null])[0] ?? "#VALUE!";
  },
  ROWS: (_args, dims) => dims(0)?.rows ?? 1,
  COLUMNS: (_args, dims) => dims(0)?.cols ?? 1,
  ROW: () => "#N/A",
  COLUMN: () => "#N/A",
  PMT: (args) => {
    const rate = toNumber(flatten(args[0])[0] ?? null);
    const periods = toNumber(flatten(args[1])[0] ?? null);
    const present = toNumber(flatten(args[2])[0] ?? null);
    if ([rate, periods, present].some((value) => typeof value === "string")) return "#VALUE!";
    const future = args[3] !== undefined ? toNumber(flatten(args[3])[0] ?? null) : 0;
    const type = args[4] !== undefined ? toNumber(flatten(args[4])[0] ?? null) : 0;
    if ([future, type].some((value) => typeof value === "string")) return "#VALUE!";
    return pmt(rate as number, periods as number, present as number, future as number, type as number);
  },
  FV: (args) => {
    const rate = toNumber(flatten(args[0])[0] ?? null);
    const periods = toNumber(flatten(args[1])[0] ?? null);
    const payment = toNumber(flatten(args[2])[0] ?? null);
    if ([rate, periods, payment].some((value) => typeof value === "string")) return "#VALUE!";
    const present = args[3] !== undefined ? toNumber(flatten(args[3])[0] ?? null) : 0;
    const type = args[4] !== undefined ? toNumber(flatten(args[4])[0] ?? null) : 0;
    const numericRate = rate as number;
    const numericPeriods = periods as number;
    const numericPayment = payment as number;
    const numericPresent = present as number;
    const numericType = type as number;
    if (numericRate === 0) return -(numericPresent + numericPayment * numericPeriods);
    const factor = (1 + numericRate) ** numericPeriods;
    return -(numericPresent * factor + numericPayment * (factor - 1) * (1 + numericRate * numericType));
  },
  PV: (args) => {
    const rate = toNumber(flatten(args[0])[0] ?? null);
    const periods = toNumber(flatten(args[1])[0] ?? null);
    const payment = toNumber(flatten(args[2])[0] ?? null);
    if ([rate, periods, payment].some((value) => typeof value === "string")) return "#VALUE!";
    if (rate === 0) return -payment * (periods as number);
    const factor = (1 + (rate as number)) ** (periods as number);
    return -payment * ((factor - 1) / ((rate as number) * factor));
  },
  NPV: (args) => {
    const rate = toNumber(flatten(args[0])[0] ?? null);
    if (typeof rate === "string") return rate;
    const values = args.slice(1).flatMap((arg) => flatten(arg)).filter((value) => typeof value === "number") as number[];
    return values.reduce((sum, value, index) => sum + value / (1 + rate) ** (index + 1), 0);
  },
};

function unaryNumeric(apply: (value: number) => number | string): Implementation {
  return (args) => {
    const value = toNumber(flatten(args[0])[0] ?? null);
    if (typeof value === "string") return value;
    return apply(value);
  };
}

function binaryNumeric(apply: (left: number, right: number) => number | string): Implementation {
  return (args) => {
    const left = toNumber(flatten(args[0])[0] ?? null);
    const right = toNumber(flatten(args[1])[0] ?? null);
    if (typeof left === "string") return left;
    if (typeof right === "string") return right;
    return apply(left, right);
  };
}

function roundNumeric(round: (value: number) => number): Implementation {
  return (args) => {
    const value = toNumber(flatten(args[0])[0] ?? null);
    const digits = args[1] !== undefined ? toNumber(flatten(args[1])[0] ?? null) : 0;
    if (typeof value === "string") return value;
    if (typeof digits === "string") return digits;
    const factor = 10 ** digits;
    return round(value * factor) / factor;
  };
}

/** For *IFS pairs: args are (range, criteria, range, criteria...). Returns matching flat indexes. */
function criteriaIndexes(pairs: FormulaOutput[], targetLength: number): number[] | string {
  const matches: number[][] = [];
  for (let index = 0; index + 1 < pairs.length; index += 2) {
    const range = flatten(pairs[index]);
    const criteria = flatten(pairs[index + 1])[0] ?? null;
    if (range.length !== targetLength && targetLength !== 0) return "#VALUE!";
    matches.push(range.map((value, position) => (matchesCriteria(value, criteria) ? position : -1)).filter((position) => position >= 0));
  }
  if (!matches.length) return [];
  const [first, ...rest] = matches;
  return first.filter((index) => rest.every((match) => match.includes(index)));
}

/** Returns null when the function name is unknown so the evaluator can yield #NAME?. */
export function callFunction(name: string, args: FormulaOutput[], dims: (index: number) => RangeDims | null): FormulaOutput | null {
  const implementation = FUNCTIONS[name];
  if (!implementation) return null;
  try {
    return implementation(args, dims);
  } catch {
    return "#VALUE!";
  }
}

export const FUNCTION_NAMES = Object.keys(FUNCTIONS).concat(["IF"]);

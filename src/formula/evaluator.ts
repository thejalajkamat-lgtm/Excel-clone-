import { addressFromIndexes, boundsFromRange, expandRange, normalizeAddress } from "../model/address";
import type { CellValue } from "../model/types";
import { parseFormula, type FormulaNode } from "./parser";
import { callFunction, flatten, isErrorMessage, type FormulaOutput, type RangeDims } from "./functions";

export type CellLookup = (sheet: string | null, address: string) => CellValue;
export type { FormulaOutput };
export { isErrorMessage };

function evaluateNode(node: FormulaNode, lookup: CellLookup): FormulaOutput {
  if (node.kind === "literal") return node.value;
  if (node.kind === "reference") return lookup(node.sheet ?? null, normalizeAddress(node.address));
  if (node.kind === "range") {
    const bounds = boundsFromRange(`${node.start}:${node.end}`);
    if (!bounds || (bounds.r2 - bounds.r1 + 1) * (bounds.c2 - bounds.c1 + 1) > 100000) return "#NUM!";
    const rows: CellValue[][] = [];
    for (let row = bounds.r1; row <= bounds.r2; row += 1) {
      const line: CellValue[] = [];
      for (let column = bounds.c1; column <= bounds.c2; column += 1) {
        line.push(lookup(node.sheet ?? null, addressFromIndexes(row, column)));
      }
      rows.push(line);
    }
    return rows;
  }
  if (node.kind === "unary") {
    const value = evaluateNode(node.value, lookup);
    const flat = flatten(value)[0] ?? null;
    const numeric = toNumeric(flat);
    if (typeof numeric === "string") return numeric;
    return node.operator === "-" ? -numeric : numeric;
  }
  if (node.kind === "call") {
    if (node.name === "IF") {
      if (node.args.length < 2 || node.args.length > 3) return "#VALUE!";
      const condition = flatten(evaluateNode(node.args[0], lookup))[0] ?? null;
      return truthy(condition) ? asValue(evaluateNode(node.args[1], lookup)) : (node.args[2] ? asValue(evaluateNode(node.args[2], lookup)) : false);
    }
    const args = node.args.map((arg) => evaluateNode(arg, lookup));
    const dims = (index: number): RangeDims | null => {
      const arg = args[index];
      if (!Array.isArray(arg)) return null;
      return { rows: arg.length, cols: Array.isArray(arg[0]) ? (arg[0] as CellValue[]).length : 1 };
    };
    const result = callFunction(node.name, args, dims);
    if (result === null) return "#NAME?";
    if (Array.isArray(result) && result.length === 1 && Array.isArray(result[0]) && (result[0] as CellValue[]).length === 1) {
      return (result[0] as CellValue[])[0];
    }
    if (Array.isArray(result)) {
      const flat = flatten(result);
      if (flat.length === 1) return flat[0];
    }
    return result;
  }
  const leftValue = evaluateNode(node.left, lookup);
  const rightValue = evaluateNode(node.right, lookup);
  const left = flatten(leftValue)[0] ?? null;
  const right = flatten(rightValue)[0] ?? null;
  if (isErrorMessage(left)) return left;
  if (isErrorMessage(right)) return right;
  if (node.operator === "&") return `${left ?? ""}${right ?? ""}`;
  if (["=", "<>", "<", ">", "<=", ">="].includes(node.operator)) {
    const leftNumber = typeof left === "number";
    const rightNumber = typeof right === "number";
    const comparison = leftNumber && rightNumber
      ? Math.sign(left - (right as number))
      : Math.sign(String(left ?? "").localeCompare(String(right ?? ""), undefined, { sensitivity: "base" }));
    switch (node.operator) {
      case "=": return comparison === 0;
      case "<>": return comparison !== 0;
      case "<": return comparison < 0;
      case ">": return comparison > 0;
      case "<=": return comparison <= 0;
      default: return comparison >= 0;
    }
  }
  const leftNumeric = toNumeric(left);
  const rightNumeric = toNumeric(right);
  if (typeof leftNumeric === "string") return leftNumeric;
  if (typeof rightNumeric === "string") return rightNumeric;
  switch (node.operator) {
    case "+": return leftNumeric + rightNumeric;
    case "-": return leftNumeric - rightNumeric;
    case "*": return leftNumeric * rightNumeric;
    case "/": return rightNumeric === 0 ? "#DIV/0!" : leftNumeric / rightNumeric;
    case "^": return leftNumeric ** rightNumeric;
    default: return "#VALUE!";
  }
}

function asValue(output: FormulaOutput): CellValue {
  if (Array.isArray(output)) {
    const flat = flatten(output);
    return flat[0] ?? null;
  }
  return output;
}

function toNumeric(value: CellValue): number | string {
  if (value === null || value === "") return 0;
  if (typeof value === "number") return value;
  if (typeof value === "boolean") return value ? 1 : 0;
  if (isErrorMessage(value)) return value;
  const result = Number(value);
  return Number.isFinite(result) ? result : "#VALUE!";
}

function truthy(value: CellValue): boolean {
  if (typeof value === "string") return value.length > 0 && value !== "0";
  return Boolean(value);
}

export function evaluateFormula(source: string, lookup: CellLookup): CellValue {
  try {
    return asValue(evaluateNode(parseFormula(source), lookup));
  } catch {
    return "#PARSE!";
  }
}

export function formulaDependencies(source: string): string[] {
  const dependencies = new Set<string>();
  const visit = (node: FormulaNode): void => {
    if (node.kind === "reference") {
      dependencies.add(node.sheet ? `${node.sheet}!${normalizeAddress(node.address)}` : normalizeAddress(node.address));
    } else if (node.kind === "range") {
      expandRange(`${node.start}:${node.end}`)?.forEach((address) => {
        dependencies.add(node.sheet ? `${node.sheet}!${address}` : address);
      });
    } else if (node.kind === "unary") visit(node.value);
    else if (node.kind === "binary") { visit(node.left); visit(node.right); }
    else if (node.kind === "call") node.args.forEach(visit);
  };
  try { visit(parseFormula(source)); } catch { return []; }
  return [...dependencies];
}

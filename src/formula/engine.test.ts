import { describe, expect, it } from "vitest";
import { evaluateFormula, formulaDependencies } from "./evaluator";
import { recalculateWorkbook } from "./dependencyGraph";
import { adjustFormulaForStructure } from "./translateFormula";
import { createSheet, type Workbook } from "../model/types";
import { setCellInput } from "../model/workbookActions";
import { fillRange } from "../model/workbookActions";

const lookup = (values: Record<string, string>) => (_sheet: string | null, address: string) => {
  const input = values[address];
  if (input === undefined) return null;
  if (input.startsWith("=")) return null;
  if (/^-?\d+(\.\d+)?$/.test(input)) return Number(input);
  if (/^(true|false)$/i.test(input)) return input.toLowerCase() === "true";
  return input;
};

describe("extended engine", () => {
  it("evaluates the new function library", () => {
    const values = { A1: "10", A2: "20", A3: "30", B1: "apple", B2: "banana", B3: "apricot" };
    const l = lookup(values);
    expect(evaluateFormula("COUNTIF(A1:A3,\">15\")", l)).toBe(2);
    expect(evaluateFormula("SUMIF(A1:A3,\">15\")", l)).toBe(50);
    expect(evaluateFormula("VLOOKUP(\"banana\",B1:B3,1,FALSE)", l)).toBe("banana");
    expect(evaluateFormula("ROUND(2.678,2)", l)).toBe(2.68);
    expect(evaluateFormula("CONCAT(\"a\",1,TRUE)", l)).toBe("a1TRUE");
    expect(evaluateFormula("IFERROR(1/0,\"oops\")", l)).toBe("oops");
    expect(evaluateFormula("IF(AND(A1>5,A2>15),\"yes\",\"no\")", l)).toBe("yes");
    expect(evaluateFormula("LEFT(\"gridline\",4)", l)).toBe("grid");
    expect(evaluateFormula("MEDIAN(A1:A3)", l)).toBe(20);
    expect(evaluateFormula("ABS(-3)+SQRT(16)", l)).toBe(7);
  });

  it("tracks cross-sheet references in dependencies and recalculation", () => {
    const data = createSheet("Data", "s1");
    data.cells["A1"] = { value: 7 };
    const report = createSheet("Report", "s2");
    report.cells["B1"] = { value: "", formula: "Data!A1*2" };
    const workbook: Workbook = { name: "Book", sheets: [data, report], activeSheetId: "s2" };
    expect(formulaDependencies("Data!A1*2")).toContain("Data!A1");
    const recalculated = recalculateWorkbook(workbook);
    expect(recalculated.sheets[1].cells["B1"].value).toBe(14);
  });

  it("rewrites references when rows and columns are inserted or deleted", () => {
    expect(adjustFormulaForStructure("A5+B2", { op: "insertRow", index: 2, count: 3 }, "Sheet1")).toBe("A8+B2");
    expect(adjustFormulaForStructure("A5+B2", { op: "deleteRow", index: 1, count: 1 }, "Sheet1")).toBe("A4+#REF!");
    expect(adjustFormulaForStructure("C1+$B$2", { op: "insertColumn", index: 1, count: 2 }, "Sheet1")).toBe("E1+$D$2");
    expect(adjustFormulaForStructure("Other!A5", { op: "insertRow", index: 2, count: 3 }, "Sheet1")).toBe("Other!A5");
    expect(adjustFormulaForStructure("Other!A5", { op: "insertRow", index: 2, count: 3 }, "Other")).toBe("Other!A8");
  });

  it("fills a linear series down from two numeric cells", () => {
    let sheet = createSheet("Fill", "f");
    sheet = setCellInput(sheet, "A1", "1");
    sheet = setCellInput(sheet, "A2", "3");
    sheet = fillRange(sheet, { r1: 0, c1: 0, r2: 1, c2: 0 }, { r1: 2, c1: 0, r2: 4, c2: 0 });
    expect(sheet.cells["A3"].value).toBe(5);
    expect(sheet.cells["A4"].value).toBe(7);
    expect(sheet.cells["A5"].value).toBe(9);
  });
});

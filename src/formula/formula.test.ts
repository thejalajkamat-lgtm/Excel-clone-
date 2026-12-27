import { describe, expect, it } from "vitest";
import { setCellInput } from "../model/workbookActions";
import { createSheet } from "../model/types";
import { evaluateFormula } from "./evaluator";
import { translateFormula } from "./translateFormula";

describe("formula engine", () => {
  it("evaluates arithmetic, references, ranges, functions, and absolute references", () => {
    const sheet = createSheet("Calc", "calc");
    let populated = sheet;
    populated = setCellInput(populated, "A1", "2");
    populated = setCellInput(populated, "A2", "4");
    populated = setCellInput(populated, "A3", "6");
    const lookup = (_sheet: string | null, address: string) => populated.cells[address]?.value ?? null;
    expect(evaluateFormula("SUM(A1:A3)", lookup)).toBe(12);
    expect(evaluateFormula("AVERAGE(A1:A3)", lookup)).toBe(4);
    expect(evaluateFormula("MIN(A1:A3)", lookup)).toBe(2);
    expect(evaluateFormula("MAX(A1:A3)", lookup)).toBe(6);
    expect(evaluateFormula("COUNT(A1:A3)", lookup)).toBe(3);
    expect(evaluateFormula('IF(A1<3,"yes","no")', lookup)).toBe("yes");
    expect(evaluateFormula("$A1+2^3", lookup)).toBe(10);
  });

  it("recalculates dependents and reports circular references", () => {
    let sheet = createSheet("Calc", "calc");
    sheet = setCellInput(sheet, "A1", "2");
    sheet = setCellInput(sheet, "B1", "=A1*3");
    expect(sheet.cells.B1.value).toBe(6);
    sheet = setCellInput(sheet, "A1", "5");
    expect(sheet.cells.B1.value).toBe(15);
    sheet = setCellInput(sheet, "C1", "=D1+1");
    sheet = setCellInput(sheet, "D1", "=C1+1");
    expect(sheet.cells.C1.value).toBe("#CIRCULAR!");
    expect(sheet.cells.D1.value).toBe("#CIRCULAR!");
  });

  it("applies SUM and AVERAGE formulas in cells and recalculates them after edits", () => {
    let sheet = createSheet("Calc", "calc");
    sheet = setCellInput(sheet, "A1", "10");
    sheet = setCellInput(sheet, "A2", "20");
    sheet = setCellInput(sheet, "A3", "30");
    sheet = setCellInput(sheet, "B1", "=SUM(A1:A3)");
    sheet = setCellInput(sheet, "B2", "=AVERAGE(A1:A3)");
    expect(sheet.cells.B1.value).toBe(60);
    expect(sheet.cells.B2.value).toBe(20);
    sheet = setCellInput(sheet, "A3", "60");
    expect(sheet.cells.B1.value).toBe(90);
    expect(sheet.cells.B2.value).toBe(30);
  });

  it("translates relative references while keeping absolute references fixed", () => {
    expect(translateFormula("A1+$B$2+C$3+$D4", 2, 1)).toBe("B3+$B$2+D$3+$D6");
    expect(translateFormula('IF(A1="A1",1,0)', 1, 0)).toBe('IF(A2="A1",1,0)');
  });
});

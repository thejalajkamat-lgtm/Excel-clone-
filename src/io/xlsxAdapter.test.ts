import { readFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { importXlsx, exportXlsx } from "./xlsxAdapter";
import { createSheet, type Workbook } from "../model/types";
import { setCellInput, updateCellStyle } from "../model/workbookActions";

function bufferToArrayBuffer(buffer: Buffer): ArrayBuffer {
  return buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength) as ArrayBuffer;
}

describe("XLSX adapter", () => {
  it("round-trips sheets, formulas, values, and formatting", async () => {
    let first = createSheet("Sheet1", "sheet-1");
    first = setCellInput(first, "A1", "4");
    first = setCellInput(first, "A2", "6");
    first = setCellInput(first, "B1", "=SUM(A1:A2)");
    first = updateCellStyle(first, "B1", { bold: true, align: "center", numFmt: "0.00", fill: "#dcefe5" });
    let second = createSheet("Sheet2", "sheet-2");
    second = setCellInput(second, "C3", "hello");
    const source: Workbook = { name: "Book1", sheets: [first, second], activeSheetId: first.id };
    const exported = await exportXlsx(source);
    const imported = await importXlsx(await exported.arrayBuffer());
    expect(imported.sheets.map((sheet) => sheet.name)).toEqual(["Sheet1", "Sheet2"]);
    expect(imported.sheets[0].cells.B1.formula).toBe("SUM(A1:A2)");
    expect(imported.sheets[0].cells.B1.value).toBe(10);
    expect(imported.sheets[0].cells.B1.style).toMatchObject({ bold: true, align: "center", numFmt: "0.00", fill: "#DCEFE5" });
    expect(imported.sheets[1].cells.C3.value).toBe("hello");
  }, 20000);

  it.skipIf(!process.env.SAMPLE_XLSX)("imports and exports the supplied workbook fixture", async () => {
    const bytes = await readFile(process.env.SAMPLE_XLSX!);
    const imported = await importXlsx(bufferToArrayBuffer(bytes));
    expect(imported.sheets).toHaveLength(6);
    expect(imported.sheets[0].name).toBe("Sheet1");
    const formulaCount = Object.values(imported.sheets[0].cells).filter((cell) => cell.formula !== undefined).length;
    expect(formulaCount).toBe(55);
    expect(imported.sheets[0].cells.F3.formula).toBe("B3+C3+D3");
    expect(imported.sheets[0].cells.G3.formula).toBe("$F3/3");
    expect(imported.sheets[1].name).toBe("Sheet2");
    expect(Object.values(imported.sheets[1].cells).filter((cell) => cell.formula !== undefined)).toHaveLength(4);
    const reimported = await importXlsx(await (await exportXlsx(imported)).arrayBuffer());
    expect(reimported.sheets).toHaveLength(6);
    expect(Object.values(reimported.sheets[0].cells).filter((cell) => cell.formula !== undefined)).toHaveLength(55);
    expect(reimported.sheets[0].cells.F3.formula).toBe("B3+C3+D3");
  }, 30000);
});

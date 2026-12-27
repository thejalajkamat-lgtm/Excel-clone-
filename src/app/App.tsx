import { useEffect, useMemo, useRef, useState } from "react";
import { SpreadsheetGrid, selectionBounds, type GridContextMenu, type Point, type Selection } from "../components/grid/SpreadsheetGrid";
import { addressFromIndexes, parseAddress, parseRange } from "../model/address";
import { formatCellValue } from "../model/formatValue";
import {
  activeSheet, addWorksheet, applyAutoFilter, cellInput, clearAutoFilter, clearCells, dataBlockAround,
  deleteWorksheet, fillRange, lastUsedCell, mergeCells, moveWorksheet, pasteMatrix, renameWorksheet,
  resizeColumn, resizeRow, setCellInput, setCellInputs, setFreeze, sortRange, unmergeCells,
  updateCellStyles, withActiveSheet, withStructureChange, type ClipboardMatrix,
} from "../model/workbookActions";
import { recalculateWorkbook } from "../formula/dependencyGraph";
import { createBlankWorkbook, NUMBER_FORMATS, type CellRange, type CellStyle, type Workbook } from "../model/types";
import { exportXlsx, importXlsx } from "../io/xlsxAdapter";

const STORAGE_KEY = "gridline:workbook:v2";
const FONT_FAMILIES = ["Calibri", "Arial", "Times New Roman", "Courier New", "Georgia", "Verdana"];
const FONT_SIZES = [8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 24, 28, 36, 48, 72];
const FILL_PALETTE = ["#ffffff", "#fce4d6", "#fff2cc", "#dcefe5", "#dbe5f1", "#e4dfec", "#f2f2f2", "#c6e0b4"];
const RIBBON_TABS = ["Home", "Insert", "Formulas", "Data", "View"] as const;
type RibbonTab = (typeof RIBBON_TABS)[number];

type MenuItem = { label: string; action?: () => void; separator?: boolean; disabled?: boolean };
type ClipboardState = { matrix: ClipboardMatrix; cut: CellRange | null; cutSheetId: string } | null;
type FindState = { open: boolean; replace: boolean; query: string; replaceWith: string; matchCase: boolean; scope: "sheet" | "workbook" };

function loadStoredWorkbook(): Workbook {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return createBlankWorkbook();
    const parsed = JSON.parse(raw) as Workbook;
    if (Array.isArray(parsed.sheets) && parsed.sheets.length && parsed.sheets.every((sheet) => typeof sheet.cells === "object" && sheet.cells)) {
      return parsed;
    }
  } catch { /* a damaged snapshot falls back to a blank workbook */ }
  return createBlankWorkbook();
}

function addressesOf(bounds: CellRange): string[] {
  const output: string[] = [];
  for (let row = bounds.r1; row <= bounds.r2; row += 1) {
    for (let column = bounds.c1; column <= bounds.c2; column += 1) output.push(addressFromIndexes(row, column));
  }
  return output;
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function formatStat(value: number): string {
  return Number(value.toFixed(2)).toLocaleString("en-US");
}

export default function App() {
  const [workbook, setWorkbook] = useState<Workbook>(loadStoredWorkbook);
  const [active, setActive] = useState<Point>({ row: 0, column: 0 });
  const [selection, setSelection] = useState<Selection>({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
  const [formulaDraft, setFormulaDraft] = useState("");
  const [status, setStatus] = useState("Ready");
  const [zoom, setZoom] = useState(1);
  const [history, setHistory] = useState<{ past: Workbook[]; future: Workbook[] }>({ past: [], future: [] });
  const [clipboard, setClipboard] = useState<ClipboardState>(null);
  const [menu, setMenu] = useState<{ x: number; y: number; items: MenuItem[] } | null>(null);
  const [filterPopover, setFilterPopover] = useState<{ x: number; y: number; column: number } | null>(null);
  const [find, setFind] = useState<FindState | null>(null);
  const [formatDialog, setFormatDialog] = useState(false);
  const [ribbonTab, setRibbonTab] = useState<RibbonTab>("Home");
  const [showFormulas, setShowFormulas] = useState(false);
  const [showGridlines, setShowGridlines] = useState(true);
  const [nameDraft, setNameDraft] = useState("");
  const [nameFocused, setNameFocused] = useState(false);
  const [renaming, setRenaming] = useState<{ id: string; name: string } | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const formulaInputRef = useRef<HTMLInputElement>(null);
  const workbookRef = useRef(workbook);
  const historyRef = useRef(history);
  workbookRef.current = workbook;
  historyRef.current = history;

  const sheet = useMemo(() => activeSheet(workbook), [workbook]);
  const bounds = useMemo(() => selectionBounds(selection), [selection]);
  const activeAddress = addressFromIndexes(active.row, active.column);
  const activeCell = sheet.cells[activeAddress];
  const lastCell = useMemo(() => lastUsedCell(sheet), [sheet]);

  useEffect(() => {
    setFormulaDraft(cellInput(sheet.cells[addressFromIndexes(active.row, active.column)]));
  }, [activeAddress, activeCell?.formula, activeCell?.value, sheet.id]);

  useEffect(() => {
    const timer = setTimeout(() => {
      try { localStorage.setItem(STORAGE_KEY, JSON.stringify(workbook)); } catch { /* storage full or blocked */ }
    }, 400);
    return () => clearTimeout(timer);
  }, [workbook]);

  useEffect(() => {
    setActive((current) => ({
      row: Math.max(0, Math.min(current.row, sheet.rowCount - 1)),
      column: Math.max(0, Math.min(current.column, sheet.columnCount - 1)),
    }));
    setSelection((current) => ({
      anchor: { row: Math.max(0, Math.min(current.anchor.row, sheet.rowCount - 1)), column: Math.max(0, Math.min(current.anchor.column, sheet.columnCount - 1)) },
      focus: { row: Math.max(0, Math.min(current.focus.row, sheet.rowCount - 1)), column: Math.max(0, Math.min(current.focus.column, sheet.columnCount - 1)) },
    }));
  }, [sheet.id, sheet.rowCount, sheet.columnCount]);

  const commit = (updater: (current: Workbook) => Workbook) => {
    setHistory((current) => ({ past: [...current.past.slice(-99), workbookRef.current], future: [] }));
    setWorkbook((current) => updater(current));
  };

  const applySheet = (updater: (sheet: import("../model/types").Worksheet) => import("../model/types").Worksheet) => {
    commit((current) => recalculateWorkbook(withActiveSheet(current, updater)));
  };

  const undo = () => {
    const current = historyRef.current;
    if (!current.past.length) return;
    setHistory({ past: current.past.slice(0, -1), future: [workbookRef.current, ...current.future].slice(0, 100) });
    setWorkbook(current.past[current.past.length - 1]);
    setStatus("Undid last action");
  };

  const redo = () => {
    const current = historyRef.current;
    if (!current.future.length) return;
    setHistory({ past: [...current.past, workbookRef.current], future: current.future.slice(1) });
    setWorkbook(current.future[0]);
    setStatus("Redid action");
  };

  const selectCell = (point: Point, extend = false) => {
    setActive(point);
    setSelection((current) => extend ? { ...current, focus: point } : { anchor: point, focus: point });
  };

  const selectAll = () => {
    setActive({ row: 0, column: 0 });
    setSelection({ anchor: { row: 0, column: 0 }, focus: { row: sheet.rowCount - 1, column: sheet.columnCount - 1 } });
  };

  const selectRegion = (region: CellRange) => {
    setActive({ row: region.r1, column: region.c1 });
    setSelection({ anchor: { row: region.r1, column: region.c1 }, focus: { row: region.r2, column: region.c2 } });
  };

  const jumpToName = () => {
    const range = parseRange(nameDraft.trim());
    const point = parseAddress(nameDraft.trim());
    if (range) {
      selectRegion({ r1: range.start.row, c1: range.start.column, r2: range.end.row, c2: range.end.column });
      setNameDraft("");
    } else if (point) {
      selectCell(point);
      setNameDraft("");
    } else {
      setNameDraft(nameBox);
      setStatus("Enter a cell address or range, such as B12 or A1:C8");
    }
  };

  const insertFunction = (name: string) => {
    let source = bounds;
    let target = { row: Math.min(sheet.rowCount - 1, bounds.r2 + 1), column: bounds.c1 };
    const isSingleCell = bounds.r1 === bounds.r2 && bounds.c1 === bounds.c2;
    const numericAt = (row: number, column: number) => typeof sheet.cells[addressFromIndexes(row, column)]?.value === "number";
    if (isSingleCell) {
      let first = active.row - 1;
      while (first >= 0 && numericAt(first, active.column)) first -= 1;
      if (first < active.row - 1) {
        source = { r1: first + 1, r2: active.row - 1, c1: active.column, c2: active.column };
        target = { row: active.row, column: active.column };
      } else {
        let left = active.column - 1;
        while (left >= 0 && numericAt(active.row, left)) left -= 1;
        if (left < active.column - 1) {
          source = { r1: active.row, r2: active.row, c1: left + 1, c2: active.column - 1 };
          target = { row: active.row, column: active.column };
        } else if (bounds.r2 + 1 >= sheet.rowCount) {
          target = { row: bounds.r1, column: Math.min(sheet.columnCount - 1, bounds.c2 + 1) };
        }
      }
    } else if (bounds.r1 === bounds.r2) {
      target = { row: bounds.r1, column: Math.min(sheet.columnCount - 1, bounds.c2 + 1) };
    } else if (bounds.r2 === sheet.rowCount - 1) {
      target = { row: bounds.r1, column: Math.min(sheet.columnCount - 1, bounds.c2 + 1) };
    }
    if (target.row >= source.r1 && target.row <= source.r2 && target.column >= source.c1 && target.column <= source.c2) {
      setStatus("Select a range with space beside it for the formula result");
      return;
    }
    const selectedRange = `${addressFromIndexes(source.r1, source.c1)}:${addressFromIndexes(source.r2, source.c2)}`;
    const args = name === "IF" ? `${selectedRange},TRUE,FALSE` : selectedRange;
    const formula = `=${name}(${args})`;
    const address = addressFromIndexes(target.row, target.column);
    applySheet((current) => setCellInput(current, address, formula));
    selectCell(target);
    setStatus(`Applied ${formula} in ${address}`);
  };

  const applyStyleToSelection = (update: Partial<CellStyle>) => {
    applySheet((current) => updateCellStyles(current, addressesOf(bounds), update));
  };

  const toggleStyle = (key: "bold" | "italic" | "underline" | "strike") => {
    applyStyleToSelection({ [key]: !activeCell?.style?.[key] } as Partial<CellStyle>);
  };

  const pasteFromMatrix = (target: Point, matrix: ClipboardMatrix, options?: { valuesOnly?: boolean; formatsOnly?: boolean }) => {
    const cut = clipboard?.cut ?? null;
    const cutSheetId = clipboard?.cutSheetId ?? sheet.id;
    commit((current) => {
      let next = recalculateWorkbook(withActiveSheet(current, (currentSheet) => pasteMatrix(currentSheet, target.row, target.column, matrix, options)));
      if (cut) {
        next = { ...next, sheets: next.sheets.map((item) => item.id === cutSheetId ? clearCells(item, addressesOf(cut), "all") : item) };
      }
      return next;
    });
    if (cut) setClipboard(null);
    setStatus("Pasted");
  };

  const fillDirection = (axis: "down" | "right") => {
    if (bounds.r1 === bounds.r2 && bounds.c1 === bounds.c2) return;
    applySheet((current) => {
      let next = current;
      if (axis === "down") {
        for (let column = bounds.c1; column <= bounds.c2; column += 1) {
          next = fillRange(next, { r1: bounds.r1, c1: column, r2: bounds.r1, c2: column }, { r1: bounds.r1 + 1, c1: column, r2: bounds.r2, c2: column });
        }
      } else {
        for (let row = bounds.r1; row <= bounds.r2; row += 1) {
          next = fillRange(next, { r1: row, c1: bounds.c1, r2: row, c2: bounds.c1 }, { r1: row, c1: bounds.c1 + 1, r2: row, c2: bounds.c2 });
        }
      }
      return next;
    });
  };

  const jumpEdge = (deltaRow: number, deltaColumn: number) => {
    const inBounds = (row: number, column: number) => row >= 0 && row < sheet.rowCount && column >= 0 && column < sheet.columnCount;
    const hasData = (row: number, column: number) => Boolean(sheet.cells[addressFromIndexes(row, column)]);
    let { row, column } = active;
    if (hasData(row, column)) {
      while (inBounds(row + deltaRow, column + deltaColumn) && hasData(row + deltaRow, column + deltaColumn)) { row += deltaRow; column += deltaColumn; }
    } else {
      let found = false;
      while (inBounds(row + deltaRow, column + deltaColumn)) {
        row += deltaRow; column += deltaColumn;
        if (hasData(row, column)) { found = true; break; }
      }
      if (!found) return;
    }
    selectCell({ row, column });
  };

  const handleImport = async (file?: File) => {
    if (!file) return;
    try {
      const imported = await importXlsx(await file.arrayBuffer());
      commit(() => imported);
      setActive({ row: 0, column: 0 });
      setSelection({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
      setStatus(`Imported ${file.name}`);
    } catch (error) {
      setStatus(error instanceof Error ? `Import failed: ${error.message}` : "Import failed");
    } finally {
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const handleExport = async () => {
    try {
      const blob = await exportXlsx(workbook);
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = `${workbook.name || "workbook"}.xlsx`;
      link.click();
      URL.revokeObjectURL(url);
      setStatus("Workbook exported");
    } catch (error) {
      setStatus(error instanceof Error ? `Export failed: ${error.message}` : "Export failed");
    }
  };

  const findNext = () => {
    if (!find || !find.query) return;
    const haystack = (value: string) => find.matchCase ? value.includes(find.query) : value.toLowerCase().includes(find.query.toLowerCase());
    const startRow = active.row;
    const startColumn = active.column;
    for (let offset = 1; offset <= sheet.rowCount * sheet.columnCount; offset += 1) {
      const row = Math.floor((startRow * sheet.columnCount + startColumn + offset) / sheet.columnCount);
      const column = (startRow * sheet.columnCount + startColumn + offset) % sheet.columnCount;
      if (row >= sheet.rowCount) break;
      const cell = sheet.cells[addressFromIndexes(row, column)];
      const text = `${cell?.value ?? ""}`;
      if (cell && haystack(text)) {
        selectCell({ row, column });
        setStatus(`Found '${find.query}' at ${addressFromIndexes(row, column)}`);
        return;
      }
    }
    setStatus(`No more matches for '${find.query}'`);
  };

  const replaceAll = () => {
    if (!find || !find.query) return;
    const pattern = new RegExp(escapeRegExp(find.query), find.matchCase ? "g" : "gi");
    let count = 0;
    commit((current) => ({
      ...current,
      sheets: current.sheets.map((item) => (find.scope === "workbook" || item.id === sheet.id) ? (() => {
        const inputs: Array<{ address: string; input: string }> = [];
        for (const [address, cell] of Object.entries(item.cells)) {
          const input = cellInput(cell);
          const matches = input.match(pattern);
          if (!matches) continue;
          count += matches.length;
          inputs.push({ address, input: input.replace(pattern, find.replaceWith) });
        }
        return inputs.length ? setCellInputs(item, inputs) : item;
      })() : item),
    }));
    setStatus(count ? `Replaced ${count} occurrence${count === 1 ? "" : "s"}` : "Nothing to replace");
  };

  const replaceOne = () => {
    if (!find || !find.query) return;
    const cell = sheet.cells[activeAddress];
    const input = cellInput(cell);
    const pattern = new RegExp(escapeRegExp(find.query), find.matchCase ? "" : "i");
    if (cell && pattern.test(input)) {
      applySheet((current) => setCellInput(current, activeAddress, input.replace(pattern, find.replaceWith)));
      setStatus(`Replaced in ${activeAddress}`);
    }
    findNext();
  };

  const sortSelection = (ascending: boolean) => {
    const range = bounds.r1 !== bounds.r2 || bounds.c1 !== bounds.c2 ? bounds : dataBlockAround(sheet, active.row, active.column);
    applySheet((current) => sortRange(current, `${addressFromIndexes(range.r1, range.c1)}:${addressFromIndexes(range.r2, range.c2)}`, active.column, ascending));
    setStatus(ascending ? "Sorted A → Z" : "Sorted Z → A");
  };

  const toggleFilter = () => {
    if (sheet.autoFilter) {
      applySheet(clearAutoFilter);
      setStatus("Filter removed");
      return;
    }
    const range = bounds.r1 !== bounds.r2 || bounds.c1 !== bounds.c2 ? bounds : dataBlockAround(sheet, active.row, active.column);
    applySheet((current) => applyAutoFilter(current, `${addressFromIndexes(range.r1, range.c1)}:${addressFromIndexes(range.r2, range.c2)}`, {}));
    setStatus(`Filter added (${range.r2 - range.r1} data rows)`);
  };

  const openMenu = (x: number, y: number, items: MenuItem[]) => setMenu({ x: Math.min(x, window.innerWidth - 240), y: Math.min(y, window.innerHeight - items.length * 30 - 16), items });

  const handleContextMenu = (info: GridContextMenu) => {
    if (info.kind === "filter") {
      setFilterPopover({ x: info.x, y: info.y, column: info.column });
      return;
    }
    const insertRow = (offset: number) => applyStructure({ op: "insertRow", index: info.row + offset, count: 1 });
    const range = `${addressFromIndexes(bounds.r1, bounds.c1)}:${addressFromIndexes(bounds.r2, bounds.c2)}`;
    const items: MenuItem[] = info.kind === "cell" ? [
      { label: "Cut", action: () => copySelection(true) },
      { label: "Copy", action: () => copySelection(false) },
      { label: "Paste", action: () => clipboard && pasteFromMatrix(active, clipboard.matrix), disabled: !clipboard },
      { label: "Paste values", action: () => clipboard && pasteFromMatrix(active, clipboard.matrix, { valuesOnly: true }), disabled: !clipboard },
      { label: "Paste formats", action: () => clipboard && pasteFromMatrix(active, clipboard.matrix, { formatsOnly: true }), disabled: !clipboard },
      { separator: true, label: "" },
      { label: "Insert row above", action: () => insertRow(0) },
      { label: "Insert column left", action: () => applyStructure({ op: "insertColumn", index: info.column, count: 1 }) },
      { label: "Delete row", action: () => applyStructure({ op: "deleteRow", index: info.row, count: 1 }) },
      { label: "Delete column", action: () => applyStructure({ op: "deleteColumn", index: info.column, count: 1 }) },
      { separator: true, label: "" },
      { label: "Merge cells", action: () => applySheet((current) => mergeCells(current, range)) },
      { label: "Unmerge", action: () => applySheet((current) => unmergeCells(current, range)) },
      { label: "Clear contents", action: () => applySheet((current) => clearCells(current, addressesOf(bounds), "contents")) },
      { label: "Clear formats", action: () => applySheet((current) => clearCells(current, addressesOf(bounds), "formatting")) },
      { separator: true, label: "" },
      { label: "Sort A → Z", action: () => sortSelection(true) },
      { label: "Sort Z → A", action: () => sortSelection(false) },
    ] : info.kind === "row" ? [
      { label: "Insert row above", action: () => insertRow(0) },
      { label: "Insert row below", action: () => insertRow(1) },
      { label: "Delete row", action: () => applyStructure({ op: "deleteRow", index: info.row, count: 1 }) },
      { label: "Clear row", action: () => applySheet((current) => clearCells(current, addressesOf({ r1: info.row, r2: info.row, c1: 0, c2: sheet.columnCount - 1 }), "contents")) },
    ] : [
      { label: "Insert column left", action: () => applyStructure({ op: "insertColumn", index: info.column, count: 1 }) },
      { label: "Insert column right", action: () => applyStructure({ op: "insertColumn", index: info.column + 1, count: 1 }) },
      { label: "Delete column", action: () => applyStructure({ op: "deleteColumn", index: info.column, count: 1 }) },
      { label: "Clear column", action: () => applySheet((current) => clearCells(current, addressesOf({ r1: 0, r2: sheet.rowCount - 1, c1: info.column, c2: info.column }), "contents")) },
    ];
    openMenu(info.x, info.y, items);
  };

  const applyStructure = (change: Parameters<typeof withStructureChange>[2]) => {
    commit((current) => recalculateWorkbook(withStructureChange(current, sheet.id, change)));
    setStatus(change.op.startsWith("insert") ? "Inserted" : "Deleted");
  };

  const copySelection = (cut: boolean) => {
    const matrix: ClipboardMatrix = {
      origin: { row: bounds.r1, column: bounds.c1 },
      rows: Array.from({ length: bounds.r2 - bounds.r1 + 1 }, (_, rowOffset) =>
        Array.from({ length: bounds.c2 - bounds.c1 + 1 }, (_, columnOffset) => {
          const cell = sheet.cells[addressFromIndexes(bounds.r1 + rowOffset, bounds.c1 + columnOffset)];
          return { input: cellInput(cell), ...(cell?.style ? { style: { ...cell.style } } : {}) };
        })),
    };
    setClipboard({ matrix, cut: cut ? bounds : null, cutSheetId: sheet.id });
    const text = matrix.rows.map((line) => line.map((entry) => entry.input).join("\t")).join("\n");
    void navigator.clipboard?.writeText(text).catch(() => { /* external clipboard may be blocked */ });
    setStatus(cut ? "Cut — press Ctrl+V to move" : "Copied");
  };

  const openFileMenu = (x: number, y: number) => openMenu(x, y, [
    { label: "New workbook", action: () => { commit(() => createBlankWorkbook()); setActive({ row: 0, column: 0 }); setSelection({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } }); setStatus("New workbook"); } },
    { label: "Open .xlsx…", action: () => fileInputRef.current?.click() },
    { label: "Export .xlsx", action: () => void handleExport() },
    { separator: true, label: "" },
    { label: "Saved automatically in this browser", disabled: true },
  ]);

  const openFreezeMenu = (x: number, y: number) => openMenu(x, y, [
    { label: "Unfreeze panes", action: () => applySheet((current) => setFreeze(current, 0, 0)), disabled: !sheet.frozenRows && !sheet.frozenColumns },
    { label: "Freeze top row", action: () => applySheet((current) => setFreeze(current, 1, 0)) },
    { label: "Freeze first column", action: () => applySheet((current) => setFreeze(current, 0, 1)) },
    { label: `Freeze at cursor (${activeAddress})`, action: () => applySheet((current) => setFreeze(current, active.row, active.column)) },
  ]);

  useEffect(() => {
    if (!menu && !filterPopover) return;
    const close = () => { setMenu(null); setFilterPopover(null); };
    const cancel = (event: KeyboardEvent) => { if (event.key === "Escape") close(); };
    window.addEventListener("pointerdown", close);
    window.addEventListener("keydown", cancel);
    return () => {
      window.removeEventListener("pointerdown", close);
      window.removeEventListener("keydown", cancel);
    };
  }, [menu, filterPopover]);

  useEffect(() => {
    const handler = (event: KeyboardEvent) => {
      const target = event.target as HTMLElement | null;
      if (target && (["INPUT", "TEXTAREA", "SELECT"].includes(target.tagName) || target.isContentEditable)) return;
      if (!event.ctrlKey && !event.metaKey) return;
      const key = event.key.toLowerCase();
      const actions: Record<string, () => void> = {
        z: () => (event.shiftKey ? redo() : undo()),
        y: redo,
        b: () => toggleStyle("bold"),
        i: () => toggleStyle("italic"),
        u: () => toggleStyle("underline"),
        f: () => setFind({ open: true, replace: false, query: "", replaceWith: "", matchCase: false, scope: "sheet" }),
        h: () => setFind({ open: true, replace: true, query: "", replaceWith: "", matchCase: false, scope: "sheet" }),
        d: () => fillDirection("down"),
        r: () => fillDirection("right"),
        s: () => void handleExport(),
        "1": () => setFormatDialog(true),
      };
      if (actions[key]) {
        event.preventDefault();
        actions[key]();
        return;
      }
      if (event.key === "ArrowUp") { event.preventDefault(); jumpEdge(-1, 0); }
      else if (event.key === "ArrowDown") { event.preventDefault(); jumpEdge(1, 0); }
      else if (event.key === "ArrowLeft") { event.preventDefault(); jumpEdge(0, -1); }
      else if (event.key === "ArrowRight") { event.preventDefault(); jumpEdge(0, 1); }
      else if (event.key === "Home") { event.preventDefault(); selectCell({ row: 0, column: 0 }); }
      else if (event.key === "End") { event.preventDefault(); selectCell({ row: lastCell.row, column: lastCell.column }); }
    };
    window.addEventListener("keydown", handler);
    return () => window.removeEventListener("keydown", handler);
  });

  const stats = useMemo(() => {
    let count = 0;
    let numericCount = 0;
    let sum = 0;
    for (let row = bounds.r1; row <= bounds.r2 && count < 20000; row += 1) {
      for (let column = bounds.c1; column <= bounds.c2 && count < 20000; column += 1) {
        const value = sheet.cells[addressFromIndexes(row, column)]?.value;
        if (value === null || value === undefined || value === "") continue;
        count += 1;
        if (typeof value === "number") { numericCount += 1; sum += value; }
      }
    }
    return { count, numericCount, sum, average: numericCount ? sum / numericCount : 0 };
  }, [bounds, sheet.cells]);

  const mergeHere = (sheet.merges ?? []).some((merge) => {
    const [left, right = left] = merge.split(":");
    const parse = (value: string) => {
      const match = /^([A-Z]{1,3})([1-9]\d*)$/i.exec(value.trim());
      if (!match) return null;
      let column = 0;
      for (const char of match[1].toUpperCase()) column = column * 26 + char.charCodeAt(0) - 64;
      return { row: Number(match[2]) - 1, column: column - 1 };
    };
    const a = parse(left);
    const b = parse(right);
    if (!a || !b) return false;
    const r1 = Math.min(a.row, b.row); const r2 = Math.max(a.row, b.row);
    const c1 = Math.min(a.column, b.column); const c2 = Math.max(a.column, b.column);
    return active.row >= r1 && active.row <= r2 && active.column >= c1 && active.column <= c2;
  });

  const nameBox = bounds.r1 === bounds.r2 && bounds.c1 === bounds.c2
    ? activeAddress
    : `${addressFromIndexes(bounds.r1, bounds.c1)}:${addressFromIndexes(bounds.r2, bounds.c2)}`;

  const pressed = (key: "bold" | "italic" | "underline" | "strike") => activeCell?.style?.[key] ? " pressed" : "";

  return (
    <main className="app-shell">
      <header className="titlebar">
        <div className="brand-mark">G</div>
        <div className="title-stack"><strong>Gridline</strong><span>{workbook.name} — Excel-compatible workspace</span></div>
        <div className="title-spacer" />
        <button className="ghost-button" onClick={undo} disabled={!history.past.length} title="Undo (Ctrl+Z)">↶ Undo</button>
        <button className="ghost-button" onClick={redo} disabled={!history.future.length} title="Redo (Ctrl+Y)">↷ Redo</button>
        <span className="save-state"><span className="save-dot" /> Autosaved locally</span>
        <button className="avatar" aria-label="Profile">N</button>
      </header>

      <nav className="menu-row" aria-label="Workbook commands">
        <button className="menu-file" onClick={(event) => openFileMenu(event.clientX, event.clientY)}>File ▾</button>
        <button onClick={() => fileInputRef.current?.click()}>Open .xlsx</button>
        <button onClick={() => void handleExport()}>Export .xlsx</button>
        <input ref={fileInputRef} hidden type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onChange={(event) => void handleImport(event.target.files?.[0])} />
        <div className="menu-spacer" />
        <span className="file-hint">{sheet.autoFilter ? `${sheet.autoFilter.hidden.length} rows hidden by filter` : "Changes autosave in this browser"}</span>
      </nav>

      <nav className="ribbon-tabs" aria-label="Ribbon tabs">
        {RIBBON_TABS.map((tab) => <button key={tab} className={ribbonTab === tab ? "active" : ""} aria-current={ribbonTab === tab ? "page" : undefined} onClick={() => setRibbonTab(tab)}>{tab}</button>)}
      </nav>
      <section className="ribbon" aria-label={`${ribbonTab} toolbar`}>
        {ribbonTab === "Home" && <>
        <div className="ribbon-group">
          <button className="tool-button" title="Cut (Ctrl+X)" onClick={() => copySelection(true)}>✂</button>
          <button className="tool-button" title="Copy (Ctrl+C)" onClick={() => copySelection(false)}>⧉</button>
          <button className="tool-button" title="Paste (Ctrl+V)" disabled={!clipboard} onClick={() => clipboard && pasteFromMatrix(active, clipboard.matrix)}>📋</button>
          <button className="tool-button small" title="Paste values only" disabled={!clipboard} onClick={() => clipboard && pasteFromMatrix(active, clipboard.matrix, { valuesOnly: true })}>123</button>
          <button className="tool-button small" title="Paste formats only" disabled={!clipboard} onClick={() => clipboard && pasteFromMatrix(active, clipboard.matrix, { formatsOnly: true })}>fmt</button>
          <span className="tool-divider" />
          <button className={`tool-button${pressed("bold")}`} title="Bold (Ctrl+B)" aria-label="Bold" onClick={() => toggleStyle("bold")}><strong>B</strong></button>
          <button className={`tool-button italic-button${pressed("italic")}`} title="Italic (Ctrl+I)" aria-label="Italic" onClick={() => toggleStyle("italic")}>I</button>
          <button className={`tool-button underline-button${pressed("underline")}`} title="Underline (Ctrl+U)" aria-label="Underline" onClick={() => toggleStyle("underline")}><span style={{ textDecoration: "underline" }}>U</span></button>
          <button className={`tool-button strike-button${pressed("strike")}`} title="Strikethrough" aria-label="Strikethrough" onClick={() => toggleStyle("strike")}><span style={{ textDecoration: "line-through" }}>S</span></button>
        </div>
        <div className="ribbon-group">
          <select aria-label="Font" value={activeCell?.style?.fontFamily ?? "Calibri"} onChange={(event) => applyStyleToSelection({ fontFamily: event.target.value })}>
            {FONT_FAMILIES.map((family) => <option key={family} value={family} style={{ fontFamily: family }}>{family}</option>)}
          </select>
          <select aria-label="Font size" value={activeCell?.style?.fontSize ?? 13} onChange={(event) => applyStyleToSelection({ fontSize: Number(event.target.value) })}>
            {FONT_SIZES.map((size) => <option key={size} value={size}>{size}</option>)}
          </select>
          <span className="tool-divider" />
          <label className="color-tool" title="Text color">A<input type="color" value={activeCell?.style?.color ?? "#202124"} onChange={(event) => applyStyleToSelection({ color: event.target.value })} /></label>
          <div className="palette-stack" title="Fill color">
            <label className="color-tool fill-tool"><span style={{ backgroundColor: activeCell?.style?.fill ?? "#ffffff" }} /> <input type="color" value={activeCell?.style?.fill ?? "#ffffff"} onChange={(event) => applyStyleToSelection({ fill: event.target.value })} /></label>
            <div className="mini-palette">
              {FILL_PALETTE.map((color) => <button key={color} style={{ backgroundColor: color }} title={color} onClick={() => applyStyleToSelection({ fill: color })} />)}
            </div>
          </div>
        </div>
        <div className="ribbon-group">
          <select aria-label="Horizontal alignment" value={activeCell?.style?.align ?? "left"} onChange={(event) => applyStyleToSelection({ align: event.target.value as CellStyle["align"] })}>
            <option value="left">⯇ Align left</option><option value="center">≡ Center</option><option value="right">Align right ⯈</option>
          </select>
          <select aria-label="Vertical alignment" value={activeCell?.style?.vAlign ?? "middle"} onChange={(event) => applyStyleToSelection({ vAlign: event.target.value as CellStyle["vAlign"] })}>
            <option value="top">Top</option><option value="middle">Middle</option><option value="bottom">Bottom</option>
          </select>
          <button className={`tool-button small${activeCell?.style?.wrap ? " pressed" : ""}`} title="Wrap text" onClick={() => applyStyleToSelection({ wrap: !activeCell?.style?.wrap })}>⏎</button>
          <button className="tool-button small" title={mergeHere ? "Unmerge" : "Merge cells"} onClick={() => {
            const range = `${addressFromIndexes(bounds.r1, bounds.c1)}:${addressFromIndexes(bounds.r2, bounds.c2)}`;
            applySheet((current) => mergeHere ? unmergeCells(current, range) : mergeCells(current, range));
          }}>⊞</button>
        </div>
        <div className="ribbon-group">
          <select aria-label="Number format" value={activeCell?.style?.numFmt ?? "General"} onChange={(event) => applyStyleToSelection({ numFmt: event.target.value === "General" ? undefined : event.target.value })}>
            {NUMBER_FORMATS.map((format) => <option key={format} value={format}>{format === "General" ? "General" : format}</option>)}
          </select>
          <button className="tool-button small" title="Percent format" onClick={() => applyStyleToSelection({ numFmt: "0%" })}>%</button>
          <button className="tool-button small" title="Comma format" onClick={() => applyStyleToSelection({ numFmt: "#,##0.00" })}>,</button>
          <button className="tool-button small" title="Currency format" onClick={() => applyStyleToSelection({ numFmt: "$#,##0.00" })}>$</button>
        </div>
        <div className="ribbon-group">
          <button className="tool-button small" title="Insert row above" onClick={() => applyStructure({ op: "insertRow", index: active.row, count: 1 })}>+R</button>
          <button className="tool-button small" title="Insert column left" onClick={() => applyStructure({ op: "insertColumn", index: active.column, count: 1 })}>+C</button>
          <button className="tool-button small" title="Delete row" onClick={() => applyStructure({ op: "deleteRow", index: active.row, count: 1 })}>−R</button>
          <button className="tool-button small" title="Delete column" onClick={() => applyStructure({ op: "deleteColumn", index: active.column, count: 1 })}>−C</button>
        </div>
        <div className="ribbon-group">
          <button className="tool-button small" title="Sort A → Z" onClick={() => sortSelection(true)}>A→Z</button>
          <button className="tool-button small" title="Sort Z → A" onClick={() => sortSelection(false)}>Z→A</button>
          <button className={`tool-button small${sheet.autoFilter ? " pressed" : ""}`} title="Toggle filter" onClick={toggleFilter}>filt</button>
          <button className="tool-button small" title="Find and replace (Ctrl+F)" onClick={() => setFind({ open: true, replace: false, query: "", replaceWith: "", matchCase: false, scope: "sheet" })}>🔍</button>
        </div>
        <div className="ribbon-group ribbon-status">
          <button className="tool-button small" title="Freeze panes" onClick={(event) => openFreezeMenu(event.clientX, event.clientY)}>❄ Freeze</button>
          <button className="tool-button small" title="Format cells (Ctrl+1)" onClick={() => setFormatDialog(true)}>Format…</button>
          <span className="format-summary">{formatCellValue(activeCell) || "Ready"}</span>
        </div>
        <div className="ribbon-group quick-formula-group">
          <button className="auto-sum-button" title="AutoSum selected or adjacent numbers" onClick={() => insertFunction("SUM")}>Σ AutoSum</button>
          <select aria-label="Quick formula" value="" onChange={(event) => { if (event.target.value) insertFunction(event.target.value); }}>
            <option value="">More functions</option>
            {["AVERAGE", "COUNT", "MIN", "MAX", "IF"].map((name) => <option key={name} value={name}>{name}</option>)}
          </select>
        </div>
        </>}
        {ribbonTab === "Insert" && <div className="ribbon-group ribbon-feature-group">
          <button className="ribbon-tile" onClick={() => applyStructure({ op: "insertRow", index: active.row, count: 1 })}><strong>Row</strong><span>Insert above</span></button>
          <button className="ribbon-tile" onClick={() => applyStructure({ op: "insertColumn", index: active.column, count: 1 })}><strong>Column</strong><span>Insert left</span></button>
          <button className="ribbon-tile" onClick={toggleFilter}><strong>AutoFilter</strong><span>Filter selected range</span></button>
          <button className="ribbon-tile" onClick={() => applyStyleToSelection({ border: { bottom: { style: "medium", color: "#168254" } } })}><strong>Cell border</strong><span>Emphasize selection</span></button>
        </div>}
        {ribbonTab === "Formulas" && <div className="ribbon-group ribbon-feature-group formula-tools">
          <div className="ribbon-tool-stack"><span className="ribbon-caption">Common functions</span><div className="function-buttons">{["SUM", "AVERAGE", "COUNT", "MIN", "MAX", "IF"].map((name) => <button key={name} onClick={() => insertFunction(name)}>{name}</button>)}</div></div>
          <span className="tool-divider" />
          <button className="ribbon-tile" onClick={() => { const next = recalculateWorkbook(workbookRef.current); setWorkbook(next); setStatus("Workbook recalculated"); }}><strong>Calculate now</strong><span>Refresh formula results</span></button>
          <span className="ribbon-hint">Functions use the selected range and place the result next to it. Select a blank cell below a list to sum it.</span>
        </div>}
        {ribbonTab === "Data" && <div className="ribbon-group ribbon-feature-group">
          <button className={`ribbon-tile${sheet.autoFilter ? " pressed" : ""}`} onClick={toggleFilter}><strong>{sheet.autoFilter ? "Remove filter" : "Filter"}</strong><span>Toggle column filters</span></button>
          <button className="ribbon-tile" onClick={() => sortSelection(true)}><strong>Sort A to Z</strong><span>Ascending</span></button>
          <button className="ribbon-tile" onClick={() => sortSelection(false)}><strong>Sort Z to A</strong><span>Descending</span></button>
          <button className="ribbon-tile" onClick={() => setFind({ open: true, replace: false, query: "", replaceWith: "", matchCase: false, scope: "workbook" })}><strong>Find all</strong><span>Search workbook</span></button>
        </div>}
        {ribbonTab === "View" && <div className="ribbon-group ribbon-feature-group">
          <button className={`ribbon-tile${showGridlines ? " pressed" : ""}`} onClick={() => setShowGridlines((visible) => !visible)}><strong>{showGridlines ? "Hide gridlines" : "Show gridlines"}</strong><span>Worksheet appearance</span></button>
          <button className={`ribbon-tile${showFormulas ? " pressed" : ""}`} onClick={() => setShowFormulas((visible) => !visible)}><strong>{showFormulas ? "Show results" : "Show formulas"}</strong><span>Toggle formula display</span></button>
          <button className="ribbon-tile" onClick={(event) => openFreezeMenu(event.clientX, event.clientY)}><strong>Freeze panes</strong><span>{sheet.frozenRows || sheet.frozenColumns ? "Panes are frozen" : "Keep headers visible"}</span></button>
          <label className="view-zoom"><span>Zoom</span><input type="range" min={50} max={200} value={Math.round(zoom * 100)} onChange={(event) => setZoom(Number(event.target.value) / 100)} /><b>{Math.round(zoom * 100)}%</b></label>
        </div>}
      </section>

      <section className="formula-row" aria-label="Formula bar">
        <input className="name-box" aria-label="Name box" value={nameFocused ? nameDraft : nameBox} onChange={(event) => setNameDraft(event.target.value)} onFocus={() => { setNameFocused(true); setNameDraft(nameBox); }} onBlur={() => { jumpToName(); setNameFocused(false); }} onKeyDown={(event) => { if (event.key === "Enter") { jumpToName(); (event.target as HTMLInputElement).blur(); } if (event.key === "Escape") { setNameDraft(""); (event.target as HTMLInputElement).blur(); } }} />
        <span className="fx-mark">fx</span>
        <input ref={formulaInputRef} aria-label="Formula bar input" value={formulaDraft} onChange={(event) => setFormulaDraft(event.target.value)} onKeyDown={(event) => {
          if (event.key === "Enter") { applySheet((current) => setCellInput(current, activeAddress, formulaDraft)); selectCell({ row: active.row + 1, column: active.column }); }
          if (event.key === "Escape") setFormulaDraft(cellInput(activeCell));
        }} onBlur={() => { if (formulaDraft !== cellInput(activeCell)) applySheet((current) => setCellInput(current, activeAddress, formulaDraft)); }} />
      </section>

      <section className="sheet-area">
        <SpreadsheetGrid
          sheet={sheet}
          active={active}
          selection={selection}
          zoom={zoom}
          showFormulas={showFormulas}
          showGridlines={showGridlines}
          cutRange={clipboard?.cut && clipboard.cutSheetId === sheet.id ? clipboard.cut : null}
          onSelect={selectCell}
          onSelectAll={selectAll}
          onSelectRegion={selectRegion}
          onInput={(address, input) => applySheet((current) => setCellInput(current, address, input))}
          onClear={(addresses) => applySheet((current) => clearCells(current, addresses, "contents"))}
          onPasteInputs={(inputs) => applySheet((current) => setCellInputs(current, inputs))}
          onPasteMatrix={pasteFromMatrix}
          onResizeColumn={(index, size) => applySheet((current) => resizeColumn(current, index, size))}
          onResizeRow={(index, size) => applySheet((current) => resizeRow(current, index, size))}
          onFill={(source, target) => applySheet((current) => fillRange(current, source, target))}
          onCopied={(matrix, cut) => setClipboard({ matrix, cut, cutSheetId: sheet.id })}
          onContextMenu={handleContextMenu}
        />
      </section>

      <footer className="bottom-bar">
        <div className="sheet-tabs">
          {workbook.sheets.map((item) => (
            <div key={item.id} className={`sheet-tab${item.id === sheet.id ? " current" : ""}`}>
              {renaming?.id === item.id ? <input
                autoFocus
                value={renaming.name}
                onChange={(event) => setRenaming({ id: item.id, name: event.target.value })}
                onBlur={() => { commit((current) => renameWorksheet(current, item.id, renaming.name)); setRenaming(null); }}
                onKeyDown={(event) => {
                  if (event.key === "Enter") { commit((current) => renameWorksheet(current, item.id, renaming.name)); setRenaming(null); }
                  if (event.key === "Escape") setRenaming(null);
                }}
              /> : <button
                onClick={() => { setWorkbook((current) => ({ ...current, activeSheetId: item.id })); setActive({ row: 0, column: 0 }); setSelection({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } }); }}
                onDoubleClick={() => setRenaming({ id: item.id, name: item.name })}
                onContextMenu={(event) => {
                  event.preventDefault();
                  openMenu(event.clientX, event.clientY, [
                    { label: "Rename", action: () => setRenaming({ id: item.id, name: item.name }) },
                    { label: "Move left", action: () => commit((current) => moveWorksheet(current, item.id, -1)) },
                    { label: "Move right", action: () => commit((current) => moveWorksheet(current, item.id, 1)) },
                    { label: "Delete sheet", action: () => commit((current) => deleteWorksheet(current, item.id)), disabled: workbook.sheets.length <= 1 },
                    { label: "New sheet", action: () => commit((current) => addWorksheet(current)) },
                  ]);
                }}
              >{item.name}</button>}
            </div>
          ))}
          <button className="add-sheet" title="Add worksheet" aria-label="Add worksheet" onClick={() => commit((current) => addWorksheet(current))}>+</button>
        </div>
        <div className="status-text" role="status">{status}</div>
        <div className="selection-stats">
          {stats.count > 1 && <span>Count {stats.count}</span>}
          {stats.numericCount > 0 && <span>Avg {formatStat(stats.average)}</span>}
          {stats.numericCount > 0 && <span>Sum {formatStat(stats.sum)}</span>}
        </div>
        <div className="zoom-control">
          <button onClick={() => setZoom((current) => Math.max(0.5, Math.round((current - 0.1) * 10) / 10))}>−</button>
          <input type="range" min={50} max={200} value={Math.round(zoom * 100)} onChange={(event) => setZoom(Number(event.target.value) / 100)} />
          <span>{Math.round(zoom * 100)}%</span>
        </div>
      </footer>

      {menu && <div className="context-menu" style={{ left: menu.x, top: menu.y }} onPointerDown={(event) => event.stopPropagation()}>
        {menu.items.map((item, index) => item.separator
          ? <div key={index} className="context-separator" />
          : <button key={index} className="context-item" disabled={item.disabled} onPointerDown={(event) => { event.stopPropagation(); item.action?.(); setMenu(null); }}>{item.label}</button>)}
      </div>}

      {filterPopover && sheet.autoFilter && (() => {
        const criteria = { ...sheet.autoFilter.criteria };
        const existing = criteria[filterPopover.column] ?? "";
        return <div className="context-menu filter-popover" style={{ left: filterPopover.x, top: filterPopover.y }} onPointerDown={(event) => event.stopPropagation()}>
          <button className="context-item" onPointerDown={(event) => { event.stopPropagation(); sortSelection(true); setFilterPopover(null); }}>Sort A → Z</button>
          <button className="context-item" onPointerDown={(event) => { event.stopPropagation(); sortSelection(false); setFilterPopover(null); }}>Sort Z → A</button>
          <div className="context-separator" />
          <input
            className="filter-input"
            autoFocus
            placeholder='e.g. &gt;100, abc, *txt'
            defaultValue={existing}
            onKeyDown={(event) => {
              if (event.key === "Enter") {
                const value = (event.target as HTMLInputElement).value;
                applySheet((current) => applyAutoFilter(current, `${addressFromIndexes(sheet.autoFilter!.range.r1, sheet.autoFilter!.range.c1)}:${addressFromIndexes(sheet.autoFilter!.range.r2, sheet.autoFilter!.range.c2)}`, { ...criteria, [filterPopover.column]: value }));
                setFilterPopover(null);
              }
              if (event.key === "Escape") setFilterPopover(null);
              event.stopPropagation();
            }}
          />
          <button className="context-item" onPointerDown={(event) => {
            event.stopPropagation();
            const { [filterPopover.column]: _removed, ...rest } = criteria;
            void _removed;
            applySheet((current) => applyAutoFilter(current, `${addressFromIndexes(sheet.autoFilter!.range.r1, sheet.autoFilter!.range.c1)}:${addressFromIndexes(sheet.autoFilter!.range.r2, sheet.autoFilter!.range.c2)}`, rest));
            setFilterPopover(null);
          }}>Apply / update filter</button>
          <button className="context-item" onPointerDown={(event) => { event.stopPropagation(); applySheet(clearAutoFilter); setFilterPopover(null); }}>Remove filter</button>
        </div>;
      })()}

      {find && <div className="dialog-backdrop" onPointerDown={(event) => { if (event.target === event.currentTarget) setFind(null); }}>
        <div className="dialog" role="dialog" aria-label="Find and replace">
          <h3>{find.replace ? "Replace" : "Find"}</h3>
          <label>Find what<input autoFocus value={find.query} onChange={(event) => setFind({ ...find, query: event.target.value })} onKeyDown={(event) => { if (event.key === "Enter") findNext(); }} /></label>
          {find.replace && <label>Replace with<input value={find.replaceWith} onChange={(event) => setFind({ ...find, replaceWith: event.target.value })} /></label>}
          <div className="dialog-row">
            <label className="check"><input type="checkbox" checked={find.matchCase} onChange={(event) => setFind({ ...find, matchCase: event.target.checked })} /> Match case</label>
            <select value={find.scope} onChange={(event) => setFind({ ...find, scope: event.target.value as FindState["scope"] })}>
              <option value="sheet">This sheet</option>
              <option value="workbook">Entire workbook</option>
            </select>
          </div>
          <div className="dialog-actions">
            <button onClick={findNext}>Find next</button>
            {find.replace && <button onClick={replaceOne}>Replace</button>}
            {find.replace && <button onClick={replaceAll}>Replace all</button>}
            <button className="primary" onClick={() => setFind(null)}>Close</button>
          </div>
        </div>
      </div>}

      {formatDialog && <FormatCellsDialog
        style={activeCell?.style ?? {}}
        onClose={() => setFormatDialog(false)}
        onApply={(update, borderPreset) => {
          if (borderPreset === "outline" || borderPreset === "thick") {
            const sideStyle: "thin" | "thick" = borderPreset === "thick" ? "thick" : "thin";
            applySheet((current) => {
              let next = current;
              for (let row = bounds.r1; row <= bounds.r2; row += 1) {
                for (let column = bounds.c1; column <= bounds.c2; column += 1) {
                  const sides = Object.fromEntries(Object.entries({
                    top: row === bounds.r1 ? { style: sideStyle } : undefined,
                    bottom: row === bounds.r2 ? { style: sideStyle } : undefined,
                    left: column === bounds.c1 ? { style: sideStyle } : undefined,
                    right: column === bounds.c2 ? { style: sideStyle } : undefined,
                  }).filter(([, value]) => value));
                  next = updateCellStyles(next, [addressFromIndexes(row, column)], { ...update, border: sides as CellStyle["border"] });
                }
              }
              return next;
            });
            setFormatDialog(false);
            setStatus("Formatting applied");
            return;
          }
          applyStyleToSelection(update);
          setFormatDialog(false);
          setStatus("Formatting applied");
        }}
      />}
    </main>
  );
}

function FormatCellsDialog({ style, onClose, onApply }: { style: CellStyle; onClose: () => void; onApply: (update: Partial<CellStyle>, borderPreset: "none" | "all" | "outline" | "thick") => void }) {
  const [numFmt, setNumFmt] = useState(style.numFmt ?? "General");
  const [fontSize, setFontSize] = useState(style.fontSize ?? 13);
  const [fontFamily, setFontFamily] = useState(style.fontFamily ?? "Calibri");
  const [align, setAlign] = useState(style.align ?? "left");
  const [vAlign, setVAlign] = useState(style.vAlign ?? "middle");
  const [wrap, setWrap] = useState(Boolean(style.wrap));
  const [border, setBorder] = useState<"none" | "all" | "outline" | "thick">("none");

  return <div className="dialog-backdrop" onPointerDown={(event) => { if (event.target === event.currentTarget) onClose(); }}>
    <div className="dialog" role="dialog" aria-label="Format cells">
      <h3>Format cells</h3>
      <label>Number format
        <select value={numFmt} onChange={(event) => setNumFmt(event.target.value)}>
          {NUMBER_FORMATS.map((format) => <option key={format} value={format}>{format}</option>)}
        </select>
      </label>
      <div className="dialog-row">
        <label>Font
          <select value={fontFamily} onChange={(event) => setFontFamily(event.target.value)}>
            {FONT_FAMILIES.map((family) => <option key={family} value={family}>{family}</option>)}
          </select>
        </label>
        <label>Size
          <select value={fontSize} onChange={(event) => setFontSize(Number(event.target.value))}>
            {FONT_SIZES.map((size) => <option key={size} value={size}>{size}</option>)}
          </select>
        </label>
      </div>
      <div className="dialog-row">
        <label>Horizontal
          <select value={align} onChange={(event) => setAlign(event.target.value as NonNullable<CellStyle["align"]>)}>
            <option value="left">Left</option><option value="center">Center</option><option value="right">Right</option>
          </select>
        </label>
        <label>Vertical
          <select value={vAlign} onChange={(event) => setVAlign(event.target.value as NonNullable<CellStyle["vAlign"]>)}>
            <option value="top">Top</option><option value="middle">Middle</option><option value="bottom">Bottom</option>
          </select>
        </label>
      </div>
      <label className="check"><input type="checkbox" checked={wrap} onChange={(event) => setWrap(event.target.checked)} /> Wrap text</label>
      <div className="dialog-row">
        <span>Borders:</span>
        {(["none", "all", "outline", "thick"] as const).map((preset) => (
          <label key={preset} className="check"><input type="radio" name="border" checked={border === preset} onChange={() => setBorder(preset)} /> {preset}</label>
        ))}
      </div>
      <div className="dialog-actions">
        <button onClick={onClose}>Cancel</button>
        <button className="primary" onClick={() => {
          const sides = { top: { style: "thin" as const }, bottom: { style: "thin" as const }, left: { style: "thin" as const }, right: { style: "thin" as const } };
          onApply({
            numFmt: numFmt === "General" ? undefined : numFmt,
            fontSize, fontFamily, align, vAlign, wrap,
            ...(border === "none" ? { border: {} } : border === "all" ? { border: sides } : { border: sides }),
          }, border);
        }}>Apply</button>
      </div>
    </div>
  </div>;
}

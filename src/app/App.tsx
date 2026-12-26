import { useEffect, useMemo, useReducer, useRef, useState } from "react";
import { SpreadsheetGrid } from "../components/grid/SpreadsheetGrid";
import { addressFromIndexes, boundsFromRange, rangeFromBounds } from "../model/address";
import { formatCellValue } from "../model/formatValue";
import {
  activeSheet,
  addWorksheet,
  applyAutoFilter,
  cellInput,
  clearAutoFilter,
  clearCells,
  dataBlockAround,
  deleteWorksheet,
  fillRange,
  mergeCells,
  moveWorksheet,
  pasteMatrix,
  renameWorksheet,
  setCellInput,
  setCellInputs,
  setFreeze,
  sortRange,
  unmergeCells,
  updateCellStyles,
  withActiveSheet,
  withStructureChange,
} from "../model/workbookActions";
import { createBlankWorkbook, NUMBER_FORMATS, type CellStyle, type Workbook } from "../model/types";
import { recalculateWorkbook } from "../formula/dependencyGraph";
import { exportXlsx, importXlsx } from "../io/xlsxAdapter";

type Point = { row: number; column: number };
type Selection = { anchor: Point; focus: Point };
type History = { past: Workbook[]; present: Workbook; future: Workbook[] };
type HistoryAction =
  | { type: "update"; update: (workbook: Workbook) => Workbook; record?: boolean }
  | { type: "reset"; workbook: Workbook }
  | { type: "undo" }
  | { type: "redo" };
type SheetMenu = { id: string; x: number; y: number };

const STORAGE_KEY = "gridline-workbook-v2";
const HISTORY_LIMIT = 80;

function readSavedWorkbook(): Workbook {
  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (!saved) return createBlankWorkbook();
    const candidate = JSON.parse(saved) as Workbook;
    if (!Array.isArray(candidate.sheets) || candidate.sheets.length === 0 || !candidate.sheets.every((sheet) => sheet && typeof sheet.id === "string" && typeof sheet.name === "string" && sheet.cells)) {
      return createBlankWorkbook();
    }
    return { ...candidate, activeSheetId: candidate.sheets.some((sheet) => sheet.id === candidate.activeSheetId) ? candidate.activeSheetId : candidate.sheets[0].id };
  } catch {
    return createBlankWorkbook();
  }
}

function historyReducer(state: History, action: HistoryAction): History {
  if (action.type === "reset") return { past: [], present: action.workbook, future: [] };
  if (action.type === "undo") {
    if (!state.past.length) return state;
    const previous = state.past.at(-1)!;
    return { past: state.past.slice(0, -1), present: previous, future: [state.present, ...state.future] };
  }
  if (action.type === "redo") {
    if (!state.future.length) return state;
    const next = state.future[0];
    return { past: [...state.past, state.present].slice(-HISTORY_LIMIT), present: next, future: state.future.slice(1) };
  }
  const next = action.update(state.present);
  if (next === state.present) return state;
  return action.record === false
    ? { ...state, present: next }
    : { past: [...state.past, state.present].slice(-HISTORY_LIMIT), present: next, future: [] };
}

function rangeAddresses(selection: Selection): string[] {
  const bounds = {
    r1: Math.min(selection.anchor.row, selection.focus.row),
    c1: Math.min(selection.anchor.column, selection.focus.column),
    r2: Math.max(selection.anchor.row, selection.focus.row),
    c2: Math.max(selection.anchor.column, selection.focus.column),
  };
  const output: string[] = [];
  for (let row = bounds.r1; row <= bounds.r2 && output.length < 10000; row += 1) {
    for (let column = bounds.c1; column <= bounds.c2 && output.length < 10000; column += 1) output.push(addressFromIndexes(row, column));
  }
  return output;
}

function duplicateSheet(workbook: Workbook, sheetId: string): Workbook {
  const source = workbook.sheets.find((sheet) => sheet.id === sheetId);
  if (!source) return workbook;
  let copyName = `${source.name} copy`.slice(0, 31);
  let suffix = 2;
  while (workbook.sheets.some((sheet) => sheet.name === copyName)) {
    const ending = ` ${suffix}`;
    copyName = `${source.name.slice(0, 31 - ending.length)}${ending}`;
    suffix += 1;
  }
  const copy = { ...source, id: crypto.randomUUID(), name: copyName, cells: Object.fromEntries(Object.entries(source.cells).map(([address, cell]) => [address, { ...cell, style: cell.style ? { ...cell.style } : undefined }])), columnWidths: { ...source.columnWidths }, rowHeights: { ...source.rowHeights }, merges: source.merges ? [...source.merges] : undefined };
  return { ...workbook, sheets: [...workbook.sheets, copy], activeSheetId: copy.id };
}

export default function App() {
  const [history, dispatch] = useReducer(historyReducer, undefined, () => ({ past: [], present: readSavedWorkbook(), future: [] }));
  const workbook = history.present;
  const [active, setActive] = useState<Point>({ row: 0, column: 0 });
  const [selection, setSelection] = useState<Selection>({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
  const [formulaDraft, setFormulaDraft] = useState("");
  const [status, setStatus] = useState("Ready");
  const [findOpen, setFindOpen] = useState(false);
  const [replaceOpen, setReplaceOpen] = useState(false);
  const [findText, setFindText] = useState("");
  const [replaceText, setReplaceText] = useState("");
  const [findIndex, setFindIndex] = useState(0);
  const [filterOpen, setFilterOpen] = useState(false);
  const [filterText, setFilterText] = useState("");
  const [sheetMenu, setSheetMenu] = useState<SheetMenu | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const findInputRef = useRef<HTMLInputElement>(null);
  const sheet = useMemo(() => activeSheet(workbook), [workbook]);
  const activeAddress = addressFromIndexes(active.row, active.column);
  const activeCell = sheet.cells[activeAddress];

  useEffect(() => {
    setFormulaDraft(cellInput(activeCell));
  }, [activeAddress, activeCell?.formula, activeCell?.value, sheet.id]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(workbook));
      setStatus("Saved in this browser");
    } catch {
      setStatus("Session only · browser storage is full");
    }
  }, [workbook]);

  useEffect(() => {
    if (findOpen || replaceOpen) findInputRef.current?.focus();
  }, [findOpen, replaceOpen]);

  const updateWorkbook = (update: (current: Workbook) => Workbook, record = true) => dispatch({ type: "update", update, record });
  const changeActiveSheet = (update: (activeWorksheet: ReturnType<typeof activeSheet>) => ReturnType<typeof activeSheet>, record = true) => {
    updateWorkbook((current) => recalculateWorkbook(withActiveSheet(current, update)), record);
  };

  const selectCell = (point: Point, extend = false) => {
    const bounded = { row: Math.max(0, Math.min(sheet.rowCount - 1, point.row)), column: Math.max(0, Math.min(sheet.columnCount - 1, point.column)) };
    setActive(bounded);
    setSelection((current) => extend ? { ...current, focus: bounded } : { anchor: bounded, focus: bounded });
  };

  const commitInput = (address: string, input: string) => changeActiveSheet((current) => setCellInput(current, address, input));
  const applyStyle = (update: Partial<CellStyle>) => changeActiveSheet((current) => updateCellStyles(current, rangeAddresses(selection), update));
  const toggleStyle = (key: "bold" | "italic" | "underline" | "strike" | "wrap") => applyStyle({ [key]: !Boolean(activeCell?.style?.[key]) });

  const handleImport = async (file?: File) => {
    if (!file) return;
    try {
      const imported = await importXlsx(await file.arrayBuffer());
      dispatch({ type: "reset", workbook: recalculateWorkbook(imported) });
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

  const addSheet = () => {
    const next = addWorksheet(workbook);
    dispatch({ type: "update", update: () => next });
    setActive({ row: 0, column: 0 });
    setSelection({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
  };

  const activateSheet = (id: string) => {
    updateWorkbook((current) => ({ ...current, activeSheetId: id }));
    setActive({ row: 0, column: 0 });
    setSelection({ anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
    setSheetMenu(null);
  };

  const findMatches = useMemo(() => {
    const query = findText.trim().toLocaleLowerCase();
    if (!query) return [];
    return Object.entries(sheet.cells)
      .filter(([, cell]) => cellInput(cell).toLocaleLowerCase().includes(query))
      .map(([address]) => address)
      .sort((left, right) => {
        const a = left.match(/([A-Z]+)(\d+)/i)!;
        const b = right.match(/([A-Z]+)(\d+)/i)!;
        const columnA = a[1].toUpperCase().split("").reduce((sum, char) => sum * 26 + char.charCodeAt(0) - 64, 0);
        const columnB = b[1].toUpperCase().split("").reduce((sum, char) => sum * 26 + char.charCodeAt(0) - 64, 0);
        return Number(a[2]) - Number(b[2]) || columnA - columnB;
      });
  }, [findText, sheet.cells]);

  const navigateFind = (direction: number) => {
    if (!findMatches.length) return;
    const nextIndex = (findIndex + direction + findMatches.length) % findMatches.length;
    setFindIndex(nextIndex);
    const match = findMatches[nextIndex].match(/^([A-Z]+)(\d+)$/i)!;
    let column = 0;
    for (const char of match[1].toUpperCase()) column = column * 26 + char.charCodeAt(0) - 64;
    selectCell({ row: Number(match[2]) - 1, column: column - 1 });
  };

  const replaceCurrent = () => {
    const address = findMatches[findIndex];
    if (!address) return;
    const current = cellInput(sheet.cells[address]);
    const index = current.toLocaleLowerCase().indexOf(findText.toLocaleLowerCase());
    if (index < 0) return;
    commitInput(address, `${current.slice(0, index)}${replaceText}${current.slice(index + findText.length)}`);
  };

  const replaceAll = () => {
    if (!findText) return;
    const inputs = findMatches.map((address) => {
      const current = cellInput(sheet.cells[address]);
      const escaped = findText.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      return { address, input: current.replace(new RegExp(escaped, "gi"), replaceText) };
    });
    changeActiveSheet((current) => setCellInputs(current, inputs));
    setStatus(`Replaced in ${inputs.length} cells`);
  };

  const selectedBounds = {
    r1: Math.min(selection.anchor.row, selection.focus.row),
    c1: Math.min(selection.anchor.column, selection.focus.column),
    r2: Math.max(selection.anchor.row, selection.focus.row),
    c2: Math.max(selection.anchor.column, selection.focus.column),
  };

  const changeStructure = (op: "insertRow" | "deleteRow" | "insertColumn" | "deleteColumn") => {
    updateWorkbook((current) => recalculateWorkbook(withStructureChange(current, sheet.id, { op, index: op.includes("Row") ? selectedBounds.r1 : selectedBounds.c1, count: Math.max(1, op.includes("Row") ? selectedBounds.r2 - selectedBounds.r1 + 1 : selectedBounds.c2 - selectedBounds.c1 + 1) })));
  };

  const doSort = (ascending: boolean) => {
    const block = dataBlockAround(sheet, active.row, active.column);
    const firstDataRow = block.r2 > block.r1 ? block.r1 + 1 : block.r1;
    const range = rangeFromBounds(firstDataRow, block.c1, block.r2, block.c2);
    changeActiveSheet((current) => sortRange(current, range, active.column, ascending));
  };

  const toggleFilter = () => {
    if (sheet.autoFilter) {
      changeActiveSheet(clearAutoFilter);
      return;
    }
    const block = dataBlockAround(sheet, active.row, active.column);
    const range = rangeFromBounds(block.r1, block.c1, block.r2, block.c2);
    changeActiveSheet((current) => applyAutoFilter(current, range, filterText.trim() ? { [active.column]: filterText } : {}));
  };

  const toggleMerge = () => {
    const range = rangeFromBounds(selectedBounds.r1, selectedBounds.c1, selectedBounds.r2, selectedBounds.c2);
    changeActiveSheet((current) => current.merges?.some((merge) => boundsFromRange(merge)?.r1 === selectedBounds.r1 && boundsFromRange(merge)?.c1 === selectedBounds.c1)
      ? unmergeCells(current, range)
      : mergeCells(current, range));
  };

  const toggleFreeze = () => changeActiveSheet((current) => setFreeze(current, current.frozenRows || current.frozenColumns ? 0 : active.row, current.frozenRows || current.frozenColumns ? 0 : active.column));
  const fillSelection = (direction: "down" | "right") => {
    const source = direction === "down"
      ? { r1: selectedBounds.r1, c1: selectedBounds.c1, r2: Math.min(selectedBounds.r2, selectedBounds.r1 + 1), c2: selectedBounds.c2 }
      : { r1: selectedBounds.r1, c1: selectedBounds.c1, r2: selectedBounds.r2, c2: Math.min(selectedBounds.c2, selectedBounds.c1 + 1) };
    const target = { ...selectedBounds };
    changeActiveSheet((current) => fillRange(current, source, target));
  };

  const onPasteInputs = (inputs: Array<{ address: string; input: string }>) => changeActiveSheet((current) => setCellInputs(current, inputs));
  const resize = (kind: "row" | "column", index: number, size: number) => updateWorkbook((current) => withActiveSheet(current, (currentSheet) => kind === "row"
    ? { ...currentSheet, rowHeights: { ...currentSheet.rowHeights, [index]: Math.max(18, Math.min(400, size)) } }
    : { ...currentSheet, columnWidths: { ...currentSheet.columnWidths, [index]: Math.max(40, Math.min(520, size)) } }), false);

  const handleKeyDown = (event: React.KeyboardEvent<HTMLElement>) => {
    const command = event.ctrlKey || event.metaKey;
    if (command && event.key.toLowerCase() === "z") {
      event.preventDefault();
      dispatch({ type: event.shiftKey ? "redo" : "undo" });
    } else if (command && event.key.toLowerCase() === "y") {
      event.preventDefault();
      dispatch({ type: "redo" });
    } else if (command && event.key.toLowerCase() === "f") {
      event.preventDefault();
      setFindOpen(true);
      setReplaceOpen(false);
    } else if (command && event.key.toLowerCase() === "h") {
      event.preventDefault();
      setFindOpen(true);
      setReplaceOpen(true);
    } else if (command && event.key.toLowerCase() === "s") {
      event.preventDefault();
      void handleExport();
    } else if (command && event.key.toLowerCase() === "d") {
      event.preventDefault();
      fillSelection("down");
    } else if (command && event.key.toLowerCase() === "r") {
      event.preventDefault();
      fillSelection("right");
    }
  };

  const openSheetMenu = (event: React.MouseEvent, id: string) => {
    event.preventDefault();
    setSheetMenu({ id, x: Math.min(event.clientX, window.innerWidth - 210), y: Math.min(event.clientY, window.innerHeight - 220) });
  };

  const renameSheet = (id: string) => {
    const target = workbook.sheets.find((item) => item.id === id);
    const name = window.prompt("Worksheet name", target?.name ?? "Sheet");
    if (!name?.trim()) return;
    if (workbook.sheets.some((item) => item.id !== id && item.name.toLocaleLowerCase() === name.trim().toLocaleLowerCase())) {
      setStatus("Worksheet names must be unique");
      return;
    }
    updateWorkbook((current) => renameWorksheet(current, id, name));
  };

  const duplicateActiveSheet = (id: string) => {
    const next = duplicateSheet(workbook, id);
    dispatch({ type: "update", update: () => next });
    setSheetMenu(null);
  };

  const deleteActiveSheet = (id: string) => {
    if (workbook.sheets.length <= 1) return;
    if (!window.confirm("Delete this worksheet?")) return;
    updateWorkbook((current) => deleteWorksheet(current, id));
    setSheetMenu(null);
    setActive({ row: 0, column: 0 });
  };

  const displayed = formatCellValue(activeCell);
  const mergeLabel = sheet.merges?.some((merge) => boundsFromRange(merge)?.r1 === selectedBounds.r1 && boundsFromRange(merge)?.c1 === selectedBounds.c1) ? "Unmerge" : "Merge";

  return (
    <main className="app-shell" onKeyDown={handleKeyDown}>
      <header className="titlebar">
        <div className="brand-mark">G</div>
        <div className="title-stack"><strong>{workbook.name || "Gridline"}</strong><span>Spreadsheet workspace</span></div>
        <div className="title-spacer" />
        <button className="history-button" title="Undo (Ctrl+Z)" disabled={!history.past.length} onClick={() => dispatch({ type: "undo" })}>↶</button>
        <button className="history-button" title="Redo (Ctrl+Y)" disabled={!history.future.length} onClick={() => dispatch({ type: "redo" })}>↷</button>
        <span className="save-state"><span className="save-dot" /> Saved in this browser</span>
        <button className="avatar" aria-label="Profile">N</button>
      </header>

      <nav className="menu-row" aria-label="Workbook commands">
        <button className="menu-file" onClick={() => fileInputRef.current?.click()}>File</button>
        <button onClick={() => fileInputRef.current?.click()}>Open workbook</button>
        <button onClick={handleExport}>Export .xlsx</button>
        <button onClick={() => { dispatch({ type: "reset", workbook: createBlankWorkbook() }); setStatus("New workbook"); }}>New workbook</button>
        <input ref={fileInputRef} hidden type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onChange={(event) => void handleImport(event.target.files?.[0])} />
        <div className="menu-spacer" />
        <span className="file-hint">Autosaved locally · Ctrl+S exports a copy</span>
      </nav>

      <section className="ribbon" aria-label="Formatting toolbar">
        <div className="ribbon-group">
          <button className={`tool-button${activeCell?.style?.bold ? " pressed" : ""}`} title="Bold" aria-label="Bold" onClick={() => toggleStyle("bold")}><strong>B</strong></button>
          <button className={`tool-button italic-button${activeCell?.style?.italic ? " pressed" : ""}`} title="Italic" aria-label="Italic" onClick={() => toggleStyle("italic")}>I</button>
          <button className={`tool-button underline-button${activeCell?.style?.underline ? " pressed" : ""}`} title="Underline" aria-label="Underline" onClick={() => toggleStyle("underline")}>U</button>
          <button className={`tool-button strike-button${activeCell?.style?.strike ? " pressed" : ""}`} title="Strikethrough" aria-label="Strikethrough" onClick={() => toggleStyle("strike")}>S</button>
          <span className="tool-divider" />
          <label className="color-tool" title="Text color">A<input type="color" value={activeCell?.style?.color ?? "#202124"} onChange={(event) => applyStyle({ color: event.target.value })} /></label>
          <label className="color-tool fill-tool" title="Fill color"><span /> <input type="color" value={activeCell?.style?.fill ?? "#ffffff"} onChange={(event) => applyStyle({ fill: event.target.value })} /></label>
        </div>
        <div className="ribbon-group">
          <select aria-label="Font size" value={activeCell?.style?.fontSize ?? 11} onChange={(event) => applyStyle({ fontSize: Number(event.target.value) })}>
            {[9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32].map((size) => <option key={size} value={size}>{size}</option>)}
          </select>
          <select aria-label="Horizontal alignment" value={activeCell?.style?.align ?? "left"} onChange={(event) => applyStyle({ align: event.target.value as CellStyle["align"] })}>
            <option value="left">Align left</option><option value="center">Center</option><option value="right">Align right</option>
          </select>
          <button className={`tool-button${activeCell?.style?.wrap ? " pressed" : ""}`} title="Wrap text" onClick={() => toggleStyle("wrap")}>↵</button>
        </div>
        <div className="ribbon-group">
          <select aria-label="Number format" value={activeCell?.style?.numFmt ?? "General"} onChange={(event) => applyStyle({ numFmt: event.target.value })}>
            {NUMBER_FORMATS.map((format) => <option key={format} value={format}>{format === "General" ? "General" : format}</option>)}
          </select>
          <button className="tool-button" title="Clear contents" onClick={() => changeActiveSheet((current) => clearCells(current, rangeAddresses(selection), "contents"))}>⌫</button>
        </div>
        <div className="ribbon-group ribbon-status"><span className="format-summary">{displayed || "Ready"}</span></div>
      </section>

      <section className="featurebar" aria-label="Sheet and data tools">
        <button onClick={() => setFindOpen(true)}>Find</button>
        <button onClick={() => { setFindOpen(true); setReplaceOpen(true); }}>Replace</button>
        <span className="feature-divider" />
        <button onClick={() => changeStructure("insertRow")}>Insert row</button>
        <button onClick={() => changeStructure("deleteRow")}>Delete row</button>
        <button onClick={() => changeStructure("insertColumn")}>Insert column</button>
        <button onClick={() => changeStructure("deleteColumn")}>Delete column</button>
        <span className="feature-divider" />
        <button onClick={toggleMerge}>{mergeLabel} cells</button>
        <button onClick={toggleFreeze}>{sheet.frozenRows || sheet.frozenColumns ? "Unfreeze panes" : "Freeze panes"}</button>
        <button onClick={() => setFilterOpen((open) => !open)}>{sheet.autoFilter ? "Clear filter" : "Filter"}</button>
        <button onClick={() => doSort(true)}>Sort A→Z</button>
        <button onClick={() => doSort(false)}>Sort Z→A</button>
        <button onClick={() => fillSelection("down")}>Fill down</button>
        <button onClick={() => fillSelection("right")}>Fill right</button>
      </section>

      {filterOpen && <section className="filter-bar">
        <span>Filter column {addressFromIndexes(0, active.column).replace(/\d/g, "")}</span>
        <input aria-label="Filter criteria" placeholder="Value or >10, *text*" value={filterText} onChange={(event) => setFilterText(event.target.value)} onKeyDown={(event) => { if (event.key === "Enter") toggleFilter(); }} />
        <button className="primary-small" onClick={toggleFilter}>{sheet.autoFilter ? "Clear filter" : "Apply filter"}</button>
        <span className="filter-help">Use comparisons such as &gt;10 or wildcards such as *text*</span>
      </section>}

      <section className="formula-row" aria-label="Formula bar">
        <div className="name-box">{activeAddress}</div>
        <span className="fx-mark">fx</span>
        <input aria-label="Formula bar input" value={formulaDraft} onChange={(event) => setFormulaDraft(event.target.value)} onKeyDown={(event) => {
          if (event.key === "Enter") { commitInput(activeAddress, formulaDraft); selectCell({ row: active.row + 1, column: active.column }); }
          if (event.key === "Escape") setFormulaDraft(cellInput(activeCell));
        }} onBlur={() => { if (formulaDraft !== cellInput(activeCell)) commitInput(activeAddress, formulaDraft); }} />
      </section>

      {findOpen && <section className="find-panel" aria-label="Find and replace">
        <input ref={findInputRef} aria-label="Find text" placeholder="Find in this sheet" value={findText} onChange={(event) => { setFindText(event.target.value); setFindIndex(0); }} onKeyDown={(event) => { if (event.key === "Enter") navigateFind(event.shiftKey ? -1 : 1); if (event.key === "Escape") setFindOpen(false); }} />
        <span className="find-count">{findMatches.length ? `${Math.min(findIndex + 1, findMatches.length)} of ${findMatches.length}` : "0 results"}</span>
        <button title="Previous match" onClick={() => navigateFind(-1)}>↑</button>
        <button title="Next match" onClick={() => navigateFind(1)}>↓</button>
        {replaceOpen && <><input aria-label="Replace with" placeholder="Replace with" value={replaceText} onChange={(event) => setReplaceText(event.target.value)} /><button onClick={replaceCurrent}>Replace</button><button onClick={replaceAll}>Replace all</button></>}
        <button className="close-find" aria-label="Close find" onClick={() => { setFindOpen(false); setReplaceOpen(false); }}>×</button>
      </section>}

      <section className="sheet-area">
        <SpreadsheetGrid
          sheet={sheet}
          active={active}
          selection={selection}
          onSelect={selectCell}
          onInput={commitInput}
          onPasteInputs={onPasteInputs}
          onPasteMatrix={(targetRow, targetColumn, matrix, options) => changeActiveSheet((current) => pasteMatrix(current, targetRow, targetColumn, matrix, options))}
          onFillRange={(source, target) => changeActiveSheet((current) => fillRange(current, source, target))}
          onSelectRow={(row, extend) => { setActive({ row, column: 0 }); setSelection((current) => extend ? { ...current, focus: { row, column: sheet.columnCount - 1 } } : { anchor: { row, column: 0 }, focus: { row, column: sheet.columnCount - 1 } }); }}
          onSelectColumn={(column, extend) => { setActive({ row: 0, column }); setSelection((current) => extend ? { ...current, focus: { row: sheet.rowCount - 1, column } } : { anchor: { row: 0, column }, focus: { row: sheet.rowCount - 1, column } }); }}
          onSelectAll={() => { setActive({ row: 0, column: 0 }); setSelection({ anchor: { row: 0, column: 0 }, focus: { row: sheet.rowCount - 1, column: sheet.columnCount - 1 } }); }}
          onResizeColumn={(index, size) => resize("column", index, size)}
          onResizeRow={(index, size) => resize("row", index, size)}
        />
      </section>

      <footer className="bottom-bar">
        <div className="sheet-tabs">
          {workbook.sheets.map((item) => <button key={item.id} className={`sheet-tab${item.id === sheet.id ? " current" : ""}`} onClick={() => activateSheet(item.id)} onDoubleClick={() => renameSheet(item.id)} onContextMenu={(event) => openSheetMenu(event, item.id)}>{item.name}</button>)}
          <button className="add-sheet" title="Add worksheet" aria-label="Add worksheet" onClick={addSheet}>+</button>
        </div>
        <div className="status-text" role="status">{status}</div>
        <div className="zoom-control"><span>−</span><div /><span>100%</span><span>+</span></div>
      </footer>

      {sheetMenu && <div className="sheet-context-backdrop" onMouseDown={() => setSheetMenu(null)}>
        <div className="sheet-context-menu" style={{ left: sheetMenu.x, top: sheetMenu.y }} onMouseDown={(event) => event.stopPropagation()}>
          <button onClick={() => renameSheet(sheetMenu.id)}>Rename sheet</button>
          <button onClick={() => duplicateActiveSheet(sheetMenu.id)}>Duplicate sheet</button>
          <button onClick={() => { updateWorkbook((current) => moveWorksheet(current, sheetMenu.id, -1)); setSheetMenu(null); }}>Move left</button>
          <button onClick={() => { updateWorkbook((current) => moveWorksheet(current, sheetMenu.id, 1)); setSheetMenu(null); }}>Move right</button>
          <button className="danger-menu-item" disabled={workbook.sheets.length <= 1} onClick={() => deleteActiveSheet(sheetMenu.id)}>Delete sheet</button>
        </div>
      </div>}
    </main>
  );
}

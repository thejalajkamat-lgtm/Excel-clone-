import { useEffect, useMemo, useRef, useState } from "react";
import { addressFromIndexes, columnToLetters } from "../../model/address";
import { cellInput, type ClipboardMatrix } from "../../model/workbookActions";
import { formatCellValue } from "../../model/formatValue";
import { DEFAULT_COLUMN_WIDTH, DEFAULT_ROW_HEIGHT, type CellRange, type CellStyle, type Worksheet } from "../../model/types";

const ROW_HEADER_WIDTH = 52;
const COLUMN_HEADER_HEIGHT = 30;
const OVERSCAN = 4;
const BASE_FONT_SIZE = 13;
const FORMULA_FUNCTIONS = [
  { name: "SUM", syntax: "SUM(number1, [number2], ...)", description: "Adds numbers" },
  { name: "AVERAGE", syntax: "AVERAGE(number1, [number2], ...)", description: "Returns the arithmetic mean" },
  { name: "COUNT", syntax: "COUNT(value1, [value2], ...)", description: "Counts numeric cells" },
  { name: "COUNTA", syntax: "COUNTA(value1, [value2], ...)", description: "Counts non-empty cells" },
  { name: "MIN", syntax: "MIN(number1, [number2], ...)", description: "Returns the smallest number" },
  { name: "MAX", syntax: "MAX(number1, [number2], ...)", description: "Returns the largest number" },
  { name: "IF", syntax: "IF(test, value_if_true, value_if_false)", description: "Chooses a value based on a test" },
  { name: "SUMIF", syntax: "SUMIF(range, criteria, [sum_range])", description: "Adds cells that match a condition" },
  { name: "COUNTIF", syntax: "COUNTIF(range, criteria)", description: "Counts cells that match a condition" },
  { name: "IFERROR", syntax: "IFERROR(value, value_if_error)", description: "Replaces formula errors" },
  { name: "ROUND", syntax: "ROUND(number, digits)", description: "Rounds a number" },
  { name: "ABS", syntax: "ABS(number)", description: "Returns the absolute value" },
  { name: "AND", syntax: "AND(logical1, [logical2], ...)", description: "True if all tests are true" },
  { name: "OR", syntax: "OR(logical1, [logical2], ...)", description: "True if any test is true" },
  { name: "VLOOKUP", syntax: "VLOOKUP(value, table, column, [exact])", description: "Looks up a value vertically" },
];

export type Point = { row: number; column: number };
export type Selection = { anchor: Point; focus: Point };
export type GridContextMenu = { x: number; y: number; kind: "cell" | "row" | "column" | "filter"; row: number; column: number };

export function selectionBounds(selection: Selection): CellRange {
  return {
    r1: Math.min(selection.anchor.row, selection.focus.row),
    r2: Math.max(selection.anchor.row, selection.focus.row),
    c1: Math.min(selection.anchor.column, selection.focus.column),
    c2: Math.max(selection.anchor.column, selection.focus.column),
  };
}

type Drag = { kind: "row" | "column"; index: number; start: number; size: number };

type Props = {
  sheet: Worksheet;
  active: Point;
  selection: Selection;
  zoom: number;
  showFormulas: boolean;
  showGridlines: boolean;
  cutRange: CellRange | null;
  onSelect: (point: Point, extend?: boolean) => void;
  onSelectAll: () => void;
  onSelectRegion: (bounds: CellRange) => void;
  onInput: (address: string, input: string) => void;
  onClear: (addresses: string[]) => void;
  onPasteInputs: (inputs: Array<{ address: string; input: string }>) => void;
  onPasteMatrix: (target: Point, matrix: ClipboardMatrix, options?: { valuesOnly?: boolean; formatsOnly?: boolean }) => void;
  onResizeColumn: (index: number, width: number) => void;
  onResizeRow: (index: number, height: number) => void;
  onFill: (source: CellRange, target: CellRange) => void;
  onCopied: (matrix: ClipboardMatrix, cutRange: CellRange | null) => void;
  onContextMenu: (info: GridContextMenu) => void;
};

function offsets(count: number, sizeAt: (index: number) => number): number[] {
  const result = [0];
  for (let index = 0; index < count; index += 1) result.push(result[index] + sizeAt(index));
  return result;
}

function lowerBound(values: number[], target: number): number {
  let low = 0;
  let high = values.length - 1;
  while (low < high) {
    const middle = Math.floor((low + high) / 2);
    if (values[middle + 1] <= target) low = middle + 1;
    else high = middle;
  }
  return Math.min(low, values.length - 1);
}

function pointInBounds(point: Point, bounds: CellRange): boolean {
  return point.row >= bounds.r1 && point.row <= bounds.r2 && point.column >= bounds.c1 && point.column <= bounds.c2;
}

function boxShadowFor(style: CellStyle | undefined): string | undefined {
  const border = style?.border;
  if (!border) return undefined;
  const width = (side: keyof NonNullable<CellStyle["border"]>): number => {
    const value = border[side]?.style;
    return value === "thick" ? 3 : value === "medium" ? 2 : 1;
  };
  const color = (side: keyof NonNullable<CellStyle["border"]>): string => border[side]?.color ?? "#494949";
  const parts: string[] = [];
  if (border.top) parts.push(`inset 0 ${width("top")}px 0 0 ${color("top")}`);
  if (border.bottom) parts.push(`inset 0 -${width("bottom")}px 0 0 ${color("bottom")}`);
  if (border.left) parts.push(`inset ${width("left")}px 0 0 0 ${color("left")}`);
  if (border.right) parts.push(`inset -${width("right")}px 0 0 0 ${color("right")}`);
  return parts.join(", ") || undefined;
}

export function SpreadsheetGrid({
  sheet, active, selection, zoom, showFormulas, showGridlines, cutRange,
  onSelect, onSelectAll, onSelectRegion, onInput, onClear, onPasteInputs, onPasteMatrix,
  onResizeColumn, onResizeRow, onFill, onCopied, onContextMenu,
}: Props) {
  const scrollRef = useRef<HTMLDivElement>(null);
  const editRef = useRef<HTMLInputElement>(null);
  const [viewport, setViewport] = useState({ width: 800, height: 500, scrollLeft: 0, scrollTop: 0 });
  const [editing, setEditing] = useState<{ address: string; value: string } | null>(null);
  const [drag, setDrag] = useState<Drag | null>(null);
  const [resizeGuide, setResizeGuide] = useState<number | null>(null);
  const [fillDrag, setFillDrag] = useState<{ source: CellRange; target: CellRange } | null>(null);
  const [headerDrag, setHeaderDrag] = useState<{ axis: "row" | "column"; from: number; to: number } | null>(null);
  const [suggestionIndex, setSuggestionIndex] = useState(0);
  const selectDragging = useRef(false);
  const selectingHeader = useRef(false);
  const formulaReferenceStart = useRef<Point | null>(null);
  const formulaReferenceEnd = useRef<Point | null>(null);
  const formulaCaret = useRef(0);

  const hiddenRows = useMemo(() => new Set(sheet.autoFilter?.hidden ?? []), [sheet.autoFilter]);
  const rowSizeAt = (index: number): number => hiddenRows.has(index) ? 0 : (sheet.rowHeights[index] ?? DEFAULT_ROW_HEIGHT) * zoom;
  const columnSizeAt = (index: number): number => (sheet.columnWidths[index] ?? DEFAULT_COLUMN_WIDTH) * zoom;
  const rowOffsets = useMemo(() => offsets(sheet.rowCount, rowSizeAt), [sheet.rowCount, sheet.rowHeights, zoom, hiddenRows]);
  const columnOffsets = useMemo(() => offsets(sheet.columnCount, columnSizeAt), [sheet.columnCount, sheet.columnWidths, zoom]);

  const activeAddress = addressFromIndexes(active.row, active.column);
  const bounds = selectionBounds(selection);
  const frozenRows = Math.max(0, Math.min(sheet.frozenRows ?? 0, sheet.rowCount - 1));
  const frozenColumns = Math.max(0, Math.min(sheet.frozenColumns ?? 0, sheet.columnCount - 1));

  const formulaSuggestions = useMemo(() => {
    if (!editing?.value.startsWith("=")) return [];
    const cursor = editRef.current?.selectionStart ?? editing.value.length;
    const formulaBeforeCaret = editing.value.slice(1, cursor);
    const lastOpen = formulaBeforeCaret.lastIndexOf("(");
    const lastClose = formulaBeforeCaret.lastIndexOf(")");
    if (lastOpen > lastClose) return [];
    const partial = /([A-Za-z][A-Za-z0-9.]*)$/.exec(formulaBeforeCaret)?.[1]?.toUpperCase() ?? "";
    const canShow = formulaBeforeCaret.trim() === "" || partial.length > 0 || /[=+\-*/^&(,]\s*$/.test(formulaBeforeCaret);
    if (!canShow) return [];
    return FORMULA_FUNCTIONS.filter((item) => item.name.startsWith(partial)).slice(0, 8);
  }, [editing?.value]);

  useEffect(() => setSuggestionIndex(0), [editing?.value]);

  const mergeInfo = useMemo(() => {
    const start = new Map<string, CellRange>();
    const covered = new Set<string>();
    for (const merge of sheet.merges ?? []) {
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
      if (!a || !b) continue;
      const range: CellRange = { r1: Math.min(a.row, b.row), r2: Math.max(a.row, b.row), c1: Math.min(a.column, b.column), c2: Math.max(a.column, b.column) };
      start.set(addressFromIndexes(range.r1, range.c1), range);
      for (let row = range.r1; row <= range.r2; row += 1) {
        for (let column = range.c1; column <= range.c2; column += 1) {
          if (row !== range.r1 || column !== range.c1) covered.add(`${row}:${column}`);
        }
      }
    }
    return { start, covered };
  }, [sheet.merges]);

  const visible = useMemo(() => {
    const top = Math.max(0, viewport.scrollTop - COLUMN_HEADER_HEIGHT);
    const left = Math.max(0, viewport.scrollLeft - ROW_HEADER_WIDTH);
    const firstRow = Math.max(0, lowerBound(rowOffsets, top) - OVERSCAN);
    const firstColumn = Math.max(0, lowerBound(columnOffsets, left) - OVERSCAN);
    const lastRow = Math.min(sheet.rowCount - 1, lowerBound(rowOffsets, top + viewport.height) + OVERSCAN);
    const lastColumn = Math.min(sheet.columnCount - 1, lowerBound(columnOffsets, left + viewport.width) + OVERSCAN);
    return { firstRow, lastRow, firstColumn, lastColumn };
  }, [columnOffsets, rowOffsets, sheet.columnCount, sheet.rowCount, viewport]);

  const lastUsed = useMemo(() => {
    let maxRow = 0;
    let maxColumn = 0;
    for (const address of Object.keys(sheet.cells)) {
      const match = /^([A-Z]{1,3})([1-9]\d*)$/i.exec(address);
      if (!match) continue;
      let column = 0;
      for (const char of match[1].toUpperCase()) column = column * 26 + char.charCodeAt(0) - 64;
      maxRow = Math.max(maxRow, Number(match[2]) - 1);
      maxColumn = Math.max(maxColumn, column - 1);
    }
    return { row: maxRow, column: maxColumn };
  }, [sheet.cells]);

  useEffect(() => {
    const element = scrollRef.current;
    if (!element) return;
    const update = () => setViewport({ width: element.clientWidth, height: element.clientHeight, scrollLeft: element.scrollLeft, scrollTop: element.scrollTop });
    update();
    const observer = new ResizeObserver(update);
    observer.observe(element);
    element.addEventListener("scroll", update);
    return () => {
      observer.disconnect();
      element.removeEventListener("scroll", update);
    };
  }, []);

  useEffect(() => {
    if (editing) editRef.current?.focus();
  }, [editing?.address]);

  useEffect(() => {
    const element = scrollRef.current;
    if (!element || editing) return;
    const frozenHeight = rowOffsets[frozenRows] ?? 0;
    const frozenWidth = columnOffsets[frozenColumns] ?? 0;
    const top = COLUMN_HEADER_HEIGHT + rowOffsets[active.row];
    const bottom = top + rowSizeAt(active.row);
    const left = ROW_HEADER_WIDTH + columnOffsets[active.column];
    const right = left + columnSizeAt(active.column);
    if (top < element.scrollTop + COLUMN_HEADER_HEIGHT + frozenHeight) element.scrollTop = top - COLUMN_HEADER_HEIGHT - (active.row < frozenRows ? 0 : frozenHeight);
    if (bottom > element.scrollTop + element.clientHeight) element.scrollTop = bottom - element.clientHeight;
    if (left < element.scrollLeft + ROW_HEADER_WIDTH + frozenWidth) element.scrollLeft = left - ROW_HEADER_WIDTH - (active.column < frozenColumns ? 0 : frozenWidth);
    if (right > element.scrollLeft + element.clientWidth) element.scrollLeft = right - element.clientWidth;
  }, [active, columnOffsets, editing, frozenColumns, frozenRows, rowOffsets, columnSizeAt, rowSizeAt]);

  useEffect(() => {
    if (!selectDragging.current && !fillDrag && !headerDrag) return;
    const stop = () => {
      selectDragging.current = false;
      selectingHeader.current = false;
      if (fillDrag) {
        if (fillDrag.target.r1 !== fillDrag.source.r1 || fillDrag.target.r2 !== fillDrag.source.r2 || fillDrag.target.c1 !== fillDrag.source.c1 || fillDrag.target.c2 !== fillDrag.source.c2) {
          onFill(fillDrag.source, fillDrag.target);
        }
        setFillDrag(null);
      }
      setHeaderDrag(null);
    };
    window.addEventListener("pointerup", stop, { once: true });
    return () => window.removeEventListener("pointerup", stop);
  }, [fillDrag, headerDrag, onFill]);

  const pointFromEvent = (event: React.PointerEvent | React.MouseEvent): Point => {
    const element = scrollRef.current;
    if (!element) return active;
    const rect = element.getBoundingClientRect();
    const x = event.clientX - rect.left + element.scrollLeft - ROW_HEADER_WIDTH;
    const y = event.clientY - rect.top + element.scrollTop - COLUMN_HEADER_HEIGHT;
    return {
      row: Math.max(0, Math.min(sheet.rowCount - 1, lowerBound(rowOffsets, Math.max(0, y)))),
      column: Math.max(0, Math.min(sheet.columnCount - 1, lowerBound(columnOffsets, Math.max(0, x)))),
    };
  };

  const commit = () => {
    if (!editing) return;
    onInput(editing.address, editing.value);
    setEditing(null);
  };

  const beginEdit = (address = activeAddress, initial?: string) => {
    setEditing({ address, value: initial ?? cellInput(sheet.cells[address]) });
  };

  const chooseFormulaSuggestion = (name: string) => {
    if (!editing) return;
    const input = editRef.current;
    const cursor = input?.selectionStart ?? editing.value.length;
    const before = editing.value.slice(0, cursor);
    const after = editing.value.slice(input?.selectionEnd ?? cursor);
    const token = /[A-Za-z][A-Za-z0-9.]*$/.exec(before)?.[0] ?? "";
    const start = cursor - token.length;
    const next = `${before.slice(0, start)}${name}(${after}`;
    const nextCursor = start + name.length + 1;
    setEditing({ ...editing, value: next });
    requestAnimationFrame(() => {
      editRef.current?.focus();
      editRef.current?.setSelectionRange(nextCursor, nextCursor);
    });
  };

  const startFormulaReference = (point: Point) => {
    if (!editing?.value.startsWith("=")) return false;
    formulaCaret.current = editRef.current?.selectionStart ?? editing.value.length;
    formulaReferenceStart.current = point;
    formulaReferenceEnd.current = point;
    selectDragging.current = true;
    onSelect(point);
    return true;
  };

  const finishFormulaReference = () => {
    const start = formulaReferenceStart.current;
    if (!start || !editing?.value.startsWith("=")) return;
    const end = formulaReferenceEnd.current ?? start;
    const range = `${addressFromIndexes(Math.min(start.row, end.row), Math.min(start.column, end.column))}:${addressFromIndexes(Math.max(start.row, end.row), Math.max(start.column, end.column))}`;
    const input = editRef.current;
    const cursor = Math.min(formulaCaret.current, editing.value.length);
    const selectionEnd = input?.selectionEnd ?? cursor;
    const closesFunction = /(?:SUM|AVERAGE|COUNT|COUNTA|MIN|MAX)\($/i.test(editing.value.slice(0, cursor));
    const closingParen = closesFunction ? ")" : "";
    const next = `${editing.value.slice(0, cursor)}${range}${closingParen}${editing.value.slice(selectionEnd)}`;
    const nextCursor = cursor + range.length;
    setEditing({ ...editing, value: next });
    formulaReferenceStart.current = null;
    formulaReferenceEnd.current = null;
    selectDragging.current = false;
    requestAnimationFrame(() => {
      editRef.current?.focus();
      editRef.current?.setSelectionRange(nextCursor, nextCursor);
    });
  };

  const handleKeyDown = (event: React.KeyboardEvent<HTMLDivElement>) => {
    if (editing) return;
    const move = (row: number, column: number, extend: boolean): void => {
      event.preventDefault();
      onSelect({
        row: Math.max(0, Math.min(sheet.rowCount - 1, row)),
        column: Math.max(0, Math.min(sheet.columnCount - 1, column)),
      }, extend);
    };
    if (event.key === "F2") { event.preventDefault(); beginEdit(); return; }
    if (event.ctrlKey && event.key.toLowerCase() === "a") { event.preventDefault(); onSelectAll(); return; }
    if (event.ctrlKey && event.key === "Home") { move(0, 0, false); return; }
    if (event.ctrlKey && event.key === "End") { move(lastUsed.row, lastUsed.column, false); return; }
    if (event.key === "Home") { move(active.row, 0, false); return; }
    if (event.key === "End") { move(active.row, lastUsed.column, false); return; }
    if (event.key === "PageDown") { move(active.row + Math.floor(viewport.height / Math.max(1, DEFAULT_ROW_HEIGHT * zoom)) - 1, active.column, event.shiftKey); return; }
    if (event.key === "PageUp") { move(active.row - Math.floor(viewport.height / Math.max(1, DEFAULT_ROW_HEIGHT * zoom)) + 1, active.column, event.shiftKey); return; }
    if (event.key === "Enter" || event.key === "Tab" || ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(event.key)) {
      const deltaRow = event.key === "Enter" || event.key === "ArrowDown" ? 1 : event.key === "ArrowUp" ? -1 : 0;
      const deltaColumn = event.key === "Tab" || event.key === "ArrowRight" ? 1 : event.key === "ArrowLeft" ? -1 : 0;
      const sign = event.shiftKey ? -1 : 1;
      move(active.row + deltaRow * sign, active.column + deltaColumn * sign, event.shiftKey && event.key !== "Enter" && event.key !== "Tab");
      return;
    }
    if (event.key === "Backspace" || event.key === "Delete") {
      event.preventDefault();
      const addresses: string[] = [];
      for (let row = bounds.r1; row <= bounds.r2; row += 1) {
        for (let column = bounds.c1; column <= bounds.c2; column += 1) addresses.push(addressFromIndexes(row, column));
      }
      onClear(addresses);
      return;
    }
    if (event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey) {
      beginEdit(activeAddress, event.key);
    }
  };

  const buildMatrix = (range: CellRange): ClipboardMatrix => {
    const rows: ClipboardMatrix["rows"] = [];
    for (let row = range.r1; row <= range.r2; row += 1) {
      const line: ClipboardMatrix["rows"][number] = [];
      for (let column = range.c1; column <= range.c2; column += 1) {
        const cell = sheet.cells[addressFromIndexes(row, column)];
        line.push({ input: cellInput(cell), ...(cell?.style ? { style: { ...cell.style } } : {}) });
      }
      rows.push(line);
    }
    return { origin: { row: range.r1, column: range.c1 }, rows };
  };

  const handleCopy = (event: React.ClipboardEvent<HTMLDivElement>, cut = false) => {
    const matrix = buildMatrix(bounds);
    const text: string[] = [];
    for (let row = bounds.r1; row <= bounds.r2; row += 1) {
      const line: string[] = [];
      for (let column = bounds.c1; column <= bounds.c2; column += 1) {
        line.push(formatCellValue(sheet.cells[addressFromIndexes(row, column)]));
      }
      text.push(line.join("\t"));
    }
    event.clipboardData.setData("text/plain", text.join("\n"));
    event.clipboardData.setData("application/x-gridline-cells", JSON.stringify({ matrix, cut: cut ? bounds : null }));
    onCopied(matrix, cut ? bounds : null);
    event.preventDefault();
  };

  const handleCut = (event: React.ClipboardEvent<HTMLDivElement>) => handleCopy(event, true);

  const handlePaste = (event: React.ClipboardEvent<HTMLDivElement>) => {
    const custom = event.clipboardData.getData("application/x-gridline-cells");
    if (custom) {
      try {
        const payload = JSON.parse(custom) as { matrix: ClipboardMatrix; cut: CellRange | null };
        onPasteMatrix(active, payload.matrix);
        if (payload.cut) {
          const addresses: string[] = [];
          for (let row = payload.cut.r1; row <= payload.cut.r2; row += 1) {
            for (let column = payload.cut.c1; column <= payload.cut.c2; column += 1) addresses.push(addressFromIndexes(row, column));
          }
          onClear(addresses);
        }
        event.preventDefault();
        return;
      } catch { /* fall through to plain text */ }
    }
    const text = event.clipboardData.getData("text/plain");
    if (!text) return;
    const lines = text.replace(/\r/g, "").split("\n");
    if (lines.at(-1) === "") lines.pop();
    const inputs = lines.flatMap((line, rowOffset) =>
      line.split("\t").map((input, columnOffset) => ({ address: addressFromIndexes(active.row + rowOffset, active.column + columnOffset), input })),
    );
    onPasteInputs(inputs);
    event.preventDefault();
  };

  const handlePointerMove = (event: React.PointerEvent<HTMLDivElement>) => {
    if (selectDragging.current) {
      const point = pointFromEvent(event);
      onSelect(point, true);
      if (formulaReferenceStart.current) formulaReferenceEnd.current = point;
    }
    if (fillDrag) {
      const point = pointFromEvent(event);
      let target: CellRange = fillDrag.source;
      if (point.row > fillDrag.source.r2) target = { ...fillDrag.source, r2: point.row };
      else if (point.row < fillDrag.source.r1) target = { ...fillDrag.source, r1: point.row };
      else if (point.column > fillDrag.source.c2) target = { ...fillDrag.source, c2: point.column };
      else if (point.column < fillDrag.source.c1) target = { ...fillDrag.source, c1: point.column };
      setFillDrag({ ...fillDrag, target });
    }
    if (headerDrag) {
      const point = pointFromEvent(event);
      setHeaderDrag({ ...headerDrag, to: headerDrag.axis === "row" ? point.row : point.column });
    }
    if (!drag) return;
    const current = drag.size + (drag.kind === "column" ? event.clientX - drag.start : event.clientY - drag.start);
    setResizeGuide(current);
    if (drag.kind === "column") onResizeColumn(drag.index, current / zoom);
    else onResizeRow(drag.index, current / zoom);
  };

  const endResize = () => { setDrag(null); setResizeGuide(null); };
  const handleGridPointerUp = () => {
    endResize();
    finishFormulaReference();
  };
  const beginResize = (event: React.PointerEvent, kind: Drag["kind"], index: number, size: number) => {
    event.preventDefault();
    event.stopPropagation();
    setDrag({ kind, index, start: kind === "column" ? event.clientX : event.clientY, size: size * zoom });
  };

  const selectCell = (point: Point, event: React.MouseEvent | React.PointerEvent) => {
    const merge = mergeInfo.start.get(addressFromIndexes(point.row, point.column));
    const target = merge ? { row: merge.r1, column: merge.c1 } : point;
    if (event.button === 2 && pointInBounds({ row: target.row, column: target.column }, bounds)) return;
    onSelect(target, event.shiftKey);
    selectDragging.current = event.button === 0;
    scrollRef.current?.focus();
  };

  const selectRegionFromHeaders = (axis: "row" | "column", from: number, to: number): void => {
    if (axis === "row") onSelectRegion({ r1: Math.min(from, to), r2: Math.max(from, to), c1: 0, c2: sheet.columnCount - 1 });
    else onSelectRegion({ r1: 0, r2: sheet.rowCount - 1, c1: Math.min(from, to), c2: Math.max(from, to) });
  };

  const cellStyleFor = (address: string): React.CSSProperties => {
    const cell = sheet.cells[address];
    const style = cell?.style;
    const fontSize = (style?.fontSize ?? BASE_FONT_SIZE) * zoom;
    return {
      fontWeight: style?.bold ? 700 : 400,
      fontStyle: style?.italic ? "italic" : "normal",
      textDecoration: [style?.underline ? "underline" : "", style?.strike ? "line-through" : ""].filter(Boolean).join(" ") || undefined,
      fontFamily: style?.fontFamily,
      fontSize,
      color: style?.color,
      backgroundColor: style?.fill,
      textAlign: style?.align ?? "left",
      whiteSpace: style?.wrap ? "pre-wrap" : "nowrap",
      boxShadow: boxShadowFor(style),
    };
  };

  const renderCell = (row: number, column: number, overlay = false) => {
    const address = addressFromIndexes(row, column);
    if (mergeInfo.covered.has(`${row}:${column}`)) return null;
    const merge = mergeInfo.start.get(address);
    const width = merge
      ? columnOffsets[merge.c2 + 1] - columnOffsets[merge.c1]
      : columnSizeAt(column);
    const height = merge
      ? rowOffsets[merge.r2 + 1] - rowOffsets[merge.r1]
      : rowSizeAt(row);
    if (height <= 0 || width <= 0) return null;
    const style = cellStyleFor(address);
    const vAlign = sheet.cells[address]?.style?.vAlign ?? "middle";
    return (
      <div
        key={`${overlay ? "o" : "c"}-${address}`}
        className="grid-cell"
        style={{
          left: overlay ? undefined : ROW_HEADER_WIDTH + columnOffsets[column],
          top: overlay ? undefined : COLUMN_HEADER_HEIGHT + rowOffsets[row],
          width, height,
          display: "flex",
          alignItems: vAlign === "top" ? "flex-start" : vAlign === "bottom" ? "flex-end" : "center",
          ...style,
          ...(overlay ? { position: "absolute" as const, left: undefined, top: undefined } : {}),
        }}
        onMouseDown={(event) => {
          event.preventDefault();
          if (address !== editing?.address && startFormulaReference({ row, column })) return;
          selectCell({ row, column }, event);
        }}
        onDoubleClick={() => { onSelect({ row, column }); beginEdit(address); }}
        onContextMenu={(event) => {
          event.preventDefault();
          if (!pointInBounds({ row, column }, bounds)) onSelect({ row, column });
          onContextMenu({ x: event.clientX, y: event.clientY, kind: "cell", row, column });
        }}
        title={address}
      >
        {editing?.address === address && !overlay ? <input
          ref={editRef}
          className="cell-editor"
          value={editing.value}
          onChange={(event) => setEditing({ address, value: event.target.value })}
          onBlur={commit}
          onKeyDown={(event) => {
            event.stopPropagation();
            if (formulaSuggestions.length && (event.key === "ArrowDown" || event.key === "ArrowUp")) {
              event.preventDefault();
              const direction = event.key === "ArrowDown" ? 1 : -1;
              setSuggestionIndex((current) => (current + direction + formulaSuggestions.length) % formulaSuggestions.length);
              return;
            }
            if (formulaSuggestions.length && (event.key === "Enter" || event.key === "Tab")) {
              event.preventDefault();
              chooseFormulaSuggestion(formulaSuggestions[suggestionIndex].name);
              return;
            }
            if (event.key === "Enter" || event.key === "Tab") {
              event.preventDefault();
              commit();
              onSelect({
                row: active.row + (event.key === "Enter" ? (event.shiftKey ? -1 : 1) : 0),
                column: active.column + (event.key === "Tab" ? (event.shiftKey ? -1 : 1) : 0),
              });
            } else if (event.key === "Escape") {
              setEditing(null);
            }
          }}
        /> : <span style={{ flex: 1 }}>{showFormulas && sheet.cells[address]?.formula !== undefined ? `=${sheet.cells[address].formula}` : formatCellValue(sheet.cells[address])}</span>}
      </div>
    );
  };

  const outlineStyle = (range: CellRange): React.CSSProperties => ({
    left: ROW_HEADER_WIDTH + columnOffsets[range.c1] - 1,
    top: COLUMN_HEADER_HEIGHT + rowOffsets[range.r1] - 1,
    width: columnOffsets[range.c2 + 1] - columnOffsets[range.c1] + 1,
    height: rowOffsets[range.r2 + 1] - rowOffsets[range.r1] + 1,
  });

  const filter = sheet.autoFilter;
  const fillHandleLeft = ROW_HEADER_WIDTH + columnOffsets[bounds.c2 + 1] - 4;
  const fillHandleTop = COLUMN_HEADER_HEIGHT + rowOffsets[bounds.r2 + 1] - 4;

  return (
    <div className="grid-wrap">
      <div
      className={`grid-scroll${showGridlines ? "" : " no-gridlines"}`}
        ref={scrollRef}
        tabIndex={0}
        onKeyDown={handleKeyDown}
        onCopy={handleCopy}
        onCut={handleCut}
        onPaste={handlePaste}
        onPointerMove={handlePointerMove}
        onPointerUp={handleGridPointerUp}
        onPointerCancel={handleGridPointerUp}
        aria-label="Spreadsheet grid"
      >
        <div className="grid-canvas" style={{ width: ROW_HEADER_WIDTH + columnOffsets.at(-1)!, height: COLUMN_HEADER_HEIGHT + rowOffsets.at(-1)! }}>
          <div className="grid-corner" onMouseDown={(event) => { event.preventDefault(); onSelectAll(); }} onContextMenu={(event) => { event.preventDefault(); onContextMenu({ x: event.clientX, y: event.clientY, kind: "column", row: 0, column: 0 }); }} />
          {Array.from({ length: visible.lastColumn - visible.firstColumn + 1 }, (_, offset) => {
            const column = visible.firstColumn + offset;
            const width = columnSizeAt(column);
            return <div key={`col-${column}`} className="column-heading" style={{ left: ROW_HEADER_WIDTH + columnOffsets[column], width }}
              onMouseDown={(event) => {
                if (event.button !== 0) return;
                event.preventDefault();
                selectingHeader.current = true;
                setHeaderDrag({ axis: "column", from: column, to: column });
                selectRegionFromHeaders("column", column, column);
              }}
              onContextMenu={(event) => { event.preventDefault(); onContextMenu({ x: event.clientX, y: event.clientY, kind: "column", row: active.row, column }); }}
            >
              {columnToLetters(column)}
              {filter && column >= filter.range.c1 && column <= filter.range.c2 && <span
                className="filter-button"
                onPointerDown={(event) => event.stopPropagation()}
                onClick={(event) => { event.stopPropagation(); onContextMenu({ x: event.clientX, y: event.clientY, kind: "filter", row: filter.range.r1, column }); }}
              >▼</span>}
              <span className="resize-handle column-resize" onPointerDown={(event) => beginResize(event, "column", column, sheet.columnWidths[column] ?? DEFAULT_COLUMN_WIDTH)} />
            </div>;
          })}
          {Array.from({ length: visible.lastRow - visible.firstRow + 1 }, (_, offset) => {
            const row = visible.firstRow + offset;
            const height = rowSizeAt(row);
            if (height <= 0) return null;
            return <div key={`row-${row}`} className="row-heading" style={{ top: COLUMN_HEADER_HEIGHT + rowOffsets[row], height }}
              onMouseDown={(event) => {
                if (event.button !== 0) return;
                event.preventDefault();
                selectingHeader.current = true;
                setHeaderDrag({ axis: "row", from: row, to: row });
                selectRegionFromHeaders("row", row, row);
              }}
              onContextMenu={(event) => { event.preventDefault(); onContextMenu({ x: event.clientX, y: event.clientY, kind: "row", row, column: active.column }); }}
            >
              {row + 1}
              <span className="resize-handle row-resize" onPointerDown={(event) => beginResize(event, "row", row, sheet.rowHeights[row] ?? DEFAULT_ROW_HEIGHT)} />
            </div>;
          })}
          {Array.from({ length: visible.lastRow - visible.firstRow + 1 }, (_, rowOffset) => {
            const row = visible.firstRow + rowOffset;
            return Array.from({ length: visible.lastColumn - visible.firstColumn + 1 }, (_, columnOffset) => {
              const column = visible.firstColumn + columnOffset;
              return mergeInfo.covered.has(`${row}:${column}`) ? null : renderCell(row, column);
            });
          })}
          {formulaSuggestions.length > 0 && editing && <div
            className="formula-autocomplete"
            style={{ left: ROW_HEADER_WIDTH + columnOffsets[active.column], top: COLUMN_HEADER_HEIGHT + rowOffsets[active.row] + rowSizeAt(active.row) }}
            onPointerDown={(event) => event.preventDefault()}
          >
            {formulaSuggestions.map((item, index) => <button key={item.name} className={index === suggestionIndex ? "selected" : ""} onClick={() => chooseFormulaSuggestion(item.name)}>
              <strong>{item.name}</strong><span>{item.syntax}</span><small>{item.description}</small>
            </button>)}
            <div className="formula-autocomplete-tip">Use arrows and Enter, or drag over cells to insert a reference.</div>
          </div>}
          <div className="selection-outline" style={outlineStyle(bounds)} />
          {cutRange && <div className="cut-outline" style={outlineStyle(cutRange)} />}
          {fillDrag && fillDrag.target !== fillDrag.source && <div className="fill-ghost" style={outlineStyle(fillDrag.target)} />}
          {!editing && <div
            className="fill-handle"
            style={{ left: fillHandleLeft, top: fillHandleTop }}
            onPointerDown={(event) => {
              event.preventDefault();
              event.stopPropagation();
              setFillDrag({ source: bounds, target: bounds });
            }}
          />}
          {headerDrag && <div
            className="selection-outline"
            style={outlineStyle(headerDrag.axis === "row"
              ? { r1: Math.min(headerDrag.from, headerDrag.to), r2: Math.max(headerDrag.from, headerDrag.to), c1: 0, c2: sheet.columnCount - 1 }
              : { r1: 0, r2: sheet.rowCount - 1, c1: Math.min(headerDrag.from, headerDrag.to), c2: Math.max(headerDrag.from, headerDrag.to) })}
          />}
        </div>
        {drag && resizeGuide !== null && <div className={`resize-guide ${drag.kind}`} style={drag.kind === "column" ? { left: ROW_HEADER_WIDTH + columnOffsets[drag.index] + resizeGuide, top: viewport.scrollTop, height: viewport.height } : { top: COLUMN_HEADER_HEIGHT + rowOffsets[drag.index] + resizeGuide, left: viewport.scrollLeft, width: viewport.width }} />}
      </div>
      {(frozenRows > 0 || frozenColumns > 0) && <div className="freeze-overlay">
        {frozenRows > 0 && <>
          <div className="freeze-strip frozen-rows" style={{ height: rowOffsets[frozenRows] }}>
            {Array.from({ length: frozenRows }, (_, row) =>
              Array.from({ length: visible.lastColumn - visible.firstColumn + 1 }, (_, offset) => {
                const column = visible.firstColumn + offset;
                return <div key={`fr-${row}-${column}`} style={{ position: "absolute", top: rowOffsets[row], left: ROW_HEADER_WIDTH + columnOffsets[column] - viewport.scrollLeft, width: columnSizeAt(column), height: rowSizeAt(row) }}>
                  {renderCell(row, column, true)}
                </div>;
              }))}
          </div>
          <div className="freeze-strip frozen-row-headers" style={{ height: rowOffsets[frozenRows] }}>
            {Array.from({ length: frozenRows }, (_, row) => <div key={`frh-${row}`} className="row-heading" style={{ position: "absolute", top: rowOffsets[row], left: 0, width: ROW_HEADER_WIDTH, height: rowSizeAt(row) }} onMouseDown={(event) => { event.preventDefault(); selectRegionFromHeaders("row", row, row); }}>{row + 1}</div>)}
          </div>
        </>}
        {frozenColumns > 0 && <>
          <div className="freeze-strip frozen-columns" style={{ width: columnOffsets[frozenColumns] }}>
            {Array.from({ length: frozenColumns }, (_, column) =>
              Array.from({ length: visible.lastRow - visible.firstRow + 1 }, (_, offset) => {
                const row = visible.firstRow + offset;
                if (rowSizeAt(row) <= 0) return null;
                return <div key={`fc-${row}-${column}`} style={{ position: "absolute", left: columnOffsets[column], top: COLUMN_HEADER_HEIGHT + rowOffsets[row] - viewport.scrollTop, width: columnSizeAt(column), height: rowSizeAt(row) }}>
                  {renderCell(row, column, true)}
                </div>;
              }))}
          </div>
          <div className="freeze-strip frozen-column-headers" style={{ width: columnOffsets[frozenColumns] }}>
            {Array.from({ length: frozenColumns }, (_, column) => <div key={`fch-${column}`} className="column-heading" style={{ position: "absolute", top: 0, left: columnOffsets[column], width: columnSizeAt(column), height: COLUMN_HEADER_HEIGHT }} onMouseDown={(event) => { event.preventDefault(); selectRegionFromHeaders("column", column, column); }}>{columnToLetters(column)}</div>)}
          </div>
        </>}
        {frozenRows > 0 && frozenColumns > 0 && <div className="freeze-strip frozen-corner" style={{ width: columnOffsets[frozenColumns], height: rowOffsets[frozenRows] }}>
          {Array.from({ length: frozenRows }, (_, row) => Array.from({ length: frozenColumns }, (_, column) => <div key={`fx-${row}-${column}`} style={{ position: "absolute", top: rowOffsets[row], left: columnOffsets[column], width: columnSizeAt(column), height: rowSizeAt(row) }}>{renderCell(row, column, true)}</div>))}
        </div>}
      </div>}
    </div>
  );
}

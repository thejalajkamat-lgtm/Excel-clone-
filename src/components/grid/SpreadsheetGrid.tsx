import { useEffect, useMemo, useRef, useState } from "react";
import { addressFromIndexes, boundsFromRange, columnToLetters } from "../../model/address";
import { cellInput } from "../../model/workbookActions";
import { formatCellValue } from "../../model/formatValue";
import { DEFAULT_COLUMN_WIDTH, DEFAULT_ROW_HEIGHT, type Worksheet } from "../../model/types";
import type { ClipboardMatrix } from "../../model/workbookActions";

const ROW_HEADER_WIDTH = 52;
const COLUMN_HEADER_HEIGHT = 30;
const OVERSCAN = 4;

type Point = { row: number; column: number };
type Selection = { anchor: Point; focus: Point };
type Drag = { kind: "row" | "column"; index: number; start: number; size: number };
type Props = {
  sheet: Worksheet;
  active: Point;
  selection: Selection;
  onSelect: (point: Point, extend?: boolean) => void;
  onInput: (address: string, input: string) => void;
  onPasteInputs: (inputs: Array<{ address: string; input: string }>) => void;
  onPasteMatrix: (row: number, column: number, matrix: ClipboardMatrix, options?: { valuesOnly?: boolean; formatsOnly?: boolean; translate?: boolean }) => void;
  onFillRange: (source: { r1: number; c1: number; r2: number; c2: number }, target: { r1: number; c1: number; r2: number; c2: number }) => void;
  onSelectRow: (row: number, extend?: boolean) => void;
  onSelectColumn: (column: number, extend?: boolean) => void;
  onSelectAll: () => void;
  onResizeColumn: (index: number, width: number) => void;
  onResizeRow: (index: number, height: number) => void;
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

function pointInside(point: Point, selection: Selection): boolean {
  const minRow = Math.min(selection.anchor.row, selection.focus.row);
  const maxRow = Math.max(selection.anchor.row, selection.focus.row);
  const minColumn = Math.min(selection.anchor.column, selection.focus.column);
  const maxColumn = Math.max(selection.anchor.column, selection.focus.column);
  return point.row >= minRow && point.row <= maxRow && point.column >= minColumn && point.column <= maxColumn;
}

function selectionBounds(selection: Selection) {
  return {
    minRow: Math.min(selection.anchor.row, selection.focus.row),
    maxRow: Math.max(selection.anchor.row, selection.focus.row),
    minColumn: Math.min(selection.anchor.column, selection.focus.column),
    maxColumn: Math.max(selection.anchor.column, selection.focus.column),
  };
}

export function SpreadsheetGrid({ sheet, active, selection, onSelect, onInput, onPasteInputs, onPasteMatrix, onFillRange, onSelectRow, onSelectColumn, onSelectAll, onResizeColumn, onResizeRow }: Props) {
  const scrollRef = useRef<HTMLDivElement>(null);
  const editRef = useRef<HTMLInputElement>(null);
  const [viewport, setViewport] = useState({ width: 800, height: 500, scrollLeft: 0, scrollTop: 0 });
  const [editing, setEditing] = useState<string | null>(null);
  const [editValue, setEditValue] = useState("");
  const [drag, setDrag] = useState<Drag | null>(null);
  const [resizeGuide, setResizeGuide] = useState<number | null>(null);
  const [selecting, setSelecting] = useState(false);
  const [fillDrag, setFillDrag] = useState<{ source: { r1: number; c1: number; r2: number; c2: number }; target: { r1: number; c1: number; r2: number; c2: number } } | null>(null);
  const hiddenRows = useMemo(() => new Set(sheet.autoFilter?.hidden ?? []), [sheet.autoFilter?.hidden]);
  const rowOffsets = useMemo(() => offsets(sheet.rowCount, (index) => hiddenRows.has(index) ? 0 : sheet.rowHeights[index] ?? DEFAULT_ROW_HEIGHT), [hiddenRows, sheet.rowCount, sheet.rowHeights]);
  const columnOffsets = useMemo(() => offsets(sheet.columnCount, (index) => sheet.columnWidths[index] ?? DEFAULT_COLUMN_WIDTH), [sheet.columnCount, sheet.columnWidths]);
  const activeAddress = addressFromIndexes(active.row, active.column);

  const visible = useMemo(() => {
    const top = Math.max(0, viewport.scrollTop - COLUMN_HEADER_HEIGHT);
    const left = Math.max(0, viewport.scrollLeft - ROW_HEADER_WIDTH);
    const firstRow = Math.max(0, lowerBound(rowOffsets, top) - OVERSCAN);
    const firstColumn = Math.max(0, lowerBound(columnOffsets, left) - OVERSCAN);
    const lastRow = Math.min(sheet.rowCount - 1, lowerBound(rowOffsets, top + viewport.height) + OVERSCAN);
    const lastColumn = Math.min(sheet.columnCount - 1, lowerBound(columnOffsets, left + viewport.width) + OVERSCAN);
    return { firstRow, lastRow, firstColumn, lastColumn };
  }, [columnOffsets, rowOffsets, sheet.columnCount, sheet.rowCount, viewport]);
  const visibleRows = useMemo(() => {
    const rows = new Set<number>();
    for (let row = visible.firstRow; row <= visible.lastRow; row += 1) rows.add(row);
    for (let row = 0; row < (sheet.frozenRows ?? 0); row += 1) rows.add(row);
    return [...rows].sort((a, b) => a - b);
  }, [sheet.frozenRows, visible.firstRow, visible.lastRow]);
  const visibleColumns = useMemo(() => {
    const columns = new Set<number>();
    for (let column = visible.firstColumn; column <= visible.lastColumn; column += 1) columns.add(column);
    for (let column = 0; column < (sheet.frozenColumns ?? 0); column += 1) columns.add(column);
    return [...columns].sort((a, b) => a - b);
  }, [sheet.frozenColumns, visible.firstColumn, visible.lastColumn]);

  useEffect(() => {
    const element = scrollRef.current;
    if (!element) return;
    const update = () => setViewport({ width: element.clientWidth, height: element.clientHeight, scrollLeft: element.scrollLeft, scrollTop: element.scrollTop });
    update();
    const observer = new ResizeObserver(update);
    observer.observe(element);
    return () => observer.disconnect();
  }, []);

  useEffect(() => {
    if (editing) editRef.current?.focus();
  }, [editing]);

  useEffect(() => {
    const element = scrollRef.current;
    if (!element || editing) return;
    const top = COLUMN_HEADER_HEIGHT + rowOffsets[active.row];
    const bottom = top + (sheet.rowHeights[active.row] ?? DEFAULT_ROW_HEIGHT);
    const left = ROW_HEADER_WIDTH + columnOffsets[active.column];
    const right = left + (sheet.columnWidths[active.column] ?? DEFAULT_COLUMN_WIDTH);
    if (top < element.scrollTop + COLUMN_HEADER_HEIGHT) element.scrollTop = top - COLUMN_HEADER_HEIGHT;
    if (bottom > element.scrollTop + element.clientHeight) element.scrollTop = bottom - element.clientHeight;
    if (left < element.scrollLeft + ROW_HEADER_WIDTH) element.scrollLeft = left - ROW_HEADER_WIDTH;
    if (right > element.scrollLeft + element.clientWidth) element.scrollLeft = right - element.clientWidth;
  }, [active, columnOffsets, editing, rowOffsets, sheet.columnWidths, sheet.rowHeights]);

  const commit = () => {
    if (!editing) return;
    onInput(editing, editValue);
    setEditing(null);
  };

  const beginEdit = (address = activeAddress, initial?: string) => {
    setEditing(address);
    setEditValue(initial ?? cellInput(sheet.cells[address]));
  };

  const handleKeyDown = (event: React.KeyboardEvent<HTMLDivElement>) => {
    if (editing) return;
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "a") {
      event.preventDefault();
      onSelectAll();
      return;
    }
    if (event.key === "F2") {
      event.preventDefault();
      beginEdit();
      return;
    }
    if (event.key === "Enter" || event.key === "Tab" || ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(event.key)) {
      event.preventDefault();
      const point = {
        row: Math.max(0, Math.min(sheet.rowCount - 1, active.row + (event.key === "Enter" || event.key === "ArrowDown" ? 1 : event.key === "ArrowUp" ? -1 : 0))),
        column: Math.max(0, Math.min(sheet.columnCount - 1, active.column + (event.key === "Tab" || event.key === "ArrowRight" ? 1 : event.key === "ArrowLeft" ? -1 : 0))),
      };
      onSelect(point, event.shiftKey);
      return;
    }
    if (event.key === "Backspace" || event.key === "Delete") {
      event.preventDefault();
      onInput(activeAddress, "");
      return;
    }
    if (event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey) {
      beginEdit(activeAddress, event.key);
    }
  };

  const handleCopy = (event: React.ClipboardEvent<HTMLDivElement>) => {
    const bounds = selectionBounds(selection);
    const rows: ClipboardMatrix["rows"] = [];
    for (let row = bounds.minRow; row <= bounds.maxRow; row += 1) {
      const line: ClipboardMatrix["rows"][number] = [];
      for (let column = bounds.minColumn; column <= bounds.maxColumn; column += 1) {
        const record = sheet.cells[addressFromIndexes(row, column)];
        line.push({ input: cellInput(record), ...(record?.style ? { style: { ...record.style } } : {}) });
      }
      rows.push(line);
    }
    const matrix: ClipboardMatrix = { origin: { row: bounds.minRow, column: bounds.minColumn }, rows };
    event.clipboardData.setData("text/plain", rows.map((line) => line.map((entry) => entry.input).join("\t")).join("\n"));
    event.clipboardData.setData("application/x-excel-clone-cells", JSON.stringify(matrix));
    event.preventDefault();
  };

  const handlePaste = (event: React.ClipboardEvent<HTMLDivElement>) => {
    const custom = event.clipboardData.getData("application/x-excel-clone-cells");
    if (custom) {
      try {
        const matrix = JSON.parse(custom) as ClipboardMatrix;
        onPasteMatrix(active.row, active.column, matrix);
        event.preventDefault();
        return;
      } catch { /* The plain text payload remains available as a fallback. */ }
    }
    const text = event.clipboardData.getData("text/plain");
    if (!text) return;
    const inputs = text.replace(/\r/g, "").split("\n").filter((line, index, all) => line !== "" || index < all.length - 1).flatMap((line, rowOffset) =>
      line.split("\t").map((input, columnOffset) => ({ address: addressFromIndexes(active.row + rowOffset, active.column + columnOffset), input })),
    );
    onPasteInputs(inputs);
    event.preventDefault();
  };

  const handlePointerUp = () => {
    setSelecting(false);
    if (fillDrag) {
      onFillRange(fillDrag.source, fillDrag.target);
      setFillDrag(null);
    }
    endResize();
  };

  const handlePointerMove = (event: React.PointerEvent<HTMLDivElement>) => {
    if (!drag) return;
    const current = drag.size + (drag.kind === "column" ? event.clientX - drag.start : event.clientY - drag.start);
    setResizeGuide(current);
    if (drag.kind === "column") onResizeColumn(drag.index, current);
    else onResizeRow(drag.index, current);
  };

  const endResize = () => { setDrag(null); setResizeGuide(null); };
  const beginResize = (event: React.PointerEvent, kind: Drag["kind"], index: number, size: number) => {
    event.preventDefault();
    event.stopPropagation();
    setDrag({ kind, index, start: kind === "column" ? event.clientX : event.clientY, size });
  };

  return (
    <div
      className="grid-scroll"
      ref={scrollRef}
      tabIndex={0}
      onKeyDown={handleKeyDown}
      onCopy={handleCopy}
      onPaste={handlePaste}
      onPointerMove={handlePointerMove}
      onPointerUp={handlePointerUp}
      onPointerCancel={handlePointerUp}
      aria-label="Spreadsheet grid"
    >
      <div className="grid-canvas" style={{ width: ROW_HEADER_WIDTH + columnOffsets.at(-1)!, height: COLUMN_HEADER_HEIGHT + rowOffsets.at(-1)! }}>
        <div className="grid-corner" />
        {visibleColumns.map((column) => {
          const width = sheet.columnWidths[column] ?? DEFAULT_COLUMN_WIDTH;
          const left = column < (sheet.frozenColumns ?? 0) ? viewport.scrollLeft + ROW_HEADER_WIDTH + columnOffsets[column] : ROW_HEADER_WIDTH + columnOffsets[column];
          return <div key={`col-${column}`} className="column-heading" style={{ left, top: viewport.scrollTop, width }} onClick={(event) => onSelectColumn(column, event.shiftKey)}>
            {columnToLetters(column)}
            <span className="resize-handle column-resize" onPointerDown={(event) => beginResize(event, "column", column, width)} />
          </div>;
        })}
        {visibleRows.map((row) => {
          const height = rowOffsets[row + 1] - rowOffsets[row];
          const top = row < (sheet.frozenRows ?? 0) ? viewport.scrollTop + COLUMN_HEADER_HEIGHT + rowOffsets[row] : COLUMN_HEADER_HEIGHT + rowOffsets[row];
          return <div key={`row-${row}`} className="row-heading" style={{ top, left: viewport.scrollLeft, height }} onClick={(event) => onSelectRow(row, event.shiftKey)}>
            {row + 1}
            <span className="resize-handle row-resize" onPointerDown={(event) => beginResize(event, "row", row, height)} />
          </div>;
        })}
        {visibleRows.flatMap((row) => visibleColumns.map((column) => {
            const address = addressFromIndexes(row, column);
            const cell = sheet.cells[address];
            const isActive = row === active.row && column === active.column;
            const selected = pointInside({ row, column }, selection);
            let width = sheet.columnWidths[column] ?? DEFAULT_COLUMN_WIDTH;
            let height = rowOffsets[row + 1] - rowOffsets[row];
            let rowPosition = COLUMN_HEADER_HEIGHT + rowOffsets[row];
            let columnPosition = ROW_HEADER_WIDTH + columnOffsets[column];
            if (row < (sheet.frozenRows ?? 0)) rowPosition = viewport.scrollTop + COLUMN_HEADER_HEIGHT + rowOffsets[row];
            if (column < (sheet.frozenColumns ?? 0)) columnPosition = viewport.scrollLeft + ROW_HEADER_WIDTH + columnOffsets[column];
            const merge = (sheet.merges ?? []).map((item) => ({ item, bounds: boundsFromRange(item) })).find(({ bounds }) => bounds && row >= bounds.r1 && row <= bounds.r2 && column >= bounds.c1 && column <= bounds.c2);
            if (merge?.bounds) {
              if (row !== merge.bounds.r1 || column !== merge.bounds.c1) return null;
              width = columnOffsets[merge.bounds.c2 + 1] - columnOffsets[merge.bounds.c1];
              height = rowOffsets[merge.bounds.r2 + 1] - rowOffsets[merge.bounds.r1];
            }
            const style = cell?.style;
            const isSelectionEnd = row === Math.max(selection.anchor.row, selection.focus.row) && column === Math.max(selection.anchor.column, selection.focus.column);
            return <div
              key={address}
              className={`grid-cell${selected ? " selected" : ""}${isActive ? " active" : ""}`}
              style={{ left: columnPosition, top: rowPosition, width, height, fontWeight: style?.bold ? 700 : 400, fontStyle: style?.italic ? "italic" : "normal", textDecoration: [style?.underline ? "underline" : "", style?.strike ? "line-through" : ""].filter(Boolean).join(" "), fontSize: style?.fontSize, fontFamily: style?.fontFamily, color: style?.color, backgroundColor: style?.fill, textAlign: style?.align ?? "left", verticalAlign: style?.vAlign, whiteSpace: style?.wrap ? "normal" : "nowrap", borderTop: style?.border?.top ? `${style.border.top.style} 1px ${style.border.top.color ?? "#5b655f"}` : undefined, borderBottom: style?.border?.bottom ? `${style.border.bottom.style} 1px ${style.border.bottom.color ?? "#5b655f"}` : undefined, borderLeft: style?.border?.left ? `${style.border.left.style} 1px ${style.border.left.color ?? "#5b655f"}` : undefined, borderRight: style?.border?.right ? `${style.border.right.style} 1px ${style.border.right.color ?? "#5b655f"}` : undefined }}
              onPointerDown={(event) => { if (event.button !== 0) return; event.preventDefault(); onSelect({ row, column }, event.shiftKey); setSelecting(true); scrollRef.current?.focus(); }}
              onPointerEnter={() => { if (selecting) onSelect({ row, column }, true); if (fillDrag) setFillDrag((current) => current ? { ...current, target: { r1: current.source.r1, c1: current.source.c1, r2: row, c2: column } } : null); }}
              onDoubleClick={() => { onSelect({ row, column }); beginEdit(address); }}
              title={address}
            >
              {editing === address ? <input
                ref={editRef}
                className="cell-editor"
                value={editValue}
                onChange={(event) => setEditValue(event.target.value)}
                onBlur={commit}
                onKeyDown={(event) => {
                  event.stopPropagation();
                  if (event.key === "Enter" || event.key === "Tab") {
                    event.preventDefault();
                    commit();
                    onSelect({ row: active.row + (event.key === "Enter" ? 1 : 0), column: active.column + (event.key === "Tab" ? 1 : 0) });
                  } else if (event.key === "Escape") {
                    setEditing(null);
                  }
                }}
              /> : <span>{formatCellValue(cell)}</span>}
              {isSelectionEnd && <span className="fill-handle" title="Drag to fill" onPointerDown={(event) => { event.preventDefault(); event.stopPropagation(); const bounds = selectionBounds(selection); const range = { r1: bounds.minRow, c1: bounds.minColumn, r2: bounds.maxRow, c2: bounds.maxColumn }; setFillDrag({ source: range, target: range }); }} />}
            </div>;
          }))}
      </div>
      {drag && resizeGuide !== null && <div className={`resize-guide ${drag.kind}`} style={drag.kind === "column" ? { left: ROW_HEADER_WIDTH + columnOffsets[drag.index] + resizeGuide, top: viewport.scrollTop, height: viewport.height } : { top: COLUMN_HEADER_HEIGHT + rowOffsets[drag.index] + resizeGuide, left: viewport.scrollLeft, width: viewport.width }} />}
    </div>
  );
}

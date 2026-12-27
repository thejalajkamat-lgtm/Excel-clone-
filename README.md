# Excel Clone

A browser based spreadsheet built with React, TypeScript, Vite, and ExcelJS.

## Run locally

```powershell
npm install
npm run dev
```

## Features

- Virtualized worksheet grid with multi-cell selection, fill handle, resizing, freeze panes, and zoom
- Formula bar and name box for editing formulas and jumping to cell addresses or ranges
- Keyboard navigation, copy/cut/paste, paste values, paste formats, undo, and redo
- Formula recalculation, circular-reference checks, common math, logic, text, lookup, and date functions
- Home, Insert, Formulas, Data, and View ribbon tabs
- Formatting for fonts, size, color, fill, alignment, wrapping, borders, and number formats
- Multi-sheet workbooks, filters, sorting, find/replace, and local browser autosave
- Import and export of `.xlsx` files

## Keyboard shortcuts

| Shortcut | Action |
| --- | --- |
| Ctrl+C / Ctrl+X / Ctrl+V | Copy, cut, paste |
| Ctrl+Z / Ctrl+Y | Undo / redo |
| Ctrl+B / Ctrl+I / Ctrl+U | Bold / italic / underline |
| Ctrl+F / Ctrl+H | Find / replace |
| Ctrl+D / Ctrl+R | Fill down / right |
| Ctrl+1 | Format cells |
| F2 | Edit active cell |

The app aims for common Excel workflows and file compatibility. It does not implement every Excel feature or formula.

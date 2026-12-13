import { callWorkbookMethod, getSession } from "../../dist/sessions.js";

/** Calls a method of the workbook's style tables (`wb.ooxml`). */
export function tables(id, method, ...args) {
  return callWorkbookMethod(id, { kind: "WorkbookOoxml" }, method, args).result;
}

/** Calls a method of one sheet's style surface (`wb.sheet(i).ooxml`). */
export function cellStyles(id, sheet, method, ...args) {
  return callWorkbookMethod(id, { kind: "SheetOoxml", sheet }, method, args).result;
}

/** Calls a method of one sheet handle (`wb.sheet(i)`). */
export function sheetCall(id, sheet, method, ...args) {
  return callWorkbookMethod(id, { kind: "Sheet", sheet }, method, args).result;
}

/** Calls a method of the workbook itself. */
export function workbookCall(id, method, ...args) {
  return callWorkbookMethod(id, undefined, method, args).result;
}

/**
 * Counts the stored cells of the rows and columns from A1 down and right: a cell counts when it
 * holds a value or a formula or carries an xf of its own. The engine reports no stored-cell
 * count, so a materialized styled blank is observed through its own xf index.
 */
export function storedCellCount(id, sheet, rows, cols) {
  const handle = getSession(id).workbook.sheet(sheet);
  const populated = new Set(
    handle
      .listCells({ firstRow: 0, firstCol: 0, lastRow: rows - 1, lastCol: cols - 1 })
      .map((cell) => cell.row * cols + cell.col),
  );
  let count = 0;
  for (let row = 0; row < rows; row += 1) {
    for (let col = 0; col < cols; col += 1) {
      if (populated.has(row * cols + col) || handle.ooxml.getCellXfIndex(row, col) !== null) {
        count += 1;
      }
    }
  }
  return count;
}

/** Reads the xf record a cell carries; a cell with no xf of its own reads the default xf. */
export function cellXf(id, sheet, row, col) {
  const xfIndex = cellStyles(id, sheet, "getCellXfIndex", row, col);
  return tables(id, "getCellXf", xfIndex ?? 0);
}

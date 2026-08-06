/*
 * Thin Office.js layer between the live workbook and the pure core converters.
 * This is the only module that touches the Excel API.
 */

import { incFromGrid } from "../core/incFromGrid.mjs";
import { incToGrid } from "../core/incToGrid.mjs";
import { sanitizeSheetName, uniqueSheetName } from "../core/sheetName.mjs";

/** @typedef {import("../core/incFromGrid.mjs").IncFromGridResult} IncFromGridResult */

/** What a sheet with nothing in it yields — the same shape, saying nothing happened. */
const NOTHING_TO_EXPORT = {
  text: "",
  metadataText: "",
  renamedColumns: [],
  flattenedCells: [],
  demotedKeys: [],
  tableStartRow: -1,
};

/**
 * Read the active worksheet's used range (computed values only) and serialize it
 * to INC text.
 * @param {{ tableStartRow?: number|"auto" }} [opts] Absolute 0-based header row,
 *   or `"auto"` to detect it. The task pane always passes one explicitly.
 * @returns {Promise<IncFromGridResult & {suggestedName: string, empty: boolean}>}
 *   The core's result, plus a filename to propose and whether the sheet was empty.
 */
export async function exportActiveSheetToInc({ tableStartRow = "auto" } = {}) {
  return Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    // valuesOnly=true => formulas are returned as their computed values.
    const used = sheet.getUsedRangeOrNullObject(true);
    // Both grids are needed. What gets written is the displayed text, except
    // where a cell genuinely holds an integer and shows it unchanged, which is
    // decided against the raw value. See incFromGrid.
    used.load("values, text, rowIndex, columnIndex");
    await context.sync();

    const suggestedName = sanitizeSheetName(sheet.name);

    if (used.isNullObject) {
      return { ...NOTHING_TO_EXPORT, suggestedName, empty: true };
    }

    const result = incFromGrid({
      values: used.values,
      text: used.text,
      rowIndex: used.rowIndex,
      colIndex: used.columnIndex,
      tableStartRow,
    });
    return { ...result, suggestedName, empty: false };
  });
}

/**
 * Parse INC text and write the reconstructed grid into a new worksheet.
 * @param {string} text
 * @param {{ sheetName?: string }} [opts]
 * @returns {Promise<{ sheetName: string, rowCount: number }>}
 */
export async function importIncToNewSheet(text, { sheetName } = {}) {
  const { values } = incToGrid(text);

  return Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;

    // Find a unique name (Excel throws on a duplicate).
    const existing = sheets.load("items/name");
    await context.sync();
    const name = uniqueSheetName(
      sheetName,
      existing.items.map((s) => s.name)
    );

    const sheet = sheets.add(name);
    sheet.activate();

    // incToGrid already pads its rows to a rectangle, so the range can be written
    // straight out — every row is `values[0].length` wide.
    if (values.length > 0) {
      sheet.getRangeByIndexes(0, 0, values.length, values[0].length).values = values;
    }

    await context.sync();
    return { sheetName: name, rowCount: values.length };
  });
}

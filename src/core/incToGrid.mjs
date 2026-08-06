/*
 * Convert an INC string into a worksheet grid (the "Import INC" direction).
 *
 * Layout of the produced grid (0-based rows):
 *   1. The metadata block: top-level `key | value` rows, then each `[section]`
 *      header row followed by its own `key | value` rows.
 *   2. One blank separator row, then the table (header row + data rows).
 * When there is no metadata at all, the table starts at A1 (plain CSV).
 *
 * The reader deliberately gives no section special treatment — including
 * `[spreadsheet_cells]`, which the export side writes. Reading is a plain
 * transcription of the metadata: nothing is placed by inferred position, so no
 * key has to be guessed at. `[spreadsheet_cells]` therefore arrives as ordinary
 * `key | value` rows like any other section, and re-exporting merges those rows
 * back into the same section, so a file round-trips exactly.
 *
 * The consequence is deliberate and one-directional: exporting records where a
 * stray cell was, importing does not put it back there. Sheet layout outside
 * the table is not preserved, in the same way "Save As CSV" does not preserve
 * it. See incFromGrid for the writing side.
 *
 * Pure; depends only on inccsv.
 */

import { parseInc } from "inccsv";

function isSection(value) {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}

/**
 * @param {string} text INC text
 * @returns {{ values: any[][], tableStartRow: number }}
 *   `values` is a 2-D grid to write at A1; `tableStartRow` is the 0-based row of
 *   the table header within it (-1 if there is no table).
 */
export function incToGrid(text) {
  const { metadata, columns, rows } = parseInc(text);

  const values = [];
  const push = (...cells) => values.push(cells);

  // 1. Metadata block: scalars first, then each section under its header.
  const entries = Object.entries(metadata);
  for (const [key, value] of entries.filter(([, v]) => !isSection(v))) {
    push(key, value);
  }
  for (const [name, props] of entries.filter(([, v]) => isSection(v))) {
    push(`[${name}]`);
    for (const [key, value] of Object.entries(props)) push(key, value);
  }

  // 2. The table, after a blank separator row when a preamble exists.
  let tableStartRow = -1;
  if (columns && columns.length > 0) {
    if (values.length > 0) push();
    tableStartRow = values.length;
    push(...columns);
    for (const row of rows) {
      push(
        ...columns.map((name) => (row[name] === undefined || row[name] === null ? "" : row[name]))
      );
    }
  }

  if (values.length === 0) return { values: [], tableStartRow: -1 };

  // Pad to a rectangle so callers can write one contiguous range.
  const width = values.reduce((max, row) => Math.max(max, row.length), 0);
  for (const row of values) {
    while (row.length < width) row.push("");
  }
  return { values, tableStartRow };
}

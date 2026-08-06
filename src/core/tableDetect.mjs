/*
 * Decide where the data table begins within a 2-D grid of cell values.
 *
 * Convention: the table is the bottom-most contiguous block of non-empty rows.
 * A blank row separates an optional preamble (metadata) from the table. Callers
 * may override the detected header row when a sheet has no blank separator.
 *
 * Pure; no Office dependency.
 */

/** True for null/undefined/empty-string/whitespace-only cell values. */
export function isBlankCell(value) {
  if (value === null || value === undefined) return true;
  if (typeof value === "string") return value.trim() === "";
  return false; // numbers, booleans, etc. are non-blank
}

/** True if every cell in the row is blank. */
export function isBlankRow(row) {
  return !row || row.every(isBlankCell);
}

/**
 * Return the 0-based index (into `values`) of the table's header row, or -1 if
 * the grid has no non-empty content at all.
 *
 * Walks up from the last non-empty row through the contiguous run of non-empty
 * rows; the top of that run is the header.
 */
export function detectTableStartRow(values) {
  if (!Array.isArray(values) || values.length === 0) return -1;

  let lastNonEmpty = -1;
  for (let r = values.length - 1; r >= 0; r--) {
    if (!isBlankRow(values[r])) {
      lastNonEmpty = r;
      break;
    }
  }
  if (lastNonEmpty === -1) return -1;

  let start = lastNonEmpty;
  while (start - 1 >= 0 && !isBlankRow(values[start - 1])) {
    start--;
  }
  return start;
}

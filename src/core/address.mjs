/*
 * A1-notation helpers. Pure; no Office dependency.
 * Column/row indices are 0-based throughout the core.
 *
 * Only the grid -> A1 direction exists. Nothing reads A1 back: the import path
 * transcribes metadata verbatim and never derives a position from a key, so
 * there is no parse side to keep. See incToGrid.
 */

/** 0-based column index -> column letters. 0 -> "A", 25 -> "Z", 26 -> "AA". */
export function columnToLetters(colIndex) {
  if (!Number.isInteger(colIndex) || colIndex < 0) {
    throw new Error(`Invalid column index: ${colIndex}`);
  }
  let n = colIndex;
  let letters = "";
  do {
    letters = String.fromCharCode(65 + (n % 26)) + letters;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return letters;
}

/** Build an A1 address from 0-based row/col. (0,1) -> "B1". */
export function toA1(rowIndex, colIndex) {
  return `${columnToLetters(colIndex)}${rowIndex + 1}`;
}

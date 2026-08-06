/*
 * Worksheet naming rules. Pure; no Office dependency — which is the point: the
 * adapter cannot be unit-tested, and the uniquifier below is exactly the kind of
 * loop that needs to be.
 */

/** Excel's limit. A longer name is rejected outright, not truncated for you. */
export const SHEET_NAME_MAX = 31;

/** Characters Excel forbids in a sheet name. */
const ILLEGAL_RE = /[:\\/?*[\]]/g;

/** Make a worksheet name Excel will accept (<=31 chars, no : \\ / ? * [ ]). */
export function sanitizeSheetName(name, fallback = "INC Import") {
  const cleaned = String(name || "")
    .replace(ILLEGAL_RE, " ")
    .trim()
    .slice(0, SHEET_NAME_MAX);
  return cleaned || fallback;
}

/**
 * A sanitized name that no existing sheet already uses, suffixed ` 2`, ` 3`, … as
 * needed. Comparison is case-insensitive, because Excel's is.
 *
 * The suffix displaces the tail of the name rather than being appended to it. That
 * is the whole subtlety: appending first and truncating after produces the *same*
 * 31-character candidate every time for a name already at the limit, so the search
 * never terminates. Importing a file with a long name twice used to hang the task
 * pane on that loop.
 *
 * @param {string} desired
 * @param {Iterable<string>} existingNames
 */
export function uniqueSheetName(desired, existingNames) {
  const taken = new Set();
  for (const name of existingNames) taken.add(String(name).toLowerCase());

  const base = sanitizeSheetName(desired);
  if (!taken.has(base.toLowerCase())) return base;

  for (let n = 2; ; n++) {
    const suffix = ` ${n}`;
    const stem = base.slice(0, SHEET_NAME_MAX - suffix.length).trimEnd();
    const candidate = `${stem}${suffix}`;
    if (!taken.has(candidate.toLowerCase())) return candidate;
  }
}

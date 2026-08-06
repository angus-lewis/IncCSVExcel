/*
 * Convert a worksheet grid into an INC string (the "Export to INC" direction).
 *
 * The grid is split into a preamble (above the table) and the table itself:
 *   - the table -> the CSV body (header row + data rows);
 *   - in the preamble, metadata occupies columns A and B only. A holds a key or a
 *     `[name]` section header, B holds the value. A must be usable as a name; B
 *     may be empty, giving a property with an empty value;
 *   - anything else in the preamble is recorded in a `[spreadsheet_cells]` section
 *     keyed by its A1 address, e.g. `B3 = "lorem ipsum"`: every cell from column C
 *     rightwards, a value in B beside a section header, a value in B with no key,
 *     and a column A cell that cannot be a name.
 *
 * Values only: callers pass computed cell values (like "Save As CSV"); formulas
 * are never emitted.
 *
 * **One rule decides every cell handed to `inccsv`**, metadata and CSV body alike:
 * the integer when the cell genuinely holds an integer *and* displays it unchanged,
 * otherwise the string the sheet shows. `isPlainInteger` below is that rule, and
 * carries the reasoning. Dates, percentages, currency and TRUE/FALSE therefore
 * appear exactly as Excel shows them, while `version = 1` stays an INC integer
 * rather than becoming `"1"`.
 *
 * Two parallel grids of the same shape are accepted, and both are needed:
 *   - `text` (Excel's displayed strings, range.text) is what gets written;
 *   - `values` (raw underlying values) answers the integer half of that rule, and
 *     locates the table.
 * When `text` is omitted it defaults to `values` (keeps the core usable without
 * Office, e.g. in unit tests).
 *
 * Pure; depends only on inccsv + sibling core modules.
 */

import { writeInc, writeMetadata } from "inccsv";
import { columnToLetters, toA1 } from "./address.mjs";
import { detectTableStartRow, isBlankCell, isBlankRow } from "./tableDetect.mjs";
import { joinList } from "./text.mjs";

/*
 * A section header in column A. The name is allowed to be empty here so that
 * `[]` is reported as an unusable section name rather than falling through to be
 * treated as a stray cell, which `[ ]` would not.
 */
const SECTION_RE = /^\[(.*)\]$/;

/*
 * Where stray preamble cells go, keyed by A1 address. The name describes the
 * content, not this add-in: any spreadsheet has cells and A1 addresses, so a
 * converter for another one can write the same section. It is also compound
 * enough that nobody types it as a scalar property by accident.
 */
const CELLS_SECTION = "spreadsheet_cells";

/*
 * The spec's rule for a name: nonempty, and free of whitespace, `[`, `]`, `=`,
 * `#` and `;`. Used to decide whether a lone cell in the leftmost column is a key
 * or just a stray cell — prose cannot be a key, and writing it as one would
 * produce a name no reader accepts.
 */
const NAME_RE = /^[^\s[\]=#;]+$/u;

/*
 * "Does this object hold this key *itself*?" — which is not what `in` answers.
 * `in` searches the prototype chain, so `"toString" in {}` and `"constructor" in
 * {}` are both true. Every key tested below comes from the user's sheet, so `in`
 * reported a duplicate for a key that had never been seen, and named the wrong
 * fault while doing it.
 *
 * Spelled out through `Object.prototype` rather than ES2022's `Object.hasOwn`
 * because the add-in ships without polyfills (Babel transpiles syntax, not
 * runtime methods) and runs in whatever webview the host provides — on Mac that
 * is the OS's WKWebView, which may predate `Object.hasOwn`.
 */
const hasOwn = (object, key) => Object.prototype.hasOwnProperty.call(object, key);

/*
 * `__proto__` is a legal INC name and passes NAME_RE, but it is the one name a
 * plain JavaScript object cannot hold: assigning it runs an inherited setter
 * instead of creating a property, so the key silently vanishes.
 *
 * It could be forced in with `Object.defineProperty`, and `writeInc` would emit
 * `__proto__ = value` quite happily — but `parseInc` drops it again on the way
 * back, so the file would lose the key on import. That breaks the invariant that
 * everything this writer produces can be read back, and it would break it
 * *silently*, which is the one thing the writer must never do. Refusing is the
 * honest answer until the key survives a round trip upstream.
 *
 * It is the only such name. `toString`, `constructor` and the rest are ordinary
 * inherited properties: assigning one shadows the inherited version and works.
 */
const UNSTORABLE_NAME = "__proto__";

/**
 * Which disallowed characters a would-be name contains, in plain words, so the
 * report can say *why* the cell could not be a key. Line breaks are called out
 * separately from spaces: both are whitespace, but "contains spaces" is a poor
 * description of a cell someone typed with Alt+Enter.
 */
function nameFaults(text) {
  const faults = [];
  if (/[\r\n]/u.test(text)) faults.push("line breaks");
  if (/[^\S\r\n]/u.test(text)) faults.push("spaces");
  for (const ch of ["[", "]", "=", "#", ";"]) {
    if (text.includes(ch)) faults.push(`“${ch}”`);
  }
  return faults;
}

/*
 * INC metadata is line-based and has no escape for a newline — the only escapes
 * are `\"` and `\\` — so a line break simply cannot be carried in a metadata
 * value, and writers MUST reject one. A cell with Alt+Enter in it is ordinary in
 * a spreadsheet, though, so the break is replaced by a single space rather than
 * failing the whole export. Every cell this happens to is reported, like a column
 * rename: the value is altered, so the user has to be told which cell and why.
 *
 * Whitespace directly around the break is absorbed into that one space, so a cell
 * ending a line with a stray space does not produce a run of them. That is the
 * only whitespace touched; it is invisible formatting either side of a break.
 */
const LINE_BREAKS_RE = /\s*[\r\n]+\s*/gu;

/*
 * One rule for every cell handed to `inccsv`, metadata and CSV body alike: the
 * **integer** when the cell genuinely holds an integer *and* displays it unchanged,
 * and otherwise the **string the sheet shows**.
 *
 * The "displays it unchanged" half is what keeps anything fancy out. A date's raw
 * value is an integer serial (46203) but it displays as a date, so the date is
 * written. `1,234`, `12.00`, `$1,500.00` and `(3)` are all integers underneath and
 * all keep their formatting. A boolean and a decimal are not integers at all, so
 * `TRUE` and `12.50%` go through as shown. Only a plain integer stays typed, which
 * is what lets `version = 1` survive as an INC integer rather than becoming `"1"`.
 */
function isPlainInteger(raw, shownText) {
  return Number.isInteger(raw) && String(raw) === shownText;
}

/** Metadata: trimmed, because surrounding whitespace has nowhere to go in INC. */
function metaCell(raw, shown) {
  const shownText = isBlankCell(shown) ? "" : String(shown).trim();
  return isPlainInteger(raw, shownText) ? raw : shownText;
}

/** CSV: untrimmed, because a CSV field can carry whitespace and quoting keeps it. */
function csvCell(raw, shown) {
  if (isBlankCell(shown)) return "";
  const shownText = String(shown);
  return isPlainInteger(raw, shownText.trim()) ? raw : shownText;
}

function buildMetadata(textRows, valueRows, baseRow, baseCol) {
  const metadata = {};
  const strayCells = {};
  const flattenedCells = [];
  const demotedKeys = [];
  let section = null; // null => top level
  const seenSections = new Set();
  // Declaration order, so an empty one is reported at the first offending header.
  // `demoted` collects the rows inside each section that could not be keys, which
  // is what usually empties a section and what the user has to fix.
  const declaredSections = new Map();

  // A sheet, unlike a metadata dictionary, can say the same thing twice. Left
  // alone, the second one wins and the first is gone with no sign of it, so
  // every collision below is an error naming the row. Note that top-level keys
  // can only appear before the first section header, so while we are at the top
  // level `metadata` holds scalars only.
  const at = (absRow) => `row ${absRow + 1}`;

  // The one name that cannot be carried at all. Shared by keys and section
  // headers so both refuse it the same way, naming the row like every other
  // refusal here. See UNSTORABLE_NAME for why it is refused rather than written.
  const guardStorable = (name, absRow, what) => {
    if (name !== UNSTORABLE_NAME) return;
    throw new Error(
      `"${name}" at ${at(absRow)} cannot be used as a ${what} — it is the one name this converter can neither store nor read back, so the file would lose it silently. Rename it.`
    );
  };

  const setProperty = (inSection, key, value, absRow) => {
    guardStorable(key, absRow, "key");
    const target = inSection === null ? metadata : metadata[inSection];
    if (hasOwn(target, key)) {
      throw new Error(
        `Duplicate key "${key}" in ${inSection === null ? "the top-level metadata" : `[${inSection}]`} at ${at(absRow)} — remove or rename one`
      );
    }
    target[key] = value;
  };

  // Trimming surrounding whitespace is uniform for every value and changes no
  // text, so it stays silent; replacing a break *inside* a value changes the
  // content, so that is recorded against the cell's address.
  const cellValue = (absRow, colRel) => {
    const pr = absRow - baseRow;
    const trimmed = metaCell(
      valueRows[pr] ? valueRows[pr][colRel] : undefined,
      textRows[pr][colRel]
    );
    if (typeof trimmed !== "string") return trimmed;
    // Compared rather than tested: LINE_BREAKS_RE is global, and `test` on a
    // global regex carries `lastIndex` between calls.
    const flattened = trimmed.replace(LINE_BREAKS_RE, " ").trim();
    if (flattened === trimmed) return trimmed;
    flattenedCells.push({ address: toA1(absRow, baseCol + colRel), value: flattened });
    return flattened;
  };

  const stray = (absRow, colRel) => {
    strayCells[toA1(absRow, baseCol + colRel)] = cellValue(absRow, colRel);
  };

  for (let pr = 0; pr < textRows.length; pr++) {
    const row = textRows[pr];
    if (isBlankRow(row)) continue;
    const absRow = baseRow + pr;

    // Metadata occupies columns A and B only: A carries the key or section
    // header, B carries the value. Column C rightwards is never metadata,
    // whatever the row turns out to be, so those cells are recorded by address
    // before the row is classified.
    // `row` is known to be a populated array here: isBlankRow above is true for a
    // missing one.
    const a = !isBlankCell(row[0]) ? row[0] : null;
    const b = !isBlankCell(row[1]) ? row[1] : null;
    for (let c = 2; c < row.length; c++) {
      if (!isBlankCell(row[c])) stray(absRow, c);
    }

    const aText = a === null ? "" : String(a).trim();
    const headerMatch = SECTION_RE.exec(aText);

    // Section header, `[name]` in column A.
    if (headerMatch) {
      const name = headerMatch[1].trim();
      // Brackets are an explicit declaration of intent, so a name that cannot be
      // used is an error rather than a demotion — the user plainly meant a
      // section, and emitting `[a b]` would produce a file no reader accepts.
      if (!NAME_RE.test(name)) {
        throw new Error(
          `Section name "${name}" at ${at(absRow)} is not usable — a name cannot be empty or contain spaces, "[", "]", "=", "#" or ";"`
        );
      }
      guardStorable(name, absRow, "section name");
      if (seenSections.has(name)) {
        throw new Error(
          `Duplicate section [${name}] at ${at(absRow)} — a section may only be declared once; merge or rename it`
        );
      }
      if (hasOwn(metadata, name)) {
        throw new Error(
          `"${name}" is used as both a property and a section name at ${at(absRow)} — rename one`
        );
      }
      seenSections.add(name);
      metadata[name] = {};
      declaredSections.set(name, { row: absRow, demoted: [] });
      section = name;
      // A section header takes no value, so anything in B is not part of it.
      if (b !== null) stray(absRow, 1);
      continue;
    }

    // Property: a usable key in column A, and column B as its value. B may be
    // empty — the spec allows an empty value and reads it as the empty string.
    if (a !== null && NAME_RE.test(aText)) {
      setProperty(section, aText, b === null ? "" : cellValue(absRow, 1), absRow);
      continue;
    }

    // Column A is empty, or holds something that cannot be a key (prose, say).
    // Nothing on the row is metadata, so both cells are kept by address.
    if (a !== null) {
      // Reported, because column A is *the key column*: content there looks like a
      // key and silently is not one, and the value beside it stops being that
      // key's value. A cell in B alone, or anywhere from C on, is not reported —
      // never being metadata is those columns' documented behaviour, so warning
      // about them would bury this in noise.
      const faults = nameFaults(aText);
      demotedKeys.push({
        address: toA1(absRow, baseCol),
        text: aText,
        faults,
        valueAddress: b === null ? null : toA1(absRow, baseCol + 1),
      });
      // Remember it against the open section: if that section ends up with no
      // properties at all, this is why, and the error can say so.
      if (section !== null) {
        declaredSections.get(section).demoted.push({ row: absRow, text: aText, faults });
      }
      stray(absRow, 0);
    }
    if (b !== null) stray(absRow, 1);
  }

  // Stray cells and a typed [spreadsheet_cells] section merge into one section. A
  // key in both is genuinely ambiguous — one value would have to be discarded —
  // so it is an error rather than a silent overwrite.
  if (Object.keys(strayCells).length > 0) {
    if (hasOwn(metadata, CELLS_SECTION) && !seenSections.has(CELLS_SECTION)) {
      throw new Error(
        `"${CELLS_SECTION}" is used as a property, but [${CELLS_SECTION}] holds the addresses of stray cells — rename it`
      );
    }
    const typed = metadata[CELLS_SECTION] || {};
    // `hasOwn` for uniformity rather than to fix anything: these keys are A1
    // addresses from toA1, and no `Object.prototype` property is shaped like one,
    // so `in` could not have produced a false clash here. Uniform anyway, so no
    // reader has to prove that again.
    const clash = Object.keys(strayCells).find((key) => hasOwn(typed, key));
    if (clash) {
      throw new Error(
        `[${CELLS_SECTION}] key "${clash}" is both a stray cell and a typed property — remove or rename one`
      );
    }
    metadata[CELLS_SECTION] = { ...strayCells, ...typed };
  }

  /*
   * A section with no properties is invalid INC — readers MUST reject it, and all
   * three reference implementations do — so writing one produces a file nobody,
   * this add-in included, can open. `inccsv`'s writer does not catch it (reported
   * upstream), and an upstream error could not name the sheet row anyway, so the
   * check lives here.
   *
   * Run *after* the merge above, deliberately: a user may declare
   * `[spreadsheet_cells]` with nothing under it and have the generated stray-cell
   * entries fill it, and that file is perfectly valid.
   *
   * The usual cause is not an empty section at all but a section whose rows were
   * demoted for having unusable keys — the two rules interacting — so the message
   * names those rows and why. Without that it reads as a complaint about a section
   * the user did fill in.
   */
  for (const [name, { row, demoted }] of declaredSections) {
    if (Object.keys(metadata[name]).length > 0) continue;
    let because = " Add a key and value beneath it, or remove the section header.";
    if (demoted.length > 0) {
      const one = demoted.length === 1;
      const rows = joinList(
        demoted.map(
          ({ row: r, text, faults }) => `${at(r)} (“${text}” contains ${joinList(faults)})`
        )
      );
      because =
        // `at()` yields "row 4", which needs a capital to open the sentence.
        ` ${rows.charAt(0).toUpperCase()}${rows.slice(1)} could not be used as ` +
        `${one ? "a key" : "keys"}, so nothing was left in it. ` +
        `Fix ${one ? "that key" : "those keys"}, or remove the section header.`;
    }
    throw new Error(
      `Section [${name}] at ${at(row)} has no properties — a section must have at least one, and a file with an empty section cannot be read back.${because}`
    );
  }

  return { metadata, flattenedCells, demotedKeys };
}

/**
 * Column names must be unique and non-empty, because `rows` is keyed by name —
 * two columns called `score` would collapse into one and silently lose a
 * column's values. A repeated name gains `.1`, `.2`, and so on, following pandas;
 * an empty header becomes `Unnamed: <column letter>`, e.g. `Unnamed: C`.
 *
 * The letter is a deliberate departure from pandas, which numbers the column
 * (`Unnamed: 2`). In a spreadsheet the letter is what the user can actually find:
 * it is printed on their column heading, it matches the addresses used everywhere
 * else in this add-in's messages, and it does not shift meaning when the used
 * range starts away from column A. Hence `baseCol` — the letter is the *absolute*
 * sheet column, not an offset into the used range.
 *
 * Every adjustment is reported back rather than made quietly. Renaming a user's
 * column is defensible; doing it without telling them is not.
 *
 * Candidates are checked against the names the sheet already uses, so a header
 * of `score, score, score.1` yields `score, score.2, score.1` — the rename steps
 * over the name the user already owns instead of colliding with it. This matches
 * pandas.
 *
 * TODO: this whole function may be removable. It exists only because `writeInc`
 * keys rows by column name; `writeCsv` also accepts positional rows, which need
 * no unique names and match what Excel's CSV export does. That path is broken
 * upstream as of inccsv `ccd981c`. See the TODO in CLAUDE.md before changing
 * this — positional rows on an unfixed version corrupt values.
 *
 * @returns {{ names: string[], renamed: {column:number, from:string|null, to:string}[] }}
 */
function buildColumnNames(headerRow, width, baseCol) {
  const original = [];
  for (let c = 0; c < width; c++) {
    original.push(isBlankCell(headerRow[c]) ? null : String(headerRow[c]).trim());
  }
  const spoken = new Set(original.filter((name) => name !== null));

  const names = [];
  const renamed = [];
  const used = new Set();
  const nextSuffix = new Map();

  for (let c = 0; c < width; c++) {
    const raw = original[c];
    const base = raw === null ? `Unnamed: ${columnToLetters(baseCol + c)}` : raw;
    let name = base;

    if (used.has(name) || (raw === null && spoken.has(name))) {
      let k = nextSuffix.get(base) ?? 1;
      while (used.has(`${base}.${k}`) || spoken.has(`${base}.${k}`)) k++;
      name = `${base}.${k}`;
      nextSuffix.set(base, k + 1);
    }

    if (name !== raw) renamed.push({ column: c, from: raw, to: name });
    used.add(name);
    names.push(name);
  }
  return { names, renamed };
}

function buildTable(textRows, valueRows, baseCol) {
  if (textRows.length === 0) return { columns: [], rows: [], renamed: [] };

  const headerRow = textRows[0];

  // Excel's used range can be wider than the data, so trailing blank columns are
  // trimmed — but a column is only padding if it is blank in *every* row. Judging
  // by the header alone drops the values under a blank header.
  let width = 0;
  for (const row of textRows) {
    if (!row) continue;
    let w = row.length;
    while (w > 0 && isBlankCell(row[w - 1])) w--;
    if (w > width) width = w;
  }

  const { names: columns, renamed } = buildColumnNames(headerRow, width, baseCol);

  const rows = [];
  for (let r = 1; r < textRows.length; r++) {
    const src = textRows[r];
    const obj = {};
    const rawRow = valueRows[r];
    for (let c = 0; c < width; c++) {
      obj[columns[c]] = csvCell(rawRow ? rawRow[c] : undefined, src ? src[c] : "");
    }
    rows.push(obj);
  }
  return { columns, rows, renamed };
}

/**
 * What an export produces. Three of the fields report what the writer did that the
 * user did not ask for — all empty in the normal case, and all expected to be shown.
 *
 * @typedef {object} IncFromGridResult
 * @property {string} text The INC file.
 * @property {string} metadataText The metadata block exactly as it appears in
 *   `text`, for showing the user before they commit.
 * @property {{column:number, from:string|null, to:string}[]} renamedColumns Every
 *   column header it had to change.
 * @property {{address:string, value:string}[]} flattenedCells Every metadata cell
 *   whose line breaks became spaces.
 * @property {{address:string, text:string, faults:string[],
 *   valueAddress:string|null}[]} demotedKeys Every column A cell that could not be
 *   a key and so became a stray cell instead, with the address of its value if it
 *   had one.
 * @property {number} tableStartRow The absolute row actually used, so a caller that
 *   asked for `"auto"` can report what was chosen; -1 when the grid holds no table.
 */

/**
 * @param {object} grid
 * @param {any[][]} grid.values         2-D used-range values (computed, not formulas)
 * @param {string[][]} [grid.text]      2-D displayed strings (range.text); defaults to values
 * @param {number}  [grid.rowIndex=0]   0-based absolute row of values[0][0]
 * @param {number}  [grid.colIndex=0]   0-based absolute column of values[0][0]
 * @param {number|"auto"} [grid.tableStartRow="auto"] Absolute 0-based header row:
 *   everything above it is metadata, it and everything below is the table. Pass
 *   `"auto"` to detect it instead — the bottom-most contiguous block of non-empty
 *   rows. The task pane defaults to an explicit row and offers detection as a
 *   choice, so the guess is never made on the user's behalf without asking; the
 *   `"auto"` default here is for the pure-core and test paths.
 * @returns {IncFromGridResult}
 */
export function incFromGrid({ values, text, rowIndex = 0, colIndex = 0, tableStartRow = "auto" }) {
  if (!Array.isArray(values)) throw new Error("incFromGrid: values must be a 2-D array");
  const displayed = Array.isArray(text) ? text : values;

  let relStart;
  if (tableStartRow === "auto" || tableStartRow === null || tableStartRow === undefined) {
    relStart = detectTableStartRow(values);
  } else if (Number.isInteger(tableStartRow)) {
    relStart = tableStartRow - rowIndex;
    if (relStart < 0 || relStart > values.length) {
      throw new Error(`tableStartRow ${tableStartRow} is outside the used range`);
    }
  } else {
    throw new Error(`tableStartRow must be a row number or "auto", got ${tableStartRow}`);
  }

  // Preamble and table are both sliced from the displayed text, with the raw values
  // alongside so `metaCell`/`csvCell` can keep a genuine integer typed. Table
  // detection reads `values`, but it turns on blankness alone, so either grid would
  // give the same answer.
  const preambleText = relStart > 0 ? displayed.slice(0, relStart) : [];
  const preambleValues = relStart > 0 ? values.slice(0, relStart) : [];
  const tableText = relStart >= 0 ? displayed.slice(relStart) : [];
  const tableValues = relStart >= 0 ? values.slice(relStart) : [];

  const { metadata, flattenedCells, demotedKeys } = buildMetadata(
    preambleText,
    preambleValues,
    rowIndex,
    colIndex
  );
  const { columns, rows, renamed } = buildTable(tableText, tableValues, colIndex);
  return {
    text: writeInc({ metadata, columns, rows }),
    // The same lines `writeInc` puts between the `---` delimiters, so a preview
    // shown to the user is the file's own metadata rather than a rendering of it.
    // Empty when the sheet has no preamble.
    metadataText: writeMetadata(metadata),
    // Report absolute sheet rows and columns, not offsets into the used range: a
    // position the user cannot find in their sheet is no use to them.
    renamedColumns: renamed.map((entry) => ({ ...entry, column: entry.column + colIndex })),
    flattenedCells,
    demotedKeys,
    tableStartRow: relStart >= 0 ? relStart + rowIndex : -1,
  };
}

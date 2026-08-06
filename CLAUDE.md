# CLAUDE.md

Guidance for Claude Code (claude.ai/code) working in this repository.

[BEHAVIOUR.md](BEHAVIOUR.md) covers how a worksheet maps to INC, the commands,
and every user-visible rule — read it first and don't duplicate it here.
[README.md](README.md) is the developer entry point: how to build, test and
sideload, plus the project layout. [DEPLOY.md](DEPLOY.md) covers the site layout,
releasing and distribution, and [INSTALL.md](INSTALL.md) is the sideload guide for
a lay user. This file records only what those don't: the rules and invariants that
aren't visible in the code.

`BEHAVIOUR.md` and `INSTALL.md` are also rendered as pages on the site, so they
are written for someone who has never seen a repository. Keep developer detail out
of them; it belongs in `README.md` or here.

## The one hard rule

INC parsing and serialization are delegated to the npm package
[`inccsv`](https://github.com/mroughan/IncCSV.js), the JS reference
implementation. **Never hand-write INC parsing or emitting**, however small the
case looks — the point is to stay spec-aligned with the Julia/Python/JS
implementations rather than to grow a fourth dialect.

Likewise, `src/taskpane/excelAdapter.mjs` is the **only** module permitted to call
`Excel.run`. Everything in `src/core/` stays framework-agnostic and operates on
plain 2-D arrays, which is what makes it testable under `node --test` and
reusable by a web app later. Keep new conversion logic there, not in the adapter.

## `inccsv` data shapes

Not obvious from the call sites, and easy to get wrong:

- `parseInc` returns `{ metadata, columns, rows }` where `rows` is an **array of
  objects keyed by column name** — not a 2-D array.
- Metadata **sections are nested objects**: `metadata.spreadsheet_cells = { B3: "..." }`.
- `writeInc` consumes that same shape and **sorts** its output (scalars first,
  then sections, alphabetically). Ordering is therefore cosmetic; round-trip
  identity survives because import reads cells by address, not by position.

## Invariants to preserve

- The grid → inc → grid → inc round-trip is **stable by construction** and
  asserted in `test/core.test.mjs`. If you change core logic, that test must
  still pass unmodified.
- `incFromGrid` takes an optional `text` grid (Excel's displayed strings) that
  **defaults to `values`**. That default is what keeps the core usable and
  testable without Office — don't make `text` required.
- Values only, like "Save As CSV": formulas are never written.
- **One rule decides every cell handed to `inccsv`, metadata and CSV body alike:
  the integer when the cell genuinely holds an integer *and* displays it unchanged,
  otherwise the string the sheet shows.** `isPlainInteger` in `incFromGrid.mjs` is
  that rule; `metaCell` and `csvCell` apply it, differing only in that metadata is
  trimmed (INC has nowhere to put surrounding whitespace) and CSV is not (a quoted
  field carries it).

  The "displays it unchanged" half is what keeps guesswork out. A **date**'s raw
  value is an integer serial, so a rule based on the raw type alone wrote `46203` —
  meaningless to a reader. `1,234`, `12.00`, `$1,500.00` and `(3)` are integers
  underneath too, and all keep their formatting. Booleans and decimals are not
  integers at all, so `TRUE` and `12.50%` go through as shown.

  Keeping the integer where both agree is what preserves INC's integer type
  (`version = 1`, not `version = "1"`) and with it the byte-exact `inc → grid → inc`
  round trip. Don't drop either half: displayed-text-only quotes every number, and
  raw-value-only resurrects the serial-date bug.
- The `[spreadsheet_cells]` section is a deliberate, spec-legal extension (the spec allows
  extra sections). Other INC readers see a normal table plus metadata. Its name
  **describes the content, not this add-in** — every name on INCspec's
  recommended-sections list (`columns`, `structure`, `rights`, `process`) names
  what is in the section, and cells with A1 addresses are not Excel-specific, so a
  converter for another spreadsheet can write the same section. Being compound
  also keeps it from being a name a user plausibly types as a scalar property,
  which is the collision the writer has to error on. Don't rename it back to a
  vendor or tool name. The single source of the string is `CELLS_SECTION` in
  `incFromGrid.mjs`.
- **The reader gives no section special treatment — including `[spreadsheet_cells]`.** It
  never places a value at a position inferred from a key; metadata is
  transcribed as `key | value` rows and that is all. This is the spec's design
  bias — "explicit (simple) rules over clever inference", and readers liberal in
  what they accept — and it is why the add-in shows the same file the same way
  the Python and Julia implementations do. Do not add address-aware reading
  back; the loss of layout on import is deliberate.
- Writing merges a typed `[spreadsheet_cells]` section with the generated stray-cell
  entries, which is what makes `inc → grid → inc` byte-exact. A key present in
  both is ambiguous and **must error** rather than overwrite.
- **Metadata occupies columns A and B, and only those.** A is the key or `[name]`
  header, B is the value. Column C rightwards is *never* metadata, so those cells
  go to `[spreadsheet_cells]` even on an otherwise valid property row. Deciding a
  row's meaning from two fixed columns is what keeps the preamble a shape the user
  can see, rather than one the writer infers per row — don't reintroduce
  "whichever cells happen to be non-blank".
- **A must be usable as a name; B may be empty.** An empty value is legal INC
  (`metadata-syntax.md`: "An empty value is allowed and MUST be read as the empty
  string"), so a key with nothing beside it stays a key — demoting it lost the
  fact that the user wrote a key, and inside a section left the section empty,
  which every conforming reader rejects. `inccsv` renders it `k = ""`; bare `k =`
  is the same value and we hand-write neither. The guard on A is `NAME_RE`, the
  spec's name rule; without it the writer emits names containing whitespace or
  `=`, and `a=b = 1` reads back as a *different* key with a different value.
- **A section that ends up with no properties is an error.** Invalid INC — readers
  MUST reject it and all three implementations do — so writing one produces a file
  nobody, this add-in included, can open. `inccsv`'s writer did not catch it when
  this was written, and an upstream error could not name the sheet row anyway, so
  the check is ours. Two details are load-bearing:
  - It runs **after** the `[spreadsheet_cells]` merge. A user may declare that
    section with nothing under it and have the generated entries fill it, and that
    file is valid. Checking before the merge would reject it wrongly.
  - The usual cause is the **demotion rule**, not an empty section: every row under
    the header had an unusable key, so nothing was left. The two rules interact, and
    the demotion rule can therefore manufacture an invalid file. The message names
    those rows and their faults, or it reads as a complaint about a section the user
    plainly did fill in.
- **Bracketed intent errors; unbracketed content is demoted.** `[my section]`
  cannot be a section name, but the user plainly meant one, so it is an error
  naming the row. A bare cell that cannot be a name declares nothing, so it
  becomes a stray cell with its address. Keep that asymmetry: it is the difference
  between a mistake and content that simply isn't metadata.
- **The metadata/table split is the user's choice, not a guess, and it has no
  default.** The task pane's header-row field starts **empty** — a placeholder,
  not a value — and export refuses until the user gives a row or picks `Detect
  automatically`. Don't prefill it: a wrong row here does not fail, it silently
  writes metadata out as CSV data rows, which the user only discovers on opening
  the file. `incFromGrid` takes `tableStartRow` as a row number or the literal
  `"auto"`; when detection runs, the row it chose comes back in the return value
  and the task pane reports it. Don't make detection the product default again —
  it is the one inference left in the writer, and it is opt-in on purpose.
- **Nothing is changed silently.** The writer alters exactly two things without
  failing, and reclassifies one, and reports all three.
  1. A **column header** that is duplicated or empty, renamed following pandas
     (`score.1`, `Unnamed: B`) because `rows` is keyed by column name and
     duplicates would collapse. Returned in `renamedColumns`.
  2. A **line break in a metadata cell**, replaced by a single space (absorbing
     whitespace either side of it). INC metadata is one line per value and defines
     no newline escape — only `\"` and `\\` — so the break cannot be carried at
     all, and a writer MUST reject one; erroring instead would block a normal
     sheet over a line break in a note. Returned in `flattenedCells`, keyed by
     A1 address. Metadata only: the CSV body quotes breaks correctly and is left
     alone. Flattening is **idempotent**, which is what keeps the round-trip
     stable. If INCspec ever adds a `\n` escape, this is the code to delete.
  3. A **column A cell that cannot be a key** — prose, or text containing `=`,
     `#`, `;`, `[`, `]` — which becomes a `[spreadsheet_cells]` entry instead,
     taking the value beside it with it. Nothing is altered here, but column A is
     *the key column*, so content there looks like a key and silently is not one.
     Returned in `demotedKeys` with the address, the text, which characters are at
     fault, and the value's address. Only column A is reported: a cell in B alone,
     or from C on, is documented as never being metadata, so warning about those
     would bury this in noise.

  Trimming surrounding whitespace stays silent, by contrast — it is uniform for
  every value and changes no text. All three lists are surfaced in the task pane. If
  you add another adjustment, report it the same way; if you make one silent, that
  is a regression. Everything else ambiguous is an error.
- **Mac cannot replace a file, so exports never rely on it.** Excel on Mac shows a
  save panel, offers to replace an existing file, accepts the answer and then
  writes nothing, telling neither the user nor the page. Three responses, and all
  three should stay:
  1. On Mac the filename ends with `fileStamp()`, which makes a clash unlikely
     rather than impossible — two exports in the same second still collide, and the
     save panel lets the user type any name they like. Mac only: elsewhere the host
     replaces files properly, so the suffix would be noise. Decided **before** any
     dialog, so every message names the file the user will actually be offered.
  2. On Mac a second dialog appears before the save panel, every time, with a
     single OK. Separate from the content warning deliberately: that one is about
     what is *in* the file, this is about the panel a moment away.
  3. On Mac the status line says the file was **sent**, in `warn` amber, never
     "Exported" in green. The anchor download reports nothing, so green would be a
     claim we cannot support.

  Gated on `Office.PlatformType.Mac`, captured from `Office.onReady`'s `info`. iPad
  shares the webview and probably the defect, but that is untested — don't widen the
  gate on a guess.
- **Every warning and error is acknowledged, not just displayed.** Both go through
  `dialog.html` via the Office Dialog API, so a disclosure cannot be missed by not
  looking at the pane. There are two modes, and which one applies depends on
  whether anything is still to be decided:
  - `notify()` — one OK button, for a refusal or something already done.
  - `confirmWrite()` — OK plus **Cancel**, raised **before** `triggerDownload`, so
    declining leaves nothing on disk. Do not move the download back above this
    call: a warning about a file already saved is a notification, not a choice.
    It also carries `metadataText` for the preview described below.

  **Export and Preview share `prepareExport()`**, which resolves the split, reads
  the sheet, builds the text and describes every adjustment — everything an export
  does except write. Keep it that way: a preview that checked the sheet differently
  from the export it previews would be worse than none, because it would report a
  file that then differs. Preview uses the `info` kind, not `warn`: nothing has
  happened and nothing is being decided.

  The confirm dialog shows **the metadata verbatim**. That text is
  `writeMetadata(metadata)` from `inccsv` — the same function `writeInc` calls — so
  the preview is the file's own bytes, asserted in the tests by checking that
  `text` starts with the delimiter, `metadataText`, and the delimiter again. Do not
  slice it out of the finished string: that would be parsing INC, and it would
  drift. It travels in the dialog URL, so `previewText` caps it at 4000 characters
  and says when it has — a preview that stops short without saying so is worse
  than none.

  Rules that keep it safe: the pane text is set **first and always**, so the dialog
  is a second copy rather than the only one; `openDialog` resolves a distinct
  `"unavailable"` so a question is never silently read as an answer; and
  **cancel is the default** for the ambiguous routes — Escape, and closing the
  window with its own control. `ok`/`info` messages never raise a dialog; a popup
  on every successful export would train the user to dismiss without reading.

  If no dialog can be shown, `confirmWrite` **proceeds**. These warnings disclose
  unavoidable adjustments, not destructive acts, so losing the user's export
  because a window would not open is the worse failure. The pane keeps the warning.
  Note Office on the web may refuse a dialog opened after an `await`, treating it
  as not user-initiated, so that path is reachable in practice.
- **The dialog answers exactly once.** `dialog.js` guards with a `replied` flag,
  and only Escape is handled in JS — Enter activates the focused button natively,
  so intercepting it too would send two conflicting answers in confirm mode. The
  focused button is the *safe* one (Cancel in confirm mode), which is therefore
  also what Enter does.
- `incFromGrid` returns `{ text, renamedColumns, flattenedCells, tableStartRow }`,
  not a bare string. Positions in errors and in both report lists are **absolute
  sheet rows, columns and A1 addresses**, not offsets into the used range — a
  position the user cannot find is no use.
- Trailing columns are trimmed only when blank in *every* row. Trimming on the
  header row alone silently dropped the values underneath it.

## Tests

```bash
npm test                                          # all core unit tests
node --test test/core.test.mjs                    # one file
node --test --test-name-pattern "round-trip"      # one test
./test/interop/run.sh                             # cross-implementation check
```

The interop script builds local Python/Julia environments under `test/interop/`
(gitignored) and skips either if the interpreter is absent.

All fixtures, `[structure]` included, are checked for **self-identity** — the
round-trip must reproduce the original. Earlier this was not possible: no writer
re-applied a declared `[structure]` delimiter, so a tab-delimited file came back
comma-delimited and the harness could only compare implementations against each
other. `IncCSVExcel` now depends on a revision of `inccsv` that honours it, and
all three implementations agree, so the weaker check has been removed.

**`inccsv` is a normal semver dependency again** — `^0.2.0`, resolved from the npm
registry. It was pinned to a git commit while 0.1.2 was the latest release, because
0.1.2 predated the `[structure]`-on-write fix. 0.2.0 (30 July 2026) contains that
and every writer defect this project reported upstream: empty sections,
out-of-type values, invalid names and unquoted surrounding whitespace are all
rejected or escaped now, and the `writeCsv` duplicate-column bug is gone.

(Those reports were drafted in a memo that was never committed and is no longer
on disk. Nothing depends on it — 0.2.0 fixed everything it raised — but two
citations of it survived here longer than the file did, which is the same class
of defect as a stale comment. What is still *un*reported is `parseCsv`'s
duplicate-column data loss, described in point 2 below.)

## Upstream state, and what is still open

`inccsv` 0.2.0 closed the items this file used to list as pending. What remains:

1. **`NAME_RE` and the empty-section check are now backstopped, not load-bearing.**
   `writeInc` validates names and rejects empty sections itself, so a bug in our
   classification can no longer emit an invalid file. Keep both anyway, for the
   reason recorded when this was first discussed: upstream cannot name the *sheet
   row*, and `NAME_RE` also answers a question upstream cannot — whether a cell in
   column A is a key at all, or content that is not metadata. Only drop them if the
   product decision changes to "prose in column A is an export error".

2. **`buildColumnNames` is now optional, and probably still worth keeping.**
   `writeCsv` handles positional rows correctly as of 0.2.0
   (`writeCsv(["name","score","score"], [["Ada","1","2"]])` → `Ada,1,2`), so
   duplicate and empty headers could pass through untouched and `renamedColumns`,
   `describeRenames` and the `Unnamed: <letter>` convention could all go. Two
   reasons not to rush it: files would carry `date,temp,,temp` instead of
   `date,temp,Unnamed: C,temp.1`, which is a user-visible change rather than a
   simplification; and **`parseCsv` still loses a value on duplicate names when
   *reading*** — `name,score,score` with `Ada,1,2` reads back as
   `{name:"Ada", score:"2"}`. Our export path never reads CSV, but **import does**,
   so an imported file with duplicate headers silently loses a column. That is the
   one upstream issue still open, and it is worth reporting before changing this.

3. **Dates are settled.** A date cell now writes the date it displays, in metadata
   and in the CSV body, because its integer serial never matches its displayed text.
   This closes the "dates export in the local format" decision in TODO.md for the
   *serial* half of it. What remains is a presentation question, not a bug: the date
   written is whatever Excel shows, so a sheet formatted `30/6/2026` exports that
   rather than ISO. Emitting ISO regardless would need the cell's number format,
   which only `excelAdapter` can see.

## Formatting

`npm run lint` does not enforce Prettier. Run `npx prettier --check "src/**/*.mjs"
"test/**/*.mjs"` before finishing, or formatting drifts silently.

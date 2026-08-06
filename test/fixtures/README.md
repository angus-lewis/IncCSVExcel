# Manual-test fixtures

These are inputs for testing the add-in **inside Excel**. Nothing here is used by
`npm test` — the automated tests build their grids in `test/core.test.mjs`, so
they need no files.

| File | What it is |
|---|---|
| `manual-test.xlsx` | Five sheets, one scenario each. **Start here.** |
| `build-xlsx.mjs` | Generates the workbook. The `.xlsx` is committed output. |
| `test-sheet.csv` | The same shape as sheet 1, for opening with *File → Open*. |
| `test-sheet.tsv` | The same again, for pasting into A1. |

## `manual-test.xlsx`

Activate a sheet, open the task pane, set the header row, and export. The sheet
names say what should happen.

| Sheet | Header row | Expected |
|---|---|---|
| **Kitchen sink** | 9 | Exports, with all three disclosures at once |
| **Clean** | 4 | Exports with **no dialog at all** (bar the Mac save notice) |
| **Plain CSV** | 1 | Exports with no `---` block — same as "Save As CSV" |
| **Duplicate key** | 4 | **Fails:** `Duplicate key "title" … at row 2` |
| **Empty section** | 5 | **Fails:** `Section [columns] at row 1 has no properties …`, naming rows 2 and 3 |

Both failure messages were checked against the writer, not just predicted.

Save the `.inc` files you get into **`manual-test-out/`**, which is gitignored.
They are output, not fixtures — the seven that used to sit in this directory were
committed by accident.

**Kitchen sink** is built so one export exercises everything the writer reports:

- `B3` holds a line break, so it is flattened to a space and the cell named;
- `A6` is prose, so it is demoted to `[spreadsheet_cells]` and reported;
- `C7` is a stray cell beyond column B, recorded by address and *not* reported;
- `C9` has no header → `Unnamed: C`; `D9` repeats `temp` → `temp.1`;
- `B2` is a plain integer, so it stays `version = 1` rather than `"1"`;
- row 10 onwards carries a **real date**, a **percentage**, a **boolean**,
  **currency**, a **thousands-separated** number and a **formula**.

That last group is why a workbook exists at all. A `.csv` has no cell formats, so
Excel guesses on open and the displayed-text rule is never properly tested — the
whole point is that `30/6/2026` is stored as the serial `46203`, `50%` as `0.5`,
and `$1,500.00` as `1500`, and the file must contain what the sheet *shows*.

## Regenerating

```bash
node test/fixtures/build-xlsx.mjs
```

No dependencies: an `.xlsx` is a zip of XML, and `zip` is already on macOS, Linux
and Git for Windows. Edit `build-xlsx.mjs` rather than the workbook — a file
saved back out of Excel picks up that session's theme, print areas and any
sideloaded add-in's `xl/webextensions/`, none of which shows up in a diff.

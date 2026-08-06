# What INC for Excel does with your sheet

INC for Excel converts a worksheet to and from the **INC** (INI-CSV) file format —
a CSV file with a small, human-readable INI-style metadata block on top. See the
[INC specification](https://github.com/mroughan/INCspec) for the format itself;
this page is about what the add-in does with *your* spreadsheet, including the
places where the answer is not obvious.

Everything happens inside Excel's built-in webview. Your data never leaves your
machine.

> **Two things to know before you rely on it.** Much of this add-in was written
> with the assistance of a large language model — see the
> [third-party notices](https://github.com/angus-lewis/IncExcel/blob/main/THIRD-PARTY-NOTICES.md)
> for what the licence audit does and does not establish. And it has only been
> exercised against **Excel for Mac**: Windows, the web version and iPad are
> implemented and believed to work, but are unverified. Keep a copy of anything
> you care about.

## The three commands

- **Export to INC** — saves the active sheet as an `.inc` file. On Mac the name it
  proposes ends with a timestamp (`Sheet1-20260802-143512.inc`), to reduce the
  likelihood of a clash with a file you already have — see the Mac note below for
  why that matters.
- **Preview metadata** — shows the metadata an export would produce, and writes
  nothing. It runs the same read and the same checks as Export, so a sheet that
  cannot be exported tells you here instead of when you wanted the file.
- **Import INC** — reads an `.inc` (or plain `.csv`) file into a new worksheet.

## Cells are written as they appear

Like Excel's "Save As CSV", every cell is written as its **displayed value** — in
the metadata *and* in the table body. Formula results, not formulas; dates as
shown (`2026-06-30`), `50%`, `$1,500.00`, `TRUE`/`FALSE`. What you see in the
sheet is what lands in the file.

The one exception keeps a useful type rather than adding a format: a cell that
genuinely holds a **whole number and displays it unchanged** is written as an INC
integer, so `version = 1` stays `1` and not `"1"`. Anything else — a date (whose
underlying value is a serial number), a percentage, a formatted figure like `1,234`
— is written exactly as displayed.

The delimiter is always a comma (Excel switches the list separator by locale; this
add-in does not). Lossiness is on par with CSV.

## How a worksheet maps to INC

A single sheet is split into a *preamble* (rows above the data table) and the
*table* itself:

**In the preamble, metadata lives in columns A and B only.** Column A holds the
key or the section header, column B holds the value.

| In the sheet | Becomes in the `.inc` file |
|---|---|
| The data table (header row + data rows) | The CSV body |
| `[name]` in column A | An INI section header |
| `key` in A, `value` in B | An INI property `key = value` |
| `key` in A, B empty | An INI property with an empty value, `key = ""` |
| Anything else in the preamble | A `[spreadsheet_cells]` entry keyed by address, e.g. `B3 = "lorem ipsum"` |

Column A cannot be empty for a property or a section, but column B can — an empty
value is legal INC, so a key with nothing beside it stays a key.

Four things become `[spreadsheet_cells]` entries rather than metadata, and in each
case the cell's content and address are preserved:

- **every cell from column C rightwards**, whatever else is on the row;
- a **value in B with no key in A**;
- a **value in B beside a section header** — a header takes no value;
- a **column A cell that cannot be a name**. INC names cannot contain spaces or
  `[`, `]`, `=`, `#`, `;`, so a line of prose in column A is a stray cell rather
  than a key. Because column A is the key column, this one is **reported before the
  file is written** — naming the cell, the offending characters, and the value that
  came with it — since text there looks like a key and would otherwise silently not
  be one. Stray cells in column B or beyond are not reported: never being metadata
  is those columns' normal behaviour.

The one exception is a **section header whose name is unusable**, such as
`[my section]` or `[]`. Brackets state the intent plainly, so that is an error
naming the row rather than a quiet demotion to a stray cell.

Export also fails if a **section ends up with no properties**, because a file with
an empty section cannot be read back — not by this add-in, nor by any other INC
reader. The commonest cause is the rule above: every row under the header had a key
that could not be used, so nothing was left in the section. The error names the
header's row and the rows that emptied it:

```
Section [columns] at row 3 has no properties — a section must have at least one,
and a file with an empty section cannot be read back. Row 4 (“te=mp” contains
“=”) and row 5 (“bad key” contains spaces) could not be used as keys, so nothing
was left in it. Fix those keys, or remove the section header.
```

## Line breaks in metadata cells

INC metadata is one line per value, and the format has no escape for a newline —
the only escapes are `\"` and `\\`. So a cell with a line break in it (Alt+Enter)
cannot be written as it stands. Rather than refuse the export, **the break is
replaced by a single space and the task pane names the cell**, in the same way as a
column rename. Whitespace either side of the break is absorbed into that space.

This applies to metadata only. A line break in a **data** cell is written normally,
quoted, because the CSV component handles it — the asymmetry is INC's, not the
add-in's.

## On Mac: give the file a name that does not exist yet

**Excel on Mac cannot replace a file.** If you type a name that is already in the
folder, its save panel asks whether to replace it, accepts your answer, and then
writes nothing. Nothing reports the failure — not the panel, and not the add-in,
which is never told what became of the download.

Two things follow, and the add-in does both:

- the proposed filename ends with a timestamp on this platform, to reduce the
  likelihood of a clash — it lowers the odds rather than removing them, so the name
  is still worth a glance;
- a dialog appears before every export on Mac saying so, and the status line
  afterwards says the file was *sent* rather than saved, in amber rather than
  green, because that is all it can honestly claim.

If you want to supersede an earlier file, move or rename the old one first. Nothing
in an add-in can reach past this — Office.js has no file-saving API, and the
download channel a task pane does have refuses to overwrite on this platform.

Windows and Office on the web replace files normally. iPad uses the same webview as
Mac and probably behaves the same way, but that is untested, so the warning is
shown on Mac only.

## Where the table starts

Splitting a sheet into metadata and table is the one thing the add-in cannot
work out for itself, so **you say where the header row is**. Rows above it become
metadata.

**There is no default row.** The field starts empty, and nothing is exported
until you either fill it in or choose detection. A prefilled value would be a
guess, and the wrong guess here does not fail — it quietly writes your metadata
out as ordinary CSV rows, which you would only notice on opening the file.

Choosing **Detect automatically** takes the bottom-most contiguous block of
non-empty rows, treating a **blank row** as the separator. Detection is still a
guess, so the task pane reports the row it picked and you can override it.

Setting the header row to **1** exports the whole sheet as CSV with no metadata
at all — the same result as Excel's "Save As CSV".

## Column headers

A CSV column name has to be unique and non-empty, so two headers reading `score`,
or a header cell left empty, cannot be written through as they are. Such headers
are renamed using the same conventions as pandas — a repeat gains `.1`, `.2`, and
an empty header becomes `Unnamed: <column letter>` — the letter Excel prints on
the column heading, so you can find it:

| Sheet header | Written as |
|---|---|
| `name`, `score`, `score` | `name`, `score`, `score.1` |
| `name`, ``, `score` | `name`, `Unnamed: B`, `score` |
| `score`, `score`, `score.1` | `score`, `score.2`, `score.1` |

No values are lost — each column keeps its own data — and **you are told exactly
what was renamed**, naming the sheet column. A rename you are told about is
something you can act on; a silent one is not.

## Warnings, and the preview

Warnings and errors both appear in the task pane *and* in a dialog you have to
dismiss, so a change to your data cannot be missed by not looking at the pane.
Successful exports with nothing to report do not interrupt you.

When the file will not match your sheet exactly — a renamed column, a flattened
line break — the dialog appears **before anything is saved** and offers **Cancel**
as well as **Export anyway**. Cancelling writes no file and leaves the sheet
untouched, so you can fix the sheet and try again. Cancel is the default: it is
what Escape and closing the dialog window both do.

That dialog also shows **the metadata exactly as it will be written**, so you can
read the preamble the add-in built from your sheet before committing to it — which
keys it found, which cells it could not use as keys, and how each value is
formatted. It is the file's own text, not a rendering of it.

A clean export raises no dialog at all, so **Preview metadata** is there when you
want to look anyway. It shows the same block, with the same warnings if there are
any, and never writes a file.

## What round-trips, and what does not

Example sheet → file:

```
---
title = Sensor readings
version = 1
[columns]
temperature = Celsius
time = seconds
[spreadsheet_cells]
B3 = captured 2026
---
time,temperature
0,21.4
1,21.7
2,22
```

The `[spreadsheet_cells]` section is valid INC metadata (the spec allows extra sections), so
other INC readers load the file as a normal table plus metadata.

**Import does not put those cells back where they were.** Reading gives no
section special treatment: `[spreadsheet_cells]` arrives as ordinary `key | value` rows in
the metadata block, exactly as every other INC implementation sees it, and the
reader never places a value at a position it inferred from a key. So the section
records *where a stray cell was*, for a human or a later tool to use; it is not a
restore mechanism. Export captures layout, import does not replay it — the same
one-way loss as "Save As CSV".

Round-tripping a **file** is exact: importing an `.inc` and exporting it again
reproduces it byte for byte, because typed `[spreadsheet_cells]` rows merge back into the
same section. Round-tripping a **sheet** is not: a stray cell comes back as a
metadata row rather than a cell. If a sheet has both a stray cell and a typed
`[spreadsheet_cells]` row claiming the same address, export fails rather than silently
dropping one of them.

---

Installing the add-in: [INSTALL.md](INSTALL.md).
Source, licence and developer notes: [README.md](README.md).

import { describe, test } from "node:test";
import assert from "node:assert/strict";
import { parseInc } from "inccsv";

import { columnToLetters, toA1 } from "../src/core/address.mjs";
import { detectTableStartRow } from "../src/core/tableDetect.mjs";
import { incFromGrid } from "../src/core/incFromGrid.mjs";
import { incToGrid } from "../src/core/incToGrid.mjs";
import { SHEET_NAME_MAX, sanitizeSheetName, uniqueSheetName } from "../src/core/sheetName.mjs";
import { joinList } from "../src/core/text.mjs";

test("address: column index -> letters, including the wrap boundaries", () => {
  for (const [idx, letters] of [
    [0, "A"],
    [25, "Z"],
    [26, "AA"],
    [27, "AB"],
    [701, "ZZ"],
    [702, "AAA"],
  ]) {
    assert.equal(columnToLetters(idx), letters);
  }
  assert.throws(() => columnToLetters(-1));
  assert.throws(() => columnToLetters(1.5));
});

test("address: A1 build", () => {
  assert.equal(toA1(2, 1), "B3");
  assert.equal(toA1(0, 0), "A1");
  assert.equal(toA1(11, 26), "AA12");
});

test("tableDetect: blank row separates preamble from table", () => {
  const values = [
    ["title", "My data"],
    [null, null],
    ["name", "score"],
    ["Ada", 21],
  ];
  assert.equal(detectTableStartRow(values), 2);
});

test("tableDetect: whole sheet is the table when no blank row", () => {
  const values = [
    ["name", "score"],
    ["Ada", 21],
  ];
  assert.equal(detectTableStartRow(values), 0);
});

test("tableDetect: empty grid has no table", () => {
  assert.equal(detectTableStartRow([]), -1);
  assert.equal(detectTableStartRow([[null, ""]]), -1);
});

test("incFromGrid: basic preamble + table matches the spec shape", () => {
  const values = [
    ["title", "Basic data"],
    ["version", 1],
    ["[columns]", null],
    ["score", "points"],
    [null, null],
    ["name", "score"],
    ["Ada", 21],
    ["Babbage", 12],
  ];
  const inc = incFromGrid({ values }).text;
  const parsed = parseInc(inc);
  assert.equal(parsed.metadata.title, "Basic data");
  assert.equal(parsed.metadata.version, 1); // typed as integer
  assert.deepEqual(parsed.metadata.columns, { score: "points" });
  assert.deepEqual(parsed.columns, ["name", "score"]);
  assert.deepEqual(parsed.rows, [
    { name: "Ada", score: "21" },
    { name: "Babbage", score: "12" },
  ]);
});

test("incFromGrid: stray cells become an [spreadsheet_cells] section keyed by address", () => {
  const values = [
    ["title", "Data"],
    [null, "lorem ipsum"], // B2 stray
    [null, null],
    ["a", "b"],
    ["1", "2"],
  ];
  const parsed = parseInc(incFromGrid({ values }).text);
  assert.deepEqual(parsed.metadata.spreadsheet_cells, { B2: "lorem ipsum" });
});

// Metadata lives in columns A and B, and nowhere else: A is the key or section
// header, B is the value. The restriction is what makes the preamble readable as
// a two-column table rather than a shape the writer has to infer per row.
describe("incFromGrid: metadata occupies columns A and B only", () => {
  const TABLE = [
    [null, null],
    ["n", null],
    ["1", null],
  ];
  const meta = (values, tableStartRow) =>
    parseInc(incFromGrid({ values, tableStartRow }).text).metadata;

  test("A is the key, B is the value", () => {
    assert.deepEqual(meta([["k", "v"], ...TABLE], 2), { k: "v" });
  });

  test("a value with no key is a stray cell", () => {
    assert.deepEqual(meta([[null, "v"], ...TABLE], 2), {
      spreadsheet_cells: { B1: "v" },
    });
  });

  test("column C onwards is never metadata, even on a valid property row", () => {
    assert.deepEqual(meta([["k", "v", "c", "d"], ...TABLE], 2), {
      k: "v",
      spreadsheet_cells: { C1: "c", D1: "d" },
    });
  });

  test("a cell in column C alone is a stray cell", () => {
    assert.deepEqual(meta([[null, null, "c"], ...TABLE], 2), {
      spreadsheet_cells: { C1: "c" },
    });
  });

  // A section header takes no value, so a cell beside it is not part of it. It is
  // kept by address rather than dropped or folded into the section.
  test("a value beside a section header is a stray cell", () => {
    assert.deepEqual(meta([["[a]", "note"], ["k", 1], ...TABLE], 3), {
      a: { k: 1 },
      spreadsheet_cells: { B1: "note" },
    });
  });

  test("a section header keeps its section while B and C become stray", () => {
    assert.deepEqual(meta([["[a]", "note", "c"], ["k", 1], ...TABLE], 3), {
      a: { k: 1 },
      spreadsheet_cells: { B1: "note", C1: "c" },
    });
  });

  // Brackets declare intent, so an unusable section name is an error: the user
  // meant a section, and `[a b]` would be a name no INC reader accepts.
  for (const [label, cell] of [
    ["spaces in the name", "[a b]"],
    ["an empty name", "[]"],
    ["a whitespace-only name", "[ ]"],
  ]) {
    test(`a section header with ${label} is rejected`, () => {
      const values = [[cell, null], ["k", 1], ...TABLE];
      assert.throws(() => incFromGrid({ values, tableStartRow: 3 }), /is not usable/);
    });
  }

  // Without brackets there is no declared intent, so a cell that cannot be a key
  // is simply not metadata. Its content is preserved by address.
  test("prose in column A is a stray cell, with its value", () => {
    assert.deepEqual(meta([["Sensor readings", 2026], ...TABLE], 2), {
      spreadsheet_cells: { A1: "Sensor readings", B1: 2026 },
    });
  });

  // A and B both empty carries nothing, so it contributes nothing. A blank row in
  // the preamble is layout, and layout is not preserved either way — see the
  // one-directional note in incToGrid.
  test("a row with A and B both empty contributes no property", () => {
    assert.deepEqual(meta([["k", 1], [null, null], ["j", 2], ...TABLE], 4), { k: 1, j: 2 });
  });

  test("empty strings in A and B count as empty, not as a key", () => {
    assert.deepEqual(meta([["", ""], ["k", 1], ...TABLE], 3), { k: 1 });
  });

  // ...but the row is only skipped if it is blank everywhere. A and B empty with
  // something further right still yields that cell.
  test("A and B empty with content in C keeps the C cell", () => {
    assert.deepEqual(meta([["k", 1], [null, null, "c"], ...TABLE], 3), {
      k: 1,
      spreadsheet_cells: { C2: "c" },
    });
  });

  // Column A is the key column, so content there that cannot be a name looks like
  // a key and silently is not one. That is reported so the user can rename it.
  test("a demoted key is reported, with its address, text and faults", () => {
    const { demotedKeys } = incFromGrid({
      values: [["Sensor readings", 2026], ...TABLE],
      tableStartRow: 2,
    });
    assert.deepEqual(demotedKeys, [
      { address: "A1", text: "Sensor readings", faults: ["spaces"], valueAddress: "B1" },
    ]);
  });

  test("a demoted key with no value beside it reports no value address", () => {
    const { demotedKeys } = incFromGrid({
      values: [["Sensor readings", null], ...TABLE],
      tableStartRow: 2,
    });
    assert.equal(demotedKeys[0].valueAddress, null);
  });

  test("every disallowed character is named, breaks apart from spaces", () => {
    const faults = (text) =>
      incFromGrid({ values: [[text, 1], ...TABLE], tableStartRow: 2 }).demotedKeys[0].faults;
    assert.deepEqual(faults("a b"), ["spaces"]);
    assert.deepEqual(faults("a\nb"), ["line breaks"]);
    assert.deepEqual(faults("a=b"), ["“=”"]);
    assert.deepEqual(faults("a #b"), ["spaces", "“#”"]);
    assert.deepEqual(faults("a[b]c;d"), ["“[”", "“]”", "“;”"]);
  });

  test("addresses are absolute when the used range is offset", () => {
    const { demotedKeys } = incFromGrid({
      values: [["my key", 1], ...TABLE],
      rowIndex: 4,
      colIndex: 2,
      tableStartRow: 6,
    });
    assert.equal(demotedKeys[0].address, "C5");
    assert.equal(demotedKeys[0].valueAddress, "D5");
  });

  test("nothing is reported when column A is a usable key", () => {
    const { demotedKeys } = incFromGrid({ values: [["title", 1], ...TABLE], tableStartRow: 2 });
    assert.deepEqual(demotedKeys, []);
  });

  // A cell in B alone, or from column C on, is documented as never being metadata,
  // so it is not a surprise and is not reported — only column A is.
  test("a stray cell outside column A is not reported as a demoted key", () => {
    const b = incFromGrid({ values: [[null, "note"], ...TABLE], tableStartRow: 2 });
    assert.deepEqual(b.demotedKeys, []);
    const c = incFromGrid({ values: [["k", 1, "note"], ...TABLE], tableStartRow: 2 });
    assert.deepEqual(c.demotedKeys, []);
  });

  test("a key containing '=' cannot be a key, so it is not written as one", () => {
    // Left as a key this would emit `a=b = 1`, which reads back as a different
    // key with a different value.
    assert.deepEqual(meta([["a=b", 1], ...TABLE], 2), {
      spreadsheet_cells: { A1: "a=b", B1: 1 },
    });
  });
});

// A section with no properties is invalid INC — every conforming reader rejects
// it, including this add-in's own import — so writing one produces a file nobody
// can open. `inccsv`'s writer does not catch it, so the check lives here, where the
// sheet row is known.
describe("incFromGrid: a section with no properties is rejected", () => {
  const TABLE = [
    [null, null],
    ["n", null],
    ["1", null],
  ];

  test("a header with nothing under it", () => {
    assert.throws(
      () => incFromGrid({ values: [["[a]", null], ...TABLE], tableStartRow: 2 }),
      /Section \[a\] at row 1 has no properties/
    );
  });

  test("two headers in a row: the empty one is named", () => {
    assert.throws(
      () =>
        incFromGrid({
          values: [["[a]", null], ["[b]", null], ["k", 1], ...TABLE],
          tableStartRow: 4,
        }),
      /Section \[a\] at row 1 has no properties/
    );
  });

  test("a header followed only by a stray cell in column B", () => {
    assert.throws(
      () => incFromGrid({ values: [["[a]", null], [null, "note"], ...TABLE], tableStartRow: 3 }),
      /Section \[a\] at row 1 has no properties.*Add a key and value beneath it/s
    );
  });

  // The case from a real sheet: the section is emptied by the demotion rule, not
  // left empty by the user, so the message has to say which rows and why.
  test("a section emptied by unusable keys names those rows and their faults", () => {
    const values = [
      ["title", "Sensor readings"],
      ["[columns]", null],
      ["te=mp", "Celsius"],
      ["bad key", "Fahrenheit"],
      ...TABLE,
    ];
    assert.throws(
      () => incFromGrid({ values, tableStartRow: 5 }),
      (error) => {
        assert.match(error.message, /Section \[columns\] at row 2 has no properties/);
        assert.match(
          error.message,
          /Row 3 \(“te=mp” contains “=”\) and row 4 \(“bad key” contains spaces\)/
        );
        assert.match(error.message, /could not be used as keys/);
        assert.match(error.message, /Fix those keys, or remove the section header/);
        return true;
      }
    );
  });

  test("one unusable key reads in the singular", () => {
    const values = [["[columns]", null], ["te=mp", "Celsius"], ...TABLE];
    assert.throws(
      () => incFromGrid({ values, tableStartRow: 3 }),
      /could not be used as a key.*Fix that key/s
    );
  });

  // Declaring [spreadsheet_cells] and letting the generated entries fill it is
  // valid, so the check must run after that merge, not before.
  test("a declared [spreadsheet_cells] filled by stray cells is not empty", () => {
    const values = [["[spreadsheet_cells]", null], [null, null], [null, "stray"], ...TABLE];
    const text = incFromGrid({ values, tableStartRow: 4 }).text;
    assert.deepEqual(parseInc(text).metadata.spreadsheet_cells, { B3: "stray" });
  });

  test("a section with a key whose value is empty is not empty", () => {
    const values = [["[a]", null], ["k", null], ...TABLE];
    const text = incFromGrid({ values, tableStartRow: 3 }).text;
    assert.deepEqual(parseInc(text).metadata.a, { k: "" });
  });

  // The point of the check: whatever we do write must survive a round trip.
  test("every file the writer produces can be read back", () => {
    const values = [["title", "ok"], ["[columns]", null], ["temp", "Celsius"], ...TABLE];
    const text = incFromGrid({ values, tableStartRow: 5 }).text;
    assert.doesNotThrow(() => incToGrid(text));
  });
});

// INC metadata values are integers or strings, and nothing else — `inccsv` rejects
// anything else, as the spec requires a writer to. Excel hands us booleans and
// decimals routinely, so those cells fall back to their displayed text.
// The task pane shows this text to the user before writing, so it has to *be* the
// file's metadata rather than a rendering of it — hence `writeMetadata`, the same
// function `writeInc` uses, instead of slicing the output.
describe("incFromGrid: metadataText previews what will be written", () => {
  const TABLE = [
    [null, null],
    ["n", null],
    ["1", null],
  ];

  test("it is exactly the block between the delimiters", () => {
    const values = [
      ["title", "Sensor readings"],
      ["[columns]", null],
      ["temp", "Celsius"],
      ...TABLE,
    ];
    const { text, metadataText } = incFromGrid({ values, tableStartRow: 4 });
    assert.equal(metadataText, "title = Sensor readings\n[columns]\ntemp = Celsius\n");
    assert.ok(
      text.startsWith(`---\n${metadataText}---\n`),
      "the preview must be the file's own metadata, byte for byte"
    );
  });

  test("stray cells and quoting appear as the file will hold them", () => {
    const values = [["note", 'He said "hi"'], [null, "loose"], ...TABLE];
    const { text, metadataText } = incFromGrid({ values, tableStartRow: 3 });
    assert.ok(metadataText.includes('note = "He said \\"hi\\""'), metadataText);
    assert.ok(metadataText.includes("[spreadsheet_cells]\nB2 = loose"), metadataText);
    assert.ok(text.startsWith(`---\n${metadataText}---\n`));
  });

  test("a sheet with no preamble previews nothing", () => {
    const { text, metadataText } = incFromGrid({
      values: [
        ["n", "m"],
        ["1", "2"],
      ],
    });
    assert.equal(metadataText, "");
    assert.ok(!text.startsWith("---"), "plain CSV has no metadata block to preview");
  });
});

// The CSV body follows the same rule as the metadata: an integer where the cell
// genuinely holds one and shows it unchanged, otherwise the displayed text.
describe("incFromGrid: the CSV body is displayed text, or a plain integer", () => {
  const body = (values, text) => incFromGrid({ values, text }).text.trim().split("\n");

  test("dates, percentages and booleans are written as displayed", () => {
    const lines = body(
      [
        ["date", "share", "ok"],
        [46203, 0.125, true],
      ],
      [
        ["date", "share", "ok"],
        ["2026-06-30", "12.50%", "TRUE"],
      ]
    );
    assert.equal(lines[1], "2026-06-30,12.50%,TRUE");
  });

  test("a plain integer is written as the integer", () => {
    const lines = body(
      [
        ["n", "m"],
        [12, -3],
      ],
      [
        ["n", "m"],
        ["12", "-3"],
      ]
    );
    assert.equal(lines[1], "12,-3");
  });

  // The formatting is what the user sees, and the comma forces quoting — so the
  // field survives as one value rather than splitting into two columns.
  test("a formatted number keeps its formatting, quoted where needed", () => {
    const lines = body([["n"], [1234]], [["n"], ["1,234"]]);
    assert.equal(lines[1], '"1,234"');
  });

  test("a blank cell stays empty", () => {
    const lines = body(
      [
        ["a", "b"],
        [1, null],
      ],
      [
        ["a", "b"],
        ["1", ""],
      ]
    );
    assert.equal(lines[1], "1,");
  });
});

describe("incFromGrid: a metadata cell is its displayed text, or a plain integer", () => {
  const TAIL = [
    [null, null],
    ["n", null],
    ["1", null],
  ];
  const value = (raw, shown) => {
    const values = [["ok", raw], ...TAIL];
    const text =
      shown === undefined
        ? undefined
        : [
            ["ok", shown],
            ["", ""],
            ["n", ""],
            ["1", ""],
          ];
    return parseInc(incFromGrid({ values, text, tableStartRow: 2 }).text).metadata.ok;
  };

  test("a boolean uses the displayed text, so it reads as Excel shows it", () => {
    assert.equal(value(true, "TRUE"), "TRUE");
    assert.equal(value(false, "FALSE"), "FALSE");
  });

  test("a decimal uses the displayed text, keeping the cell's formatting", () => {
    assert.equal(value(0.125, "12.50%"), "12.50%");
    assert.equal(value(1.5, "1.5"), "1.5");
  });

  // A cell that genuinely holds an integer *and* shows it unchanged stays an INC
  // integer, so `version = 1` is not quoted into `version = "1"`.
  test("a plain integer stays an integer", () => {
    assert.equal(value(12, "12"), 12);
    assert.equal(value(-3, "-3"), -3);
    const text = incFromGrid({
      values: [["ok", 12], ...TAIL],
      text: [
        ["ok", "12"],
        ["", ""],
        ["n", ""],
        ["1", ""],
      ],
      tableStartRow: 2,
    }).text;
    assert.match(text, /ok = 12$/m, "an integer must be written unquoted");
  });

  // A formatted number shows its formatting, not the underlying figure.
  test("a formatted number keeps the format the user sees", () => {
    assert.equal(value(1234, "1,234"), "1,234");
    assert.equal(value(1500, "$1,500.00"), "$1,500.00");
  });

  // Without a text grid `text` defaults to `values`, so a number displays as
  // itself: an integer stays typed, everything else stringifies.
  test("with no text grid, an integer stays typed and the rest stringify", () => {
    assert.equal(value(true), "true");
    assert.equal(value(1.5), "1.5");
    assert.equal(value(12), 12);
  });

  test("stray cells get the same treatment", () => {
    const values = [[null, true], ...TAIL];
    const text = [
      ["", "TRUE"],
      ["", ""],
      ["n", ""],
      ["1", ""],
    ];
    const parsed = parseInc(incFromGrid({ values, text, tableStartRow: 2 }).text);
    assert.deepEqual(parsed.metadata.spreadsheet_cells, { B1: "TRUE" });
  });

  test("the round trip stays stable", () => {
    const values = [["ok", true], ...TAIL];
    const text = [
      ["ok", "TRUE"],
      ["", ""],
      ["n", ""],
      ["1", ""],
    ];
    const first = incFromGrid({ values, text, tableStartRow: 2 }).text;
    assert.equal(incFromGrid({ values: incToGrid(first).values }).text, first);
  });

  // A date is what the "and displays it unchanged" half of the rule exists for: the
  // raw value is an integer serial, and 46203 means nothing to a reader.
  test("a date is written as the date, never as its serial", () => {
    assert.equal(value(46203, "2026-06-30"), "2026-06-30");
    assert.equal(value(46203, "30/06/2026"), "30/06/2026");
  });
});

// INC metadata is one line per value and defines no newline escape — only `\"`
// and `\\` — so a line break cannot be carried at all, and writers must reject
// one. Alt+Enter is ordinary in a spreadsheet, so the break becomes a space and
// the cell is reported, rather than the whole export failing.
describe("incFromGrid: line breaks in metadata cells", () => {
  const TABLE = [
    [null, null],
    ["n", null],
    ["1", null],
  ];
  const out = (values, tableStartRow) => incFromGrid({ values, tableStartRow });

  test("a break in a value becomes a space, and the cell is reported", () => {
    const result = out([["k", "line1\nline2"], ...TABLE], 2);
    assert.equal(parseInc(result.text).metadata.k, "line1 line2");
    assert.deepEqual(result.flattenedCells, [{ address: "B1", value: "line1 line2" }]);
  });

  for (const [label, value] of [
    ["CRLF", "line1\r\nline2"],
    ["a lone CR", "line1\rline2"],
    ["a run of breaks", "line1\n\n\nline2"],
    ["a break padded with spaces", "line1 \n line2"],
  ]) {
    test(`${label} collapses to one space`, () => {
      const result = out([["k", value], ...TABLE], 2);
      assert.equal(parseInc(result.text).metadata.k, "line1 line2");
    });
  }

  // Trimming surrounding whitespace is uniform for every value and changes no
  // text, so it stays silent — only an interior break is an alteration.
  test("a trailing break is trimmed, not reported", () => {
    const result = out([["k", "a\n"], ...TABLE], 2);
    assert.equal(parseInc(result.text).metadata.k, "a");
    assert.deepEqual(result.flattenedCells, []);
  });

  test("stray cells are flattened too, by address", () => {
    const result = out([["k", "v", "c1\nc2"], ...TABLE], 2);
    assert.deepEqual(parseInc(result.text).metadata.spreadsheet_cells, { C1: "c1 c2" });
    assert.deepEqual(result.flattenedCells, [{ address: "C1", value: "c1 c2" }]);
  });

  // A key cell containing a break fails NAME_RE (\s matches \n), so it demotes to
  // a stray cell and is flattened on that path.
  test("a break in a key cell demotes the row and flattens it", () => {
    const result = out([["k1\nk2", "v"], ...TABLE], 2);
    assert.deepEqual(parseInc(result.text).metadata.spreadsheet_cells, { A1: "k1 k2", B1: "v" });
    assert.deepEqual(result.flattenedCells, [{ address: "A1", value: "k1 k2" }]);
  });

  test("every affected cell is listed, in sheet order", () => {
    const result = out([["k", "a\nb"], [null, null, "c\nd"], ...TABLE], 3);
    assert.deepEqual(result.flattenedCells, [
      { address: "B1", value: "a b" },
      { address: "C2", value: "c d" },
    ]);
  });

  // The CSV component quotes line breaks perfectly well, so the table is not
  // touched. The asymmetry is INC's, not ours: INI metadata is line-based.
  test("a line break in a table cell is left alone", () => {
    const values = [
      ["k", "v"],
      [null, null],
      ["n", null],
      ["a\nb", null],
    ];
    const result = out(values, 2);
    assert.deepEqual(result.flattenedCells, []);
    assert.equal(parseInc(result.text).rows[0].n, "a\nb");
  });

  test("flattening is idempotent, so the round-trip stays stable", () => {
    const first = out([["k", "a\nb"], ...TABLE], 2);
    const second = incFromGrid({ values: incToGrid(first.text).values });
    assert.equal(second.text, first.text);
    assert.deepEqual(second.flattenedCells, []);
  });
});

// An empty value is legal INC — the spec allows it and reads it as the empty
// string — so a key with nothing beside it stays a key. It used to be demoted to
// a stray cell, which lost the fact that the user had written a key at all, and
// inside a section left the section empty and the file unreadable.
describe("incFromGrid: a key with no value", () => {
  const TABLE = [
    [null, null],
    ["n", null],
    ["1", null],
  ];

  test("writes the key with an empty value", () => {
    const parsed = parseInc(
      incFromGrid({ values: [["k", null], ...TABLE], tableStartRow: 2 }).text
    );
    assert.deepEqual(parsed.metadata, { k: "" });
  });

  test("belongs to the open section, which is therefore not empty", () => {
    const values = [["[a]", null], ["k", null], ...TABLE];
    const text = incFromGrid({ values, tableStartRow: 3 }).text;
    assert.deepEqual(parseInc(text).metadata, { a: { k: "" } });
    // The section has a property, so the file reads back rather than being
    // rejected as an empty section.
    assert.doesNotThrow(() => incToGrid(text));
  });

  test("sits alongside ordinary properties", () => {
    const values = [["k", null], ["t", 1], ...TABLE];
    const parsed = parseInc(incFromGrid({ values, tableStartRow: 3 }).text);
    assert.deepEqual(parsed.metadata, { k: "", t: 1 });
  });

  test("collides with a repeat of the same key", () => {
    const values = [["k", null], ["k", 1], ...TABLE];
    assert.throws(
      () => incFromGrid({ values, tableStartRow: 3 }),
      /Duplicate key "k" in the top-level metadata at row 2/
    );
  });

  // Names may not contain whitespace, so prose in column A cannot become a key —
  // writing it as one would emit a name no reader accepts. It stays a stray cell.
  test("prose in the leftmost column is still a stray cell", () => {
    const values = [["Sensor readings, 2026", null], ...TABLE];
    const parsed = parseInc(incFromGrid({ values, tableStartRow: 2 }).text);
    assert.deepEqual(parsed.metadata.spreadsheet_cells, { A1: "Sensor readings, 2026" });
    assert.ok(!("Sensor readings, 2026" in parsed.metadata));
  });

  test("round-trips: the empty value survives export -> import -> export", () => {
    const first = incFromGrid({ values: [["k", null], ...TABLE], tableStartRow: 2 }).text;
    const again = incFromGrid({ values: incToGrid(first).values }).text;
    assert.equal(again, first);
  });
});

test("incFromGrid: no preamble produces plain CSV (no metadata delimiter)", () => {
  const values = [
    ["name", "score"],
    ["Ada", 21],
  ];
  const inc = incFromGrid({ values }).text;
  assert.ok(!inc.startsWith("---"), "plain CSV must not start with a delimiter");
  assert.equal(inc, "name,score\nAda,21\n");
});

test("incFromGrid: rowIndex/colIndex offset addresses for stray cells", () => {
  // Used range starts at C5 (rowIndex 4, colIndex 2).
  const values = [
    ["title", "Data"],
    [null, "stray"], // relative B2 of range -> absolute D6
    [null, null],
    ["a", "b"],
    ["1", "2"],
  ];
  const parsed = parseInc(incFromGrid({ values, rowIndex: 4, colIndex: 2 }).text);
  assert.deepEqual(parsed.metadata.spreadsheet_cells, { D6: "stray" });
});

// A sheet can say the same thing twice; a metadata dictionary cannot. Left
// alone the later value wins silently, so each collision is an error. The
// reader rejects these files too — inccsv raises on duplicate sections and
// duplicate keys in one scope — so accepting them would mean writing files we
// could not read back.
describe("incFromGrid: duplicate metadata is rejected, not silently merged", () => {
  const TABLE = [
    [null, null],
    ["x", null],
    ["1", null],
  ];

  test("a section declared twice", () => {
    const values = [["[notes]", null], ["a", 1], ["[notes]", null], ["b", 2], ...TABLE];
    assert.throws(() => incFromGrid({ values }), /Duplicate section \[notes\] at row 3/);
  });

  test("a key repeated at the top level", () => {
    const values = [["title", "one"], ["title", "two"], ...TABLE];
    assert.throws(() => incFromGrid({ values }), /Duplicate key "title" .* at row 2/);
  });

  test("a key repeated within one section", () => {
    const values = [["[notes]", null], ["k", 1], ["k", 2], ...TABLE];
    assert.throws(() => incFromGrid({ values }), /Duplicate key "k" in \[notes\] at row 3/);
  });

  test("a name used as both a property and a section", () => {
    const values = [["notes", 1], ["[notes]", null], ["k", 2], ...TABLE];
    assert.throws(() => incFromGrid({ values }), /both a property and a section name at row 2/);
  });

  test("a property named spreadsheet_cells alongside a stray cell", () => {
    const values = [["spreadsheet_cells", 1], [null, "stray"], ...TABLE];
    assert.throws(() => incFromGrid({ values }), /"spreadsheet_cells" is used as a property/);
  });

  test("the reported row is the absolute sheet row, not the range offset", () => {
    const values = [["title", "one"], ["title", "two"], ...TABLE];
    // Used range starts at sheet row 11 (rowIndex 10), so the clash is row 12.
    assert.throws(() => incFromGrid({ values, rowIndex: 10 }), /at row 12/);
  });
});

// Metadata keys come from the user's sheet, and JavaScript objects inherit a
// dozen property names from Object.prototype. The duplicate checks above used
// `in`, which searches the prototype chain, so a key the sheet used exactly once
// was rejected as a repeat of a key that was never there. `hasOwn` asks the
// question actually intended: does this object hold the key *itself*?
describe("incFromGrid: an inherited property name is an ordinary key", () => {
  const TABLE = [
    [null, null],
    ["x", null],
    ["1", null],
  ];

  // Every own name on Object.prototype, so this keeps pace with the runtime
  // rather than with a list written today.
  const inherited = Object.getOwnPropertyNames(Object.prototype).filter(
    (name) => name !== "__proto__"
  );

  for (const name of inherited) {
    test(`"${name}" is written as a key like any other`, () => {
      const text = incFromGrid({ values: [[name, "v"], ...TABLE], tableStartRow: 2 }).text;
      assert.equal(parseInc(text).metadata[name], "v");
    });
  }

  test("an inherited name works as a section too", () => {
    const values = [["[toString]", null], ["k", "v"], ...TABLE];
    const text = incFromGrid({ values, tableStartRow: 3 }).text;
    assert.deepEqual(parseInc(text).metadata.toString, { k: "v" });
  });

  test("a genuine duplicate of an inherited name is still caught", () => {
    const values = [["toString", "one"], ["toString", "two"], ...TABLE];
    assert.throws(() => incFromGrid({ values }), /Duplicate key "toString" .* at row 2/);
  });

  test("an inherited name used as both property and section is still caught", () => {
    const values = [["valueOf", 1], ["[valueOf]", null], ["k", 2], ...TABLE];
    assert.throws(() => incFromGrid({ values }), /both a property and a section name at row 2/);
  });
});

// `__proto__` is the one exception: a plain object cannot hold it (assignment
// runs an inherited setter), and forcing it in with defineProperty produces a
// file `parseInc` silently drops the key from. Losing it quietly is the one
// outcome the writer must never produce, so it is refused with the row named.
describe("incFromGrid: __proto__ is refused rather than lost", () => {
  const TABLE = [
    [null, null],
    ["x", null],
    ["1", null],
  ];

  test("as a top-level key", () => {
    const values = [["__proto__", "evil"], ...TABLE];
    assert.throws(() => incFromGrid({ values }), /"__proto__" at row 1 cannot be used as a key/);
  });

  test("as a key inside a section", () => {
    const values = [["[notes]", null], ["__proto__", "evil"], ...TABLE];
    assert.throws(() => incFromGrid({ values }), /"__proto__" at row 2 cannot be used as a key/);
  });

  test("as a section name", () => {
    const values = [["[__proto__]", null], ["k", "v"], ...TABLE];
    assert.throws(
      () => incFromGrid({ values }),
      /"__proto__" at row 1 cannot be used as a section name/
    );
  });

  test("the refusal says the file would lose it silently", () => {
    const values = [["__proto__", "evil"], ...TABLE];
    assert.throws(() => incFromGrid({ values }), /would lose it silently\. Rename it\./);
  });

  test("nothing is polluted by the attempt", () => {
    const values = [["__proto__", { polluted: true }], ...TABLE];
    assert.throws(() => incFromGrid({ values }));
    assert.equal({}.polluted, undefined);
  });

  // In column B, or from C on, it is only ever a value — never a key — so it
  // travels as an ordinary stray cell with no refusal.
  test("as a value it is unremarkable", () => {
    const values = [["note", "__proto__"], ...TABLE];
    const text = incFromGrid({ values, tableStartRow: 2 }).text;
    assert.equal(parseInc(text).metadata.note, "__proto__");
  });
});

// Legal per metadata-syntax.md:108 — "A top-level key and a section key with
// the same name are separate scopes."
test("incFromGrid: the same key in different scopes is allowed", () => {
  const values = [
    ["title", "top"],
    ["[notes]", null],
    ["title", "inner"],
    [null, null],
    ["x", null],
    ["1", null],
  ];
  const parsed = parseInc(incFromGrid({ values }).text);
  assert.equal(parsed.metadata.title, "top");
  assert.equal(parsed.metadata.notes.title, "inner");
});

// Column names must be unique and non-empty because `rows` is keyed by name.
// Repeats gain `.1`/`.2` following pandas, and those expectations were measured
// against pandas 3.0.5 so the two agree. An empty header deliberately differs:
// pandas numbers it (`Unnamed: 2`), we use the sheet's column letter, which is
// what the user can actually find on their screen.
describe("incFromGrid: column headers are renamed, and the rename is reported", () => {
  const names = (header, row) => {
    const { text, renamedColumns } = incFromGrid({ values: [header, row] });
    return { columns: parseInc(text).columns, renamedColumns };
  };

  test("a repeated name gains .1, then .2", () => {
    assert.deepEqual(names(["name", "score", "score"], [1, 2, 3]).columns, [
      "name",
      "score",
      "score.1",
    ]);
    assert.deepEqual(names(["name", "score", "score", "score"], [1, 2, 3, 4]).columns, [
      "name",
      "score",
      "score.1",
      "score.2",
    ]);
  });

  test("each repeated name is counted separately", () => {
    assert.deepEqual(names(["a", "b", "a", "b"], [1, 2, 3, 4]).columns, ["a", "b", "a.1", "b.1"]);
  });

  test("an empty header becomes Unnamed: <column letter>", () => {
    assert.deepEqual(names(["name", "", "score"], [1, 2, 3]).columns, [
      "name",
      "Unnamed: B",
      "score",
    ]);
    assert.deepEqual(names(["", "score"], [1, 2]).columns, ["Unnamed: A", "score"]);
  });

  // The letter is the absolute sheet column, so it still points at the right
  // heading when the used range does not start at A.
  test("the letter follows the used range's offset", () => {
    const { text } = incFromGrid({
      values: [
        ["name", "", "score"],
        ["Ada", 1, 2],
      ],
      colIndex: 2, // used range starts at column C
    });
    assert.deepEqual(parseInc(text).columns, ["name", "Unnamed: D", "score"]);
  });

  test("letters carry past Z", () => {
    const header = Array.from({ length: 28 }, (_, i) => (i === 27 ? "" : `c${i}`));
    const { text } = incFromGrid({ values: [header, header.map((_, i) => i)] });
    assert.equal(parseInc(text).columns[27], "Unnamed: AB");
  });

  test("the rename steps over a name the sheet already uses", () => {
    // pandas: score,score,score.1 -> score, score.2, score.1
    assert.deepEqual(names(["score", "score", "score.1"], [1, 2, 3]).columns, [
      "score",
      "score.2",
      "score.1",
    ]);
  });

  test("names differing only in case are not duplicates", () => {
    assert.deepEqual(names(["name", "SCORE", "score"], [1, 2, 3]).columns, [
      "name",
      "SCORE",
      "score",
    ]);
  });

  test("no data is lost — every column keeps its own value", () => {
    const { text } = incFromGrid({
      values: [
        ["name", "score", "score"],
        ["Ada", 1, 2],
      ],
    });
    assert.deepEqual(parseInc(text).rows, [{ name: "Ada", score: "1", "score.1": "2" }]);
    assert.ok(text.includes("Ada,1,2"), "values must survive positionally");
  });

  test("each rename is reported with its column index and original name", () => {
    const { renamedColumns } = names(["name", "score", "", "score"], [1, 2, 3, 4]);
    assert.deepEqual(renamedColumns, [
      { column: 2, from: null, to: "Unnamed: C" },
      { column: 3, from: "score", to: "score.1" },
    ]);
  });

  test("nothing is reported when no rename was needed", () => {
    assert.deepEqual(names(["name", "score"], [1, 2]).renamedColumns, []);
  });

  // Excel's used range is often wider than the data, so trailing blank columns
  // are dropped — but only when they are blank all the way down. Judging by the
  // header row alone silently discarded the values beneath it.
  test("values under a trailing blank header are kept", () => {
    const { text } = incFromGrid({
      values: [
        ["name", "", ""],
        ["Ada", 1, 2],
      ],
    });
    assert.equal(text.trim(), "name,Unnamed: B,Unnamed: C\nAda,1,2");
  });

  test("the reported column is the absolute sheet column, not the range offset", () => {
    // Used range starts at column C (colIndex 2), so the repeat is column D.
    const { renamedColumns } = incFromGrid({
      values: [
        ["score", "score"],
        [1, 2],
      ],
      colIndex: 2,
    });
    assert.deepEqual(renamedColumns, [{ column: 3, from: "score", to: "score.1" }]);
  });

  test("a column blank in every row is still trimmed", () => {
    const { text } = incFromGrid({
      values: [
        ["name", "score", ""],
        ["Ada", 1, null],
      ],
    });
    assert.equal(text.trim(), "name,score\nAda,1");
  });
});

// Where metadata ends and the table begins is the one thing the writer cannot
// know. The task pane asks for it and offers detection as a choice; the core
// takes a row number or the literal "auto", and reports which row it used so a
// caller can show the user what detection chose.
describe("incFromGrid: the metadata/table split", () => {
  const WITH_SEPARATOR = [
    ["title", "T"],
    [null, null],
    ["name", "score"],
    ["Ada", 1],
  ];

  test("an explicit row splits there, whatever the layout suggests", () => {
    // No blank separator; the row given is used regardless.
    const values = [
      ["title", "Data"],
      ["name", "score"],
      ["Ada", 21],
    ];
    const parsed = parseInc(incFromGrid({ values, tableStartRow: 1 }).text);
    assert.equal(parsed.metadata.title, "Data");
    assert.deepEqual(parsed.columns, ["name", "score"]);
    assert.equal(parsed.rows.length, 1);
  });

  test("row 0 means the whole sheet is the table, with no metadata", () => {
    const { text } = incFromGrid({ values: WITH_SEPARATOR, tableStartRow: 0 });
    assert.ok(!text.startsWith("---"), "no metadata block expected");
  });

  test('"auto" detects the split', () => {
    const { text, tableStartRow } = incFromGrid({ values: WITH_SEPARATOR, tableStartRow: "auto" });
    assert.equal(tableStartRow, 2);
    assert.equal(parseInc(text).metadata.title, "T");
  });

  test("the row used is reported, so detection can be shown to the user", () => {
    assert.equal(incFromGrid({ values: WITH_SEPARATOR, tableStartRow: 3 }).tableStartRow, 3);
    // Absolute, like every other reported position.
    assert.equal(
      incFromGrid({ values: WITH_SEPARATOR, rowIndex: 10, tableStartRow: 12 }).tableStartRow,
      12
    );
  });

  test("a row outside the used range is rejected", () => {
    assert.throws(
      () => incFromGrid({ values: WITH_SEPARATOR, tableStartRow: 99 }),
      /outside the used range/
    );
  });

  test('anything that is neither a row number nor "auto" is rejected', () => {
    assert.throws(
      () => incFromGrid({ values: WITH_SEPARATOR, tableStartRow: "nonsense" }),
      /must be a row number or "auto"/
    );
    assert.throws(
      () => incFromGrid({ values: WITH_SEPARATOR, tableStartRow: 1.5 }),
      /must be a row/
    );
  });
});

test("incToGrid: metadata becomes key | value rows, then the table", () => {
  const inc = `---
title = Basic data
version = 1
[spreadsheet_cells]
B3 = "lorem ipsum"
---
name,score
Ada,21
Babbage,12
`;
  const { values, tableStartRow } = incToGrid(inc);
  const flat = values.map((row) => row.join("|"));

  assert.ok(flat.includes("title|Basic data"));
  assert.ok(flat.includes("version|1"));
  assert.deepEqual(values[tableStartRow], ["name", "score"]);
  assert.deepEqual(values[tableStartRow + 1], ["Ada", "21"]);
});

// The reader gives no section special treatment, so it never has to decide
// whether a key is one of ours. [spreadsheet_cells] reads like any other section, whoever
// wrote it — no value is placed at an inferred position.
test("incToGrid: [spreadsheet_cells] is read as ordinary metadata, not placed in cells", () => {
  const inc = `---
[spreadsheet_cells]
B3 = hello
---
name
Ada
`;
  const { values } = incToGrid(inc);
  const flat = values.map((row) => row.join("|"));

  assert.ok(
    flat.some((r) => r.startsWith("[spreadsheet_cells]")),
    "expected an [spreadsheet_cells] header row"
  );
  assert.ok(flat.includes("B3|hello"), "expected B3 as a key | value row");
  // Nothing is written into cell B3 itself (row index 2, column index 1).
  assert.notEqual(values[2]?.[1], "hello");
});

test("incToGrid: a foreign [spreadsheet_cells] section imports like any other", () => {
  const inc = `---
title = From another tool
[spreadsheet_cells]
version = 2007
sheet = Sheet1
---
name,score
Ada,21
`;
  const { values, tableStartRow } = incToGrid(inc);
  const flat = values.map((row) => row.join("|"));

  assert.deepEqual(values[tableStartRow], ["name", "score"]);
  assert.ok(flat.includes("version|2007"));
  assert.ok(flat.includes("sheet|Sheet1"));
});

// The stray-cell section used to be called [excel]. Files written before the
// rename must keep working, and they do for free: the reader treats no section
// specially, so an [excel] section is now simply somebody else's section. It
// survives a round trip alongside the current one rather than colliding with it.
test("round-trip: a pre-rename [excel] section survives as ordinary metadata", () => {
  const inc1 = `---
title = Notes
[excel]
B3 = hello
---
name
Ada
`;
  const inc2 = incFromGrid({ values: incToGrid(inc1).values }).text;
  const parsed = parseInc(inc2);
  assert.deepEqual(parsed.metadata.excel, { B3: "hello" });
  assert.equal(parsed.metadata.title, "Notes");
  assert.equal(incFromGrid({ values: incToGrid(inc2).values }).text, inc2);
});

test("round-trip: an imported [spreadsheet_cells] section merges back on export", () => {
  const inc1 = `---
title = Notes
[spreadsheet_cells]
B3 = hello
---
name
Ada
`;
  const inc2 = incFromGrid({ values: incToGrid(inc1).values }).text;
  const parsed = parseInc(inc2);
  // The section survives intact rather than being promoted to top level.
  assert.deepEqual(parsed.metadata.spreadsheet_cells, { B3: "hello" });
  assert.equal(parsed.metadata.title, "Notes");
  assert.equal(incFromGrid({ values: incToGrid(inc2).values }).text, inc2);
});

test("incFromGrid: a stray cell colliding with a typed [spreadsheet_cells] key errors", () => {
  const values = [
    ["[spreadsheet_cells]", null],
    ["B3", "typed"],
    [null, "stray"], // this cell is B3 of the range
    [null, null],
    ["name", null],
    ["Ada", null],
  ];
  assert.throws(() => incFromGrid({ values }), /B3.*stray cell.*typed property/s);
});

test("round-trip grid -> inc -> grid -> inc is stable", () => {
  const values = [
    ["title", "My data"],
    ["version", 1],
    [null, "lorem ipsum"], // stray B3
    ["[notes]", null],
    ["author", "Ada"],
    [null, null],
    ["name", "score"],
    ["Ada", 21],
    ["Babbage", 12],
  ];
  const inc1 = incFromGrid({ values }).text;
  const inc2 = incFromGrid({ values: incToGrid(inc1).values }).text;
  assert.equal(inc1, inc2);
});

test("round-trip: plain CSV stays plain CSV", () => {
  const values = [
    ["name", "score"],
    ["Ada", 21],
  ];
  const inc1 = incFromGrid({ values }).text;
  const inc2 = incFromGrid({ values: incToGrid(inc1).values }).text;
  assert.equal(inc1, inc2);
  assert.ok(!inc1.startsWith("---"));
});

// Import delegates CSV parsing to inccsv's parseInc, which applies the
// [structure] section. These lock in that our import honors those options.
test("incToGrid honors [structure] delim when importing", () => {
  const inc = `---
title = Tab data
[structure]
delim = tab
---
name\tscore
Ada\t21
Babbage\t12
`;
  const { values, tableStartRow } = incToGrid(inc);
  assert.deepEqual(values[tableStartRow], ["name", "score"]);
  assert.deepEqual(values[tableStartRow + 1], ["Ada", "21"]);
  assert.deepEqual(values[tableStartRow + 2], ["Babbage", "12"]);
});

test("incToGrid honors [structure] header when importing", () => {
  const inc = `---
title = With preheader
[structure]
header = 2
---
GARBAGE LINE TO SKIP
name,score
Ada,21
`;
  const { values, tableStartRow } = incToGrid(inc);
  assert.deepEqual(values[tableStartRow], ["name", "score"]);
  assert.deepEqual(values[tableStartRow + 1], ["Ada", "21"]);
});

test("incFromGrid: table body uses displayed text (like Save As CSV)", () => {
  // values = raw underlying (date serial, fraction, boolean); text = what Excel shows.
  const values = [
    ["title", "My data"],
    ["version", 1],
    [null, null],
    ["date", "ratio", "flag"],
    [46203, 0.5, true],
  ];
  const text = [
    ["title", "My data"],
    ["version", "1"],
    ["", ""],
    ["date", "ratio", "flag"],
    ["2026-06-30", "50%", "TRUE"],
  ];
  const parsed = parseInc(incFromGrid({ values, text }).text);
  // Metadata typing comes from values: 1 stays an integer (not the string "1").
  assert.equal(parsed.metadata.version, 1);
  // CSV body comes from displayed text, not the raw serial/fraction/boolean.
  assert.deepEqual(parsed.rows, [{ date: "2026-06-30", ratio: "50%", flag: "TRUE" }]);
});

test("incFromGrid: text defaults to values when omitted", () => {
  const values = [
    ["n", "v"],
    ["x", 42],
  ];
  const parsed = parseInc(incFromGrid({ values }).text);
  assert.deepEqual(parsed.rows, [{ n: "x", v: "42" }]);
});

describe("text: joinList", () => {
  test("reads as a sentence at every length", () => {
    assert.equal(joinList([]), "");
    assert.equal(joinList(["a"]), "a");
    assert.equal(joinList(["a", "b"]), "a and b");
    assert.equal(joinList(["a", "b", "c"]), "a, b, and c");
  });

  test("a custom separator carries through to the final item", () => {
    assert.equal(joinList(["a", "b", "c"], "; "), "a; b; and c");
    // Two items never take the separator, whatever it is.
    assert.equal(joinList(["a", "b"], "; "), "a and b");
  });
});

describe("sheetName", () => {
  test("sanitize: strips what Excel forbids, caps the length, falls back", () => {
    assert.equal(sanitizeSheetName("Sheet 1"), "Sheet 1");
    assert.equal(sanitizeSheetName("a:b\\c/d?e*f[g]h"), "a b c d e f g h");
    assert.equal(sanitizeSheetName("  padded  "), "padded");
    assert.equal(sanitizeSheetName("x".repeat(40)).length, SHEET_NAME_MAX);
    assert.equal(sanitizeSheetName(""), "INC Import");
    assert.equal(sanitizeSheetName("[]"), "INC Import");
    assert.equal(sanitizeSheetName("", "Other"), "Other");
  });

  test("unique: an unused name is returned unchanged", () => {
    assert.equal(uniqueSheetName("Data", ["Sheet1", "Notes"]), "Data");
  });

  test("unique: a clash is suffixed, counting up past each taken name", () => {
    assert.equal(uniqueSheetName("Data", ["Data"]), "Data 2");
    assert.equal(uniqueSheetName("Data", ["Data", "Data 2", "Data 3"]), "Data 4");
  });

  test("unique: matching is case-insensitive, as Excel's is", () => {
    assert.equal(uniqueSheetName("Data", ["DATA"]), "Data 2");
  });

  /*
   * The regression. Appending the suffix and truncating afterwards yields the same
   * 31-character candidate every time, so the search never ends — importing a file
   * with a long name twice hung the task pane. The suffix must displace the tail.
   */
  test("unique: a name already at the length limit still terminates", () => {
    const base = sanitizeSheetName("sensor-readings-2026-cleaned-v3-final");
    assert.equal(base.length, SHEET_NAME_MAX);

    const name = uniqueSheetName(base, [base]);
    assert.notEqual(name.toLowerCase(), base.toLowerCase());
    assert.ok(name.length <= SHEET_NAME_MAX, `"${name}" is ${name.length} chars`);
    assert.match(name, / 2$/);
  });

  test("unique: stays within the limit however many suffixes are tried", () => {
    const base = "y".repeat(SHEET_NAME_MAX);
    const taken = [base];
    for (let n = 2; n <= 30; n++) taken.push(uniqueSheetName(base, taken));
    for (const name of taken) {
      assert.ok(name.length <= SHEET_NAME_MAX, `"${name}" is ${name.length} chars`);
    }
    // Every one of them distinct: that is what stops the loop.
    assert.equal(new Set(taken.map((n) => n.toLowerCase())).size, taken.length);
  });

  test("unique: sanitizes the desired name before comparing", () => {
    assert.equal(uniqueSheetName("a/b", ["a b"]), "a b 2");
  });
});

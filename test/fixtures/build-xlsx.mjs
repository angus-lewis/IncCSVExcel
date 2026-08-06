/*
 * Build the manual-test workbook, `manual-test.xlsx`.
 *
 *     node test/fixtures/build-xlsx.mjs
 *
 * Why a generator rather than a checked-in binary someone made in Excel: a
 * workbook saved from Excel carries whatever was in that session — a sideloaded
 * add-in's `xl/webextensions/`, the author's theme, a print area — and none of
 * it is inspectable in a diff. The previous fixture had exactly that. This file
 * is the fixture; the .xlsx is output, and is committed only so a tester does
 * not need Node to get one.
 *
 * No dependency: an .xlsx is a zip of XML, and `zip` ships with macOS, Linux and
 * Git for Windows. Written with inline strings so there is no shared-string
 * table to keep in step.
 *
 * The sheets exist to exercise the cases in TODO.md §1 that a .csv cannot reach.
 * A CSV has no cell formats, so opening one in Excel gives you whatever Excel
 * guesses; the point of a workbook is that a date really is a date, a percentage
 * really is a percentage, and a formula really is a formula.
 */

import { mkdtempSync, mkdirSync, writeFileSync, rmSync, copyFileSync } from "node:fs";
import { execFileSync } from "node:child_process";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const OUT = join(dirname(fileURLToPath(import.meta.url)), "manual-test.xlsx");

// ---------------------------------------------------------------------------
// Cell helpers
// ---------------------------------------------------------------------------

const esc = (s) =>
  String(s).replace(
    /[&<>"]/g,
    (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]
  );

/*
 * Style indices into cellXfs below. `s` on a <c> selects the format, which is
 * what makes the displayed text differ from the stored value — the whole point
 * of testing with a workbook rather than a CSV.
 */
const S = { plain: 0, date: 1, percent: 2, currency: 3, wrap: 4, thousands: 5 };

/*
 * Excel's 1900 date system counts from 1899-12-30, an off-by-one that exists to
 * reproduce Lotus 1-2-3's belief that 1900 was a leap year.
 */
const serial = (iso) => {
  const [y, m, d] = iso.split("-").map(Number);
  return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
};

const text = (v, s = S.plain) => ({ kind: "s", v, s });
const num = (v, s = S.plain) => ({ kind: "n", v, s });
const date = (iso) => ({ kind: "n", v: serial(iso), s: S.date });
const bool = (v) => ({ kind: "b", v: v ? 1 : 0, s: S.plain });
const formula = (f, cached) => ({ kind: "f", f, v: cached, s: S.plain });
const blank = null;

const col = (i) => {
  let n = i;
  let out = "";
  do {
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return out;
};

function cellXml(cell, ref) {
  if (cell === blank) return "";
  const s = cell.s ? ` s="${cell.s}"` : "";
  switch (cell.kind) {
    case "s":
      return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${esc(cell.v)}</t></is></c>`;
    case "b":
      return `<c r="${ref}"${s} t="b"><v>${cell.v}</v></c>`;
    case "f":
      return `<c r="${ref}"${s}><f>${esc(cell.f)}</f><v>${cell.v}</v></c>`;
    default:
      return `<c r="${ref}"${s}><v>${cell.v}</v></c>`;
  }
}

function sheetXml(rows) {
  const body = rows
    .map((cells, r) => {
      const inner = cells.map((c, i) => cellXml(c, `${col(i)}${r + 1}`)).join("");
      return inner ? `<row r="${r + 1}">${inner}</row>` : "";
    })
    .join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${body}</sheetData></worksheet>`;
}

// ---------------------------------------------------------------------------
// The sheets. Each is one scenario a tester can activate and export.
// ---------------------------------------------------------------------------

const SHEETS = [
  {
    name: "Kitchen sink",
    // Header row 9. Everything the writer reports, in one export:
    // a flattened line break (B3), a demoted key (A6), a stray cell (C7),
    // an empty header (C9) and a duplicated one (D9).
    rows: [
      [text("title"), text("Sensor readings")],
      [text("version"), num(1)],
      [text("note"), text("captured\n2026", S.wrap)],
      [text("[columns]")],
      [text("temp"), text("Celsius")],
      [text("a bad key"), text("prose, not a key")],
      [blank, blank, text("stray in column C")],
      [],
      [
        text("date"),
        text("temp"),
        blank,
        text("temp"),
        text("share"),
        text("ok"),
        text("cost"),
        text("doubled"),
      ],
      [
        date("2026-06-30"),
        num(21.4),
        num(7),
        num(22),
        num(0.5, S.percent),
        bool(true),
        num(1500, S.currency),
        formula("B10*2", 42.8),
      ],
      [
        date("2026-07-01"),
        num(19.8),
        num(8),
        num(23),
        num(0.125, S.percent),
        bool(false),
        num(1234, S.thousands),
        formula("B11*2", 39.6),
      ],
    ],
  },
  {
    name: "Clean",
    // Header row 4. Nothing to report, so export must raise NO dialog at all
    // (except the Mac save notice). The path a clean sheet takes.
    rows: [
      [text("title"), text("Clean export")],
      [text("version"), num(2)],
      [],
      [text("date"), text("temp")],
      [date("2026-06-30"), num(21.4)],
      [date("2026-07-01"), num(19.8)],
    ],
  },
  {
    name: "Plain CSV",
    // Header row 1: no preamble, so the file has no --- block at all.
    rows: [
      [text("date"), text("temp")],
      [date("2026-06-30"), num(21.4)],
      [date("2026-07-01"), num(19.8)],
    ],
  },
  {
    name: "Duplicate key",
    // Header row 4. Must fail: Duplicate key "title" ... at row 2.
    rows: [[text("title"), text("one")], [text("title"), text("two")], [], [text("n")], [num(1)]],
  },
  {
    name: "Empty section",
    // Header row 5. Must fail naming rows 2 and 3 as the reason the section is
    // empty — the demotion rule and the empty-section rule interacting.
    rows: [
      [text("[columns]")],
      [text("te=mp"), text("Celsius")],
      [text("bad key"), text("Fahrenheit")],
      [],
      [text("n")],
      [num(1)],
    ],
  },
];

// ---------------------------------------------------------------------------
// Workbook parts
// ---------------------------------------------------------------------------

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
${SHEETS.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("\n")}
</Types>`;

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

const WORKBOOK = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>
${SHEETS.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("\n")}
</sheets>
</workbook>`;

const WORKBOOK_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${SHEETS.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("\n")}
<Relationship Id="rId${SHEETS.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

/*
 * numFmtId 164+ is the custom range; 3 (#,##0) and 10 (0.00%) are built in.
 * The cellXfs order here is what the S map above indexes into.
 */
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2">
<numFmt numFmtId="164" formatCode="d/m/yyyy"/>
<numFmt numFmtId="165" formatCode="&quot;$&quot;#,##0.00"/>
</numFmts>
<fonts count="1"><font><sz val="12"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="6">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf>
<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

// ---------------------------------------------------------------------------

const dir = mkdtempSync(join(tmpdir(), "xlsx-"));
try {
  mkdirSync(join(dir, "_rels"));
  mkdirSync(join(dir, "xl", "_rels"), { recursive: true });
  mkdirSync(join(dir, "xl", "worksheets"), { recursive: true });

  writeFileSync(join(dir, "[Content_Types].xml"), CONTENT_TYPES);
  writeFileSync(join(dir, "_rels", ".rels"), ROOT_RELS);
  writeFileSync(join(dir, "xl", "workbook.xml"), WORKBOOK);
  writeFileSync(join(dir, "xl", "_rels", "workbook.xml.rels"), WORKBOOK_RELS);
  writeFileSync(join(dir, "xl", "styles.xml"), STYLES);
  SHEETS.forEach((s, i) =>
    writeFileSync(join(dir, "xl", "worksheets", `sheet${i + 1}.xml`), sheetXml(s.rows))
  );

  /*
   * Give every entry the same timestamp before zipping. A zip stores each
   * file's mtime, so without this the workbook is a different blob on every
   * run and regenerating it shows up as a binary diff in git — noise that
   * makes a committed binary worse than useless to review. 1980-01-01 is the
   * earliest a DOS timestamp can represent, and is the conventional choice.
   */
  execFileSync("find", [dir, "-exec", "touch", "-t", "198001010000", "{}", "+"]);

  const tmpZip = join(dir, "out.xlsx");
  execFileSync("zip", ["-r", "-X", "-q", tmpZip, "[Content_Types].xml", "_rels", "xl"], {
    cwd: dir,
  });
  copyFileSync(tmpZip, OUT);
  console.log(`wrote ${OUT}`);
  console.log(SHEETS.map((s, i) => `  sheet ${i + 1}: ${s.name}`).join("\n"));
} finally {
  rmSync(dir, { recursive: true, force: true });
}

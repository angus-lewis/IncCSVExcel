# INC for Excel

An Excel add-in that converts worksheets to and from the **INC** (INI-CSV) file
format — a CSV file with a small, human-readable INI-style metadata block on top.
See the [INC specification](https://github.com/mroughan/INCspec).

The add-in runs **inside Excel** (Windows, Mac, iPad, and Excel on the web) as a
task-pane button. All conversion happens locally in Excel's built-in webview —
your spreadsheet data never leaves your machine. INC parsing/serialization is done
by the conformant [`inccsv`](https://github.com/mroughan/IncCSV.js) library, so
files round-trip with the Julia, Python, and JavaScript implementations.

Three commands: **Export to INC**, **Preview metadata**, and **Import INC**. Every
cell is written as its displayed value, like "Save As CSV".

> **Status.** Much of this was written with the assistance of a large language
> model — see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md) for what the
> licence audit does and does not establish, and [LICENSE](LICENSE) for the note
> on authorship. The conversion core has 157 unit tests, but the add-in itself
> has only been exercised in **Excel for Mac**; Windows, Excel on the web and
> iPad are implemented and unverified.

## Documentation

| | |
|---|---|
| [BEHAVIOUR.md](BEHAVIOUR.md) | What the add-in does with your sheet: how a worksheet maps to INC, where the table starts, column renaming, the Mac filename defect, what round-trips. **Read this to understand the conversion.** |
| [INSTALL.md](INSTALL.md) | Installing it: download one file, give it to Excel. Written for someone who has never sideloaded an add-in, with separate steps for Excel in a browser, on a Mac, and on Windows. |
| [DEPLOY.md](DEPLOY.md) | Hosting and distributing: the site layout, releasing, the production-host settings, and the three distribution routes. |
| [CLAUDE.md](CLAUDE.md) | The rules and invariants that are not visible in the code. Read before changing conversion logic. |

`BEHAVIOUR.md` and `INSTALL.md` are also published as pages on the site, for
people who should not have to visit a source repository to install a spreadsheet
tool. `DEPLOY.md` and `CLAUDE.md` stay here — their readers are already at a git
prompt.

## Develop

Prerequisites: **Node.js 22 or later** (and Excel, to sideload). CI runs 24.
Node 20 works only from **20.19** onward — `npm run validate` needs `require()`
of an ES module, which earlier 20.x releases cannot do.

```bash
npm install      # install dependencies
npm test         # run the core conversion unit tests (node:test)
npm run lint     # eslint (office-addin-lint)
npm run validate # validate inc-for-excel.manifest.xml
npm run build    # production bundle into dist/
npm start        # build, start the HTTPS dev server, and sideload into Excel
```

`npm start` launches Excel, trusts a local dev certificate, serves the add-in at
`https://localhost:3000`, and sideloads `inc-for-excel.manifest.xml`. Use
`npm stop` to end the debug session.

### Cross-implementation round-trip check

```bash
./test/interop/run.sh
```

Round-trips the fixtures in `test/interop/fixtures/` through a read→write cycle in
each available implementation — JavaScript (`inccsv`), Python (`inccsv`), and Julia
(`IncCSV.jl`) — and verifies the parsed result is preserved. Python/Julia are
skipped if their interpreter is not installed; the local environments are built
once under `test/interop/` (gitignored). This proves that files our add-in
produces — including the `[spreadsheet_cells]` section — interoperate with the reference
implementations.

## Project layout

```
inc-for-excel.manifest.xml  Office add-in manifest (task pane + ribbon button)
webpack.config.js         Bundling + HTTPS dev server
src/
  core/                   Pure, Office-free conversion logic (unit-tested)
    address.mjs           A1 <-> row/col index helpers
    tableDetect.mjs       Find where the table starts in a grid
    sheetName.mjs         Worksheet names Excel accepts, made unique
    text.mjs              Sentence-shaped lists, shared by messages and the pane
    incFromGrid.mjs       Grid -> INC text   (Export)
    incToGrid.mjs         INC text -> grid   (Import)
  taskpane/
    excelAdapter.mjs      The only module that calls the Excel API
    taskpane.html/.js/.css  Task-pane UI
    dialog.html/.js       Warning/error dialog the user has to acknowledge
test/core.test.mjs        Core round-trip + unit tests
```

The `core/` modules are deliberately free of any Office dependency: they operate
on plain 2-D arrays, which is why they are unit-testable with `node --test` and
could also back a standalone web app later.

The build puts the add-in under `app/` and leaves the site root for the pages
people visit — see [DEPLOY.md](DEPLOY.md#what-is-served-where). `/app/taskpane.html`
is frozen into every installed manifest, so that path cannot move without every
user reinstalling.

## License

MIT — see [LICENSE](LICENSE).

The published bundle includes MIT-licensed code from `inccsv` and Papa Parse,
the INC logo from INCspec, and parts of the project scaffolding derive from
Microsoft's Office Add-in template. Their notices are reproduced in
[THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md), which is deployed alongside the
add-in.

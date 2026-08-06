# TODO

The only thing left that is a decision rather than a task. Everything else that
was here has either been done or now lives where it belongs — the release steps
in [DEPLOY.md](DEPLOY.md), the in-Excel test scenarios in
[test/fixtures/README.md](test/fixtures/README.md), the distribution routes in
`DEPLOY.md §2`, and the licence position in
[THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

## Schema validation

`inccsv` 0.2.0 already ships this and we do not use it. It exports
`readSchemaFromText`, `schemaFromMetadata` and `validateSchema`, and there is a
worked demo at `node_modules/inccsv/docs/schema.html`. So the work is a feature,
not an implementation — the validator exists, the questions are where a schema
comes from and what a failure should do.

**What it validates:** the *presence* of metadata keys, and nothing else. A
schema is itself an INC file whose metadata declares `[must]`, `[maybe]` and
`[must_not]` sections listing paths — `title`, or `columns.temperature`, at most
two deep — plus `[schema] allow_extra` and an optional `[description]`. Aliases
are accepted for every section name (`required`/`shall`, `optional`/`may`,
`shall_not`, `options`, `describe`). `validateSchema(file, schema)` returns
`{ valid, missing, forbidden, extra }`.

It does **not** check column types, value formats, or anything in the CSV body.
Worth being blunt about that in any UI text: "validate" invites the reader to
expect their data was checked, and it was not.

- [ ] **Confirm the mini-schema is in INCspec, not just in `inccsv`.** The README
      calls it a "mini-schema" and lists it beside spec conformance without
      claiming it *is* the spec. If it is an implementation extension, a schema
      file we write may mean nothing to the Julia and Python readers, and that
      changes how prominently it should be offered. Check before building UI on
      it — the same question as whether `[spreadsheet_cells]` should be registered
      with INCspec.
- [ ] **Decide where a schema comes from.** A second file picker beside Import is
      the obvious answer and the ugliest; a path or URL in the sheet's own
      metadata is tidier but means fetching, which breaks "nothing leaves your
      machine" unless it is a local file. No good answer yet.
- [ ] **Decide what a failure does**, against the three tiers in `CLAUDE.md`. It
      fits none of them cleanly: nothing is ambiguous, so it is not an error in
      the writer's sense, and nothing was silently adjusted, so it is not a
      disclosure either. It is the user's data failing a contract *they* chose.
      Probably `confirmWrite` — report it, name the missing keys, let them export
      anyway — but that is a decision, not an obvious default.
- [ ] **Put the validation in `src/core/`.** `validateSchema` is pure, so it is
      testable under `node --test` like everything else there; only the file
      picking belongs in the adapter. Reporting maps onto the existing `notes`
      list in `prepareExport` without new machinery.

### The collision to resolve first

**`allow_extra = false` rejects every export that produced a stray cell.**
Verified against 0.2.0:

```
schema:  [schema] allow_extra = false   [must] title
file:    title = Sensors   [spreadsheet_cells] B3 = captured 2026
result:  { valid: false, missing: [], forbidden: [], extra: ["spreadsheet_cells.B3"] }
```

Every generated `[spreadsheet_cells]` entry is a metadata path like
`spreadsheet_cells.B3`, so a closed schema counts each one as an unexpected key.

**A schema author cannot work around this.** Tested against 0.2.0: naming the
section as a whole does not help, and only listing every address does —

| Schema, with `allow_extra = false` | Result |
|---|---|
| `[maybe] spreadsheet_cells` | still invalid; both addresses reported as extra |
| `[maybe] spreadsheet_cells.B3` *and* `.C1` | valid |

— and the addresses depend on where the user happened to leave a note, so they
cannot be known when the schema is written. A closed schema is therefore
incompatible with stray cells, full stop, unless something changes. Options, none
free:

- teach our validation call to ignore the `spreadsheet_cells` section — correct
  for us, wrong for any other tool validating the same file, and it means our
  "valid" and theirs disagree;
- ask upstream for a wildcard or whole-section path (`spreadsheet_cells.*`), which
  is the fix that helps everyone and is not ours to make;
- accept it, and document that closed schemas and stray cells are incompatible —
  cheap, and defensible given `allow_extra` defaults to true, so only a schema
  that deliberately closed itself is affected.

This is the same underlying problem as registering `[spreadsheet_cells]` with
INCspec's `conventions/recommended-conventions.md` — that informational list is
the ecosystem's only mechanism for claiming a section name, and until
`[spreadsheet_cells]` is on it any tool can collide with us. Worth doing first.


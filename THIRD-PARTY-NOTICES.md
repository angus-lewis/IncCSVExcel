# Third-party notices

INC for Excel is distributed as a bundled web application. The published files
in `dist/` include code and artwork from the projects listed below, and parts of
the project scaffolding are derived from Microsoft's Office Add-in template. All
of it is under the MIT License, reproduced in full here as that licence requires.

Last audited **6 August 2026**, by four independent means: the production
dependency tree, a ScanCode Toolkit 32.5.0 scan of every tracked file and the
built bundle, a SCANOSS 1.54.2 snippet scan of the source and the bundle, and a
byte-for-byte diff of every licence text below against the copy in
`node_modules/`. 

**The production tree is two packages, both MIT:** `inccsv` 0.2.0 and, through
it, `papaparse` 5.5.4. Nothing else can reach the bundle. ScanCode found four
copyright holders across the tracked files and the bundle — Angus Lewis, Matthew
Roughan, Matthew Holt and Microsoft Corporation — and each has an entry here.

Development dependencies are not distributed and so are not listed, but two are
worth recording because they are the only non-MIT licences anywhere in the
project: `node-forge`, reached through `office-addin-dev-certs`, is
`(BSD-3-Clause OR GPL-2.0)` — the BSD term is elected; and `argparse`, reached
through the `markdown-it` used to render two pages of the website at build time,
is Python-2.0. Neither is in the production tree, and the bundle was checked
directly for `markdown-it` and each of its dependencies: no occurrences.

## What this audit does not establish

The checks above find *declared* dependencies and *known* code. They are evidence
of absence only to the extent their databases are complete, and this file makes
no claim beyond them.

In particular, **much of this codebase was written with the assistance of a large
language model**, which is trained on public source and can reproduce material it
has seen without either the model or the author recognising it. Snippet scanning
is the only mechanism here that could detect that, and it is a weak one: SCANOSS
matches against a knowledge base that is large but not exhaustive, it fingerprinted
19 source files, and it does not usefully fingerprint the minified bundle. A clean
result means nothing matched, not that nothing was copied.

So where this file says a file has no known template origin, that is the scan
result and not an assertion of originality. If a rights-holder identifies material
of theirs here, the intent is to attribute or remove it — please open an issue at
<https://github.com/angus-lewis/IncExcel/issues>.

INC for Excel itself is copyright (c) 2026 Angus Lewis and offered under the MIT
License; see [LICENSE](LICENSE), which carries the same note on authorship. That
grant is deliberate and stands: without it nobody could use this at all. It
should be read as the licensor granting every right they hold, rather than as a
warranty that no third party holds any — which is what the MIT text's disclaimer
of warranties already says, and is worth being explicit about here given the
paragraph above.

---

## INC logo

The add-in's icon is the INC project logo from INCspec
(<https://github.com/mroughan/IncSpec>), by Matthew Roughan. `assets/icon.svg` is
that file unmodified; `assets/inc-logo-16.png`, `-32`, `-64` and `-80` are
rasterised from it. Shipped in `dist/assets/`.

INCspec's licence is MIT with "Specification" in place of "Software", so it is
reproduced here as written rather than as the standard MIT text.

```
MIT License

Copyright (c) 2026 Matthew Roughan

Permission is hereby granted, free of charge, to any person obtaining a copy
of this specification and associated documentation files (the "Specification"),
to deal in the Specification without restriction, including without limitation
the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or
sell copies of the Specification, and to permit persons to whom the
Specification is furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Specification.

THE SPECIFICATION IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SPECIFICATION OR THE USE OR OTHER DEALINGS IN
THE SPECIFICATION.
```

---

## inccsv

The INC reference implementation for JavaScript, by Matthew Roughan
(<https://github.com/mroughan/IncCSV.js>). Bundled into the task pane's script,
`dist/app/taskpane.<hash>.js` — the name is content-hashed, so it changes with
every release.

```
MIT License

Copyright (c) 2026

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

---

## Papa Parse

The CSV parser, reached through `inccsv`, which has used it since 0.2.0
(<https://github.com/mholt/PapaParse>). Bundled into the same
`dist/app/taskpane.<hash>.js`; webpack also extracts its banner alongside, to
`dist/app/taskpane.<hash>.js.LICENSE.txt`.

```
The MIT License (MIT)

Copyright (c) 2015 Matthew Holt

Permission is hereby granted, free of charge, to any person obtaining a copy of
this software and associated documentation files (the "Software"), to deal in
the Software without restriction, including without limitation the rights to
use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of
the Software, and to permit persons to whom the Software is furnished to do so,
subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS
FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR
COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER
IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN
CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.
```

---

## Microsoft Office Add-in project template

This project was scaffolded from Microsoft's Office Add-in generator
(<https://github.com/OfficeDev/generator-office>), which produces the project
from the template repository
[`OfficeDev/Office-Addin-TaskPane`](https://github.com/OfficeDev/Office-Addin-TaskPane).
Template-derived: `webpack.config.js`, the `.vscode/` configuration, the
manifest's structure, and the HTML scaffolding of `src/taskpane/taskpane.html`.
`src/taskpane/dialog.html` opens with the same two-line Office.js and Fabric
preamble but does not otherwise correspond to a template file. The add-in also
loads `office.js` and the Office UI Fabric stylesheet from Microsoft's CDNs at
runtime.

Files with no known template origin, as far as the scans below reach:
everything in `src/core/`, `src/taskpane/*.mjs`, `src/taskpane/taskpane.js`,
`src/taskpane/dialog.js`, `scripts/`, `site/` and `test/`. See "What this audit
does not establish".

```
MIT License

Copyright (c) Microsoft Corporation. All rights reserved.

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

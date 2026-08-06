/*
 * The Markdown-to-page renderer that publishes BEHAVIOUR.md and INSTALL.md.
 *
 * The test that earns its place is the last one: it renders the REAL documents
 * and checks that every anchor written in them resolves. Anchors are hand-written
 * against GitHub's slug rule, so a mismatch between that rule and ours breaks the
 * site while leaving GitHub working — a failure invisible from the repository,
 * and one this file was written after making.
 */

import { readFileSync } from "node:fs";
import { describe, test } from "node:test";
import assert from "node:assert/strict";

import { renderDoc, rewriteHref, slug } from "../scripts/render-doc.js";

const PUBLISHED = [
  { file: "BEHAVIOUR.md", page: "behaviour.html" },
  { file: "INSTALL.md", page: "install.html" },
];

describe("render-doc: slug follows GitHub's heading-anchor rule", () => {
  // GitHub: lowercase, drop anything that is not a letter/number/space/hyphen/
  // underscore, then turn each remaining space into a hyphen — without
  // collapsing runs. The two-hyphen cases are the whole point.
  const cases = [
    ["Column headers", "column-headers"],
    ["Step 3 — Check it worked", "step-3--check-it-worked"],
    [
      "On Mac: give the file a name that does not exist yet",
      "on-mac-give-the-file-a-name-that-does-not-exist-yet",
    ],
    ["If the button isn't there", "if-the-button-isnt-there"],
    ["Warnings, and the preview", "warnings-and-the-preview"],
    ["What round-trips, and what does not", "what-round-trips-and-what-does-not"],
    ["How a worksheet maps to INC", "how-a-worksheet-maps-to-inc"],
  ];
  for (const [heading, expected] of cases) {
    test(`"${heading}"`, () => assert.equal(slug(heading), expected));
  }

  test("removing punctuation leaves the gap, as GitHub does", () => {
    // The regression: collapsing whitespace here gave one hyphen, and every
    // hand-written link to such a heading broke on the site only.
    assert.equal(slug("a — b"), "a--b");
    assert.notEqual(slug("a — b"), "a-b");
  });
});

describe("render-doc: links are repointed for the site", () => {
  test("a published document becomes its page", () => {
    assert.equal(rewriteHref("BEHAVIOUR.md"), "behaviour.html");
    assert.equal(rewriteHref("INSTALL.md"), "install.html");
  });

  test("an anchor survives the rewrite", () => {
    assert.equal(rewriteHref("BEHAVIOUR.md#column-headers"), "behaviour.html#column-headers");
  });

  test("an unpublished document goes to GitHub, not to a 404", () => {
    for (const file of ["README.md", "DEPLOY.md", "CLAUDE.md"]) {
      assert.match(rewriteHref(file), /^https:\/\/github\.com\/.*\/blob\/main\//);
    }
  });

  test("external links and bare anchors are left alone", () => {
    assert.equal(rewriteHref("https://example.com/x"), "https://example.com/x");
    assert.equal(rewriteHref("#a-section"), "#a-section");
  });
});

// GitHub Pages serves the manifest as application/xml and allows no custom
// headers, so without `download` a click renders it as a page of text. That is
// the single worst failure on the site: it is the one file a user must obtain,
// and the failure looks like success.
describe("render-doc: the manifest link downloads rather than opens", () => {
  const render = (md) => renderDoc(md, { current: "install.html", source: "INSTALL.md" });

  test("an absolute link to it gets a download attribute", () => {
    const html = render(
      "# T\n\n<https://angus-lewis.github.io/IncExcel/inc-for-excel.manifest.xml>\n"
    );
    assert.match(html, /download="inc-for-excel\.manifest\.xml"/);
  });

  test("and is NOT opened in a new tab", () => {
    // A download that also spawns a blank tab reads as a failure.
    const html = render(
      "# T\n\n<https://angus-lewis.github.io/IncExcel/inc-for-excel.manifest.xml>\n"
    );
    const anchor = html.match(/<a[^>]*inc-for-excel\.manifest\.xml"[^>]*>/)[0];
    assert.doesNotMatch(anchor, /target="_blank"/);
  });

  test("a relative link to it works too", () => {
    assert.match(render("# T\n\n[m](inc-for-excel.manifest.xml)\n"), /download=/);
  });

  test("other external links still open in a new tab", () => {
    const html = render("# T\n\n<https://example.com/page>\n");
    assert.match(html, /href="https:\/\/example\.com\/page" target="_blank" rel="noopener"/);
    assert.doesNotMatch(html, /download=/);
  });

  // The real document, so the guarantee is about the page users actually get.
  test("INSTALL.md's own link to it downloads", () => {
    const html = renderDoc(readFileSync(new URL("../INSTALL.md", import.meta.url), "utf8"), {
      current: "install.html",
      source: "INSTALL.md",
    });
    assert.match(html, /<a href="[^"]*inc-for-excel\.manifest\.xml" download="[^"]*">/);
  });
});

describe("render-doc: the rendered page", () => {
  const html = renderDoc("# Title\n\n## One\n\n## Two\n\nText.\n", {
    current: "install.html",
    source: "INSTALL.md",
  });

  test("is a complete document", () => {
    assert.match(html, /^<!doctype html>/);
    assert.match(html, /<html lang="en">/);
    assert.match(html, /<\/html>\s*$/);
  });

  test("takes its title from the h1", () => {
    assert.match(html, /<title>Title — INC for Excel<\/title>/);
  });

  test("marks the current nav entry", () => {
    assert.match(html, /href="install\.html" class="current" aria-current="page"/);
  });

  test("gives every heading an id", () => {
    assert.match(html, /<h2 id="one">/);
    assert.match(html, /<h2 id="two">/);
  });

  test("credits the document it was generated from", () => {
    assert.match(html, /blob\/main\/INSTALL\.md/);
  });

  test("omits the contents list on a short page", () => {
    assert.doesNotMatch(html, /class="toc"/);
  });

  test("adds one when there are enough sections", () => {
    const long = renderDoc(`# T\n\n${"## S\n\n".repeat(6)}`, {
      current: "behaviour.html",
      source: "BEHAVIOUR.md",
    });
    assert.match(long, /class="toc"/);
  });
});

// The one that matters.
describe("render-doc: every anchor in the real documents resolves", () => {
  const rendered = Object.fromEntries(
    PUBLISHED.map(({ file, page }) => [
      page,
      renderDoc(readFileSync(new URL(`../${file}`, import.meta.url), "utf8"), {
        current: page,
        source: file,
      }),
    ])
  );

  const idsOf = (page) => new Set([...rendered[page].matchAll(/id="([^"]+)"/g)].map((m) => m[1]));

  for (const { file, page } of PUBLISHED) {
    test(`${file} → ${page}`, () => {
      const hrefs = [...rendered[page].matchAll(/href="([^"]+)"/g)].map((m) => m[1]);
      for (const href of hrefs) {
        if (href.startsWith("http") || href.startsWith("mailto:")) continue;
        const [target, anchor] = href.split("#");
        if (!anchor) continue;
        const targetPage = target === "" ? page : target;
        // Only pages this renderer produces can be checked here.
        if (!(targetPage in rendered)) continue;
        assert.ok(
          idsOf(targetPage).has(anchor),
          `${file} links to "${href}" but ${targetPage} has no id "${anchor}"`
        );
      }
    });
  }
});

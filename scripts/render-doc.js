/*
 * Render a repository Markdown document into a site page.
 *
 * CommonJS, because webpack.config.js is, and this is called from a
 * CopyWebpackPlugin `transform` there — no staging directory, no extra build
 * step, no second copy of the prose on disk.
 *
 * The point of generating rather than hand-writing these pages is that
 * BEHAVIOUR.md and INSTALL.md stay canonical: developers read them on GitHub,
 * users read them here, and there is one text to keep true. Two things have to
 * be handled for the same file to work in both places:
 *
 *   - LINKS BETWEEN DOCUMENTS. `[x](BEHAVIOUR.md)` must become `behaviour.html`
 *     here and stay `BEHAVIOUR.md` on GitHub. Documents that are NOT published —
 *     README, DEPLOY, CLAUDE — become absolute GitHub URLs instead, so a reader
 *     of the site is never sent to a page that does not exist.
 *   - HEADING IDS. GitHub generates them; a plain Markdown renderer does not.
 *     Without them `INSTALL.md`'s deep link to BEHAVIOUR's Mac section breaks on
 *     the site only, which is exactly the kind of thing nobody notices.
 */

const MarkdownIt = require("markdown-it");

const REPO = "https://github.com/angus-lewis/IncExcel";

// The two documents that become pages. Anything else stays on GitHub.
const PUBLISHED = {
  "BEHAVIOUR.md": "behaviour.html",
  "INSTALL.md": "install.html",
};

/**
 * GitHub's heading-anchor rule: lowercase, drop anything that is not a letter,
 * number, space, hyphen or underscore, then turn each remaining space into a
 * hyphen. Matched deliberately, because anchors are hand-written in the Markdown
 * against GitHub's behaviour and have to resolve here too.
 *
 * The last step must NOT collapse runs of whitespace. Removing punctuation
 * leaves a gap behind it, and GitHub keeps that gap as a hyphen:
 *
 *     "Step 3 — Check it worked"  →  step-3--check-it-worked   (two hyphens)
 *
 * Collapsing gave one hyphen, which broke INSTALL.md's own link to that heading
 * on the site while leaving it working on GitHub — visible nowhere until someone
 * clicked it.
 */
function slug(text) {
  return text
    .toLowerCase()
    .replace(/[^\w\s-]/g, "")
    .trim()
    .replace(/\s/g, "-");
}

/** The file users install. Linked from the Markdown as a plain absolute URL. */
const MANIFEST_FILE = "inc-for-excel.manifest.xml";

/** True for any link to the published manifest, however it was written. */
function isManifestLink(href) {
  return href.endsWith(`/${MANIFEST_FILE}`) || href === MANIFEST_FILE;
}

/** Rewrite a Markdown link target for the site. Leaves external URLs alone. */
function rewriteHref(href) {
  if (/^(https?:|mailto:|#)/.test(href)) return href;
  const [file, anchor] = href.split("#");
  const suffix = anchor ? `#${anchor}` : "";
  if (PUBLISHED[file]) return PUBLISHED[file] + suffix;
  // Not published: send the reader to the repository rather than a 404.
  if (/\.md$/.test(file)) return `${REPO}/blob/main/${file}${suffix}`;
  if (file === "LICENSE") return `${REPO}/blob/main/LICENSE`;
  return href;
}

function createRenderer() {
  const md = new MarkdownIt({ html: true, linkify: true, typographer: false });

  // Heading ids, so in-page and cross-page anchors work.
  const headings = [];
  md.renderer.rules.heading_open = (tokens, i, opts, _env, self) => {
    const text = tokens[i + 1].content;
    const id = slug(text);
    tokens[i].attrSet("id", id);
    if (tokens[i].tag === "h2") headings.push({ id, text });
    return self.renderToken(tokens, i, opts);
  };

  // Link rewriting.
  const defaultLink =
    md.renderer.rules.link_open ||
    ((tokens, i, opts, _env, self) => self.renderToken(tokens, i, opts));
  md.renderer.rules.link_open = (tokens, i, opts, env, self) => {
    const href = tokens[i].attrGet("href");
    if (href) {
      const rewritten = rewriteHref(href);
      tokens[i].attrSet("href", rewritten);
      if (isManifestLink(rewritten)) {
        /*
         * The manifest is the one link on this site that must SAVE rather than
         * open. Pages serves it as application/xml and allows no custom headers,
         * so there is no Content-Disposition to set — `download` is the only
         * lever, and it works because the file is same-origin.
         *
         * Added here rather than written into the Markdown because Markdown
         * cannot express an attribute, and raw HTML in the document would be
         * stripped by GitHub's sanitiser anyway. So the Markdown stays a plain
         * link — correct on GitHub, where right-click is still the answer — and
         * the published page gets a real download.
         *
         * No target="_blank": a download that also opens a blank tab looks like
         * a failure.
         */
        tokens[i].attrSet("download", MANIFEST_FILE);
      } else if (/^https?:/.test(rewritten)) {
        // Off-site links open in a new tab; same-site navigation does not.
        tokens[i].attrSet("target", "_blank");
        tokens[i].attrSet("rel", "noopener");
      }
    }
    return defaultLink(tokens, i, opts, env, self);
  };

  return { md, headings };
}

const NAV = [
  { href: "index.html", label: "Home" },
  { href: "install.html", label: "Install" },
  { href: "behaviour.html", label: "How it works" },
];

/*
 * Shown in the footer of every generated page. The same two facts appear on
 * index.html and 404.html, which are static and carry their own copy.
 *
 * Both are things a reader is entitled to know before pointing this at a
 * spreadsheet they care about, and neither is discoverable from using it. Kept
 * in the footer rather than a banner: a permanent alarm on every page is noise
 * within a week, and these are caveats rather than warnings.
 */
const DISCLAIMERS = `<p class="disclaimer">
        <strong>Built with AI assistance, and tested on Mac only.</strong>
        Much of this add-in was written with a large language model; see the
        <a href="${REPO}/blob/main/THIRD-PARTY-NOTICES.md" target="_blank" rel="noopener">third-party
        notices</a> for what the licence audit does and does not establish. It has been used and
        checked against Excel for Mac; Excel on Windows, on the web and on iPad are implemented
        but not verified by the author. Keep a copy of anything you care about, and please
        <a href="${REPO}/issues" target="_blank" rel="noopener">report what breaks</a>.
      </p>`;

function escapeHtml(s) {
  return s.replace(
    /[&<>"]/g,
    (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]
  );
}

/**
 * @param {string} markdown  the document's source
 * @param {object} opts
 * @param {string} opts.current  the nav entry to mark as current, e.g. "install.html"
 * @param {string} opts.source   the file it came from, for the "edit on GitHub" footer
 * @returns {string} a complete HTML page
 */
function renderDoc(markdown, { current, source }) {
  const { md, headings } = createRenderer();
  const body = md.render(markdown);

  // The <h1> is the page title; it is rendered in the body already.
  const titleMatch = markdown.match(/^#\s+(.+)$/m);
  const title = titleMatch ? titleMatch[1] : "INC for Excel";

  const nav = NAV.map(
    ({ href, label }) =>
      `<a href="${href}"${href === current ? ' class="current" aria-current="page"' : ""}>${label}</a>`
  ).join("\n        ");

  // A contents list, but only when there is enough to be worth one. BEHAVIOUR.md
  // has nine sections and is long; a three-item list on a short page is noise.
  const contents =
    headings.length >= 5
      ? `<nav class="toc" aria-label="On this page">
        <h2>On this page</h2>
        <ul>${headings.map(({ id, text }) => `\n          <li><a href="#${id}">${escapeHtml(text)}</a></li>`).join("")}
        </ul>
      </nav>`
      : "";

  return `<!doctype html>
<html lang="en">
  <head>
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>${escapeHtml(title)} — INC for Excel</title>
    <link rel="icon" href="assets/inc-logo-32.png" />
    <link rel="stylesheet" href="style.css" />
  </head>
  <body>
    <header class="site-header">
      <a class="brand" href="index.html">
        <img src="assets/inc-logo-32.png" alt="" width="24" height="24" />
        INC for Excel
      </a>
      <nav aria-label="Main">
        ${nav}
        <a href="${REPO}" target="_blank" rel="noopener">GitHub</a>
      </nav>
    </header>

    <main class="doc">
      ${contents}
      ${body}
    </main>

    <footer class="site-footer">
      ${DISCLAIMERS}
      <p>
        MIT licensed. Built on
        <a href="https://github.com/mroughan/IncCSV.js" target="_blank" rel="noopener">inccsv</a>,
        implementing the
        <a href="https://github.com/mroughan/INCspec" target="_blank" rel="noopener">INC specification</a>.
      </p>
      <p>
        This page is generated from
        <a href="${REPO}/blob/main/${source}" target="_blank" rel="noopener">${source}</a>.
      </p>
    </footer>
  </body>
</html>
`;
}

module.exports = { renderDoc, rewriteHref, slug };

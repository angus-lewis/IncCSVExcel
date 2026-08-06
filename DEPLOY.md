# Hosting and distributing INC for Excel

An Office add-in is a small web app that Excel loads from an HTTPS URL, described
by a **manifest** (`inc-for-excel.manifest.xml`). To put it in users' hands you
(1) host the built web assets somewhere public over HTTPS, and (2) get the
manifest installed.

This file is for whoever publishes the add-in. The instructions to give a user
installing it are in [INSTALL.md](INSTALL.md).

## 1. Host the web assets

The add-in is hosted on **GitHub Pages** at
<https://angus-lewis.github.io/IncExcel/>. No server-side code is needed — it is
just static files, and all conversion runs on the user's machine.

### What is served where

The site root is for people; `/app/` is for Excel:

```
IncExcel/
├── index.html  install.html  help.html  404.html   the website
├── inc-for-excel.manifest.xml                      the file users download
├── assets/                                         logos, shared by both
└── app/
    ├── taskpane.html   dialog.html                 what Excel loads
    ├── taskpane.<hash>.js   dialog.<hash>.js
    └── <hash>.css
```

**`/app/taskpane.html` is frozen into every installed manifest**, so that path
cannot change later without every user reinstalling. It is deliberately a
subdirectory so the site root stays free for pages, and so the two halves can be
built or deployed separately if that is ever needed.

### Releasing

`.github/workflows/deploy.yml` deploys **every push to `main`**. The contract
that makes that safe is that **`main` is always releasable** — anything not ready
to be served stays on a branch.

A tag does not permit a release, it *names* one:

```bash
npm version 1.0.1 --no-git-tag-version
git commit -am "Release 1.0.1"
git tag -a v1.0.1 -m "Release 1.0.1"
git push origin main v1.0.1
```

The workflow fails the build if a `v*.*.*` tag disagrees with `package.json`'s
`version`, so the name and the package cannot drift. The tag is deliberately
**not** tied to the manifest's `<Version>`, which is a different number with
different rules — see "What reaches users, and what does not".

Deploying from `main` rather than from a tag is a deliberate trade. Pages
replaces the **whole site** on every deploy — there is no way to publish only the
pages under `site/` — so gating on tags would mean a typo on the landing page
could not be fixed without cutting a release, and the pages would rot. The cost
is that finished-but-unreleased work must not sit on `main`. If it ever has to,
the fix is to build `/app/` from the last tag and overlay `site/` from `main`,
which the layout above is already shaped for.

`dist/` is gitignored and never committed. To deploy by hand instead, run
`npm run build` and upload `dist/` to any static HTTPS host.

Enabling Pages is a one-time repository setting: *Settings → Pages → Build and
deployment → Source: **GitHub Actions***. The repository must be public (or on a
plan that allows Pages for private repos).

### Changing the host

The production URL lives in two places, because only one of them is rewritten
automatically:

- `webpack.config.js` — `urlProd`. The production build rewrites every
  `https://localhost:3000/` in the manifest to this value as it copies the
  manifest into `dist/`. Development builds keep the localhost URLs.
- `inc-for-excel.manifest.xml` — `<SupportUrl>` and `<AppDomain>`. These do not
  contain `localhost:3000`, so the rewrite does not touch them; edit them by hand.
  `<AppDomain>` must match the host serving the task pane, or Excel opens the
  add-in's links in an external browser instead of in the task pane.

The built page references its scripts with relative URLs, so serving from a
subpath (`/IncExcel/`) works without further configuration.

## 2. Get the manifest installed

Choose the route that fits your audience.

The manifest to hand out is the **built** one — `dist/inc-for-excel.manifest.xml`,
which points at the production host. It is published alongside the site, so users
can download it from
<https://angus-lewis.github.io/IncExcel/inc-for-excel.manifest.xml>. The copy in
the repository root still points at `localhost:3000` and is for development only.

The manifest's filename is not fixed by anything — Excel, the `wef` folder, the
web upload dialog and AppSource all take any `.xml`, and the npm scripts pass the
path explicitly. It is descriptive because users see it: it arrives in their
Downloads folder, and on Mac it sits in a `wef` folder shared with every other
add-in they have sideloaded.

### A. Developer sideload (for testing)

```bash
npm start
```

This trusts a local dev certificate, serves the add-in at
`https://localhost:3000`, opens Excel, and sideloads
`inc-for-excel.manifest.xml`. `npm stop` ends the session.

The same thing can be done by hand, on any of the three platforms — that is what
[INSTALL.md](INSTALL.md) describes, and it is the route a non-technical user takes
too. The only difference is which manifest they use: the root one (localhost) for
development, the published one for real use.

Fine for developers and a handful of patient users. Workable but fiddly at scale,
especially on Windows, where sideloading needs a shared folder rather than a file
copy.

### B. Organization / admin deployment (best for an institution)

A Microsoft 365 tenant admin deploys it centrally so it appears automatically in
chosen users' Excel ribbon — users install nothing:

1. Microsoft 365 admin center → *Settings → Integrated apps → Upload custom apps*.
2. Upload `dist/inc-for-excel.manifest.xml` (the assets must already be hosted,
   step 1).
3. Assign to specific users, groups, or the whole organization.

Lowest friction for an internal/university audience — the one-time effort is the
admin's, not each user's.

### C. AppSource — the public store (best for the general public)

Submit the add-in via [Partner Center](https://aka.ms/partnercenter); after
Microsoft's validation it is listed publicly. Users then install it from within
Excel via *Home → Add-ins →* search → *Add*, and it auto-updates. This is a
review process with ongoing compliance obligations.

## What an update requires of users

The manifest points at the hosted site, so a change to the add-in's **code**
reaches users shortly after Pages redeploys — they do nothing, and there is no
version for them to check. "Shortly", not "immediately": see below.

A change to the **manifest** does not: new ribbon buttons, a renamed task pane, a
different host URL. Sideloaded users have to install the new manifest, and
Microsoft notes that a ribbon change specifically forces a reinstall on the
Windows shared-folder route. Bump `<Version>` when you change the manifest, so
what a user has installed can be identified.

That `<Version>` is **not** the release tag, and the two are deliberately
independent:

| | Tracks | Rules |
|---|---|---|
| `package.json` version, and the `v*.*.*` tag | what is *served* | ordinary semver; the workflow requires the two to agree |
| manifest `<Version>` | what is *installed* | Office rejects anything below `1.0`, and uses it to notice an installed add-in changed — so only ever increase it |

Most releases change only the served bytes, and sideloaded users pick those up by
reopening the pane without touching their manifest. Bump `<Version>` on the
releases that change the manifest itself.

### How quickly a release actually arrives

Excel loads `taskpane.html` from the host each time the pane is opened, and
`dialog.html` only when a warning, error or preview is raised. Everything else —
the bundles and the stylesheet — is **content-hashed**, so a change produces a
new filename rather than new content at an old one.

That leaves exactly one file that has to expire before anything new is seen:

| | URL | Cached |
|---|---|---|
| `taskpane.html` | fixed — the manifest points at it | briefly, then revalidated |
| `taskpane.<hash>.js`, `dialog.<hash>.js`, the CSS | changes whenever the file does | safely, for as long as anyone likes |

There is no fast path and slow path here. The HTML names the bundle, so a
JavaScript-only change rewrites `taskpane.html` as well — **every** release
arrives through it. It is about 3 KB. GitHub Pages serves it with
`Cache-Control: max-age=600` and an ETag, so expect a new release to be picked up
**within roughly ten minutes**, on the next open of the pane.

Two consequences worth knowing before someone reports that a fix "didn't work":

- **Closing and reopening the task pane is the first thing to try.** Each open is
  a fresh page load; the pane keeps no state between openings.
- Office keeps a **webview cache of its own**, separate from HTTP and more
  stubborn. Clearing it is the standard escalation — on Mac,
  `~/Library/Containers/com.microsoft.Excel/Data/Library/Caches/`; on Windows,
  `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`. The hashed filenames exist mostly
  to make this unnecessary: a cache cannot serve a stale copy of a URL it has
  never seen.

Ten minutes is a property of the host, not of the design. Pages does not allow
per-path cache headers. A host that does (Cloudflare Pages, Netlify, Azure Static
Web Apps) should serve `taskpane.html` as `no-cache` — revalidate on every load —
and the hashed assets as `immutable`, which makes a release visible on the next
open of the pane and stops the bundles transferring at all after the first time.

None of this applies during development: `npm start` serves from `localhost:3000`
with no CDN in front of it.


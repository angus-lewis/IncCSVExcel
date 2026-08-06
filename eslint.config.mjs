// Flat config. office-addin-lint prefers a project-level eslint.config.mjs over
// its bundled default, so this is what `npm run lint` uses.
//
// It exists because the bundled default lints no .mjs files: src/core, the
// Excel adapter and every test went unchecked, which is how unused code and
// formatting drift went unnoticed. The `files` globs below are the point.

import officeAddins from "eslint-plugin-office-addins";

// Listed explicitly rather than pulled from `globals.browser`: a short list makes
// a typo in a global an error instead of a silent pass. Add to it as needed.
const browserGlobals = {
  Office: "readonly",
  Excel: "readonly",
  document: "readonly",
  window: "readonly",
  console: "readonly",
  setTimeout: "readonly",
  Blob: "readonly",
  URL: "readonly",
  URLSearchParams: "readonly",
  FileReader: "readonly",
};

const nodeGlobals = {
  process: "readonly",
  console: "readonly",
  // Node exposes URL globally; the tests use it to resolve fixture paths
  // relative to import.meta.url.
  URL: "readonly",
};

export default [
  ...officeAddins.configs.recommended,
  {
    plugins: { "office-addins": officeAddins },
    languageOptions: {
      ecmaVersion: 2022,
      sourceType: "module",
    },
  },
  {
    // The add-in itself runs in Excel's webview.
    files: ["src/**/*.{js,mjs}"],
    languageOptions: { globals: browserGlobals },
  },
  {
    // Tests and the interop harness run under node.
    files: ["test/**/*.mjs"],
    languageOptions: { globals: nodeGlobals },
  },
  {
    // Build config and its helpers are CommonJS and run under node. CommonJS
    // because webpack loads its config that way, and scripts/ is required from
    // it — the application code in src/ is ESM throughout.
    files: ["webpack.config.js", "scripts/**/*.js"],
    languageOptions: {
      sourceType: "commonjs",
      globals: { ...nodeGlobals, require: "readonly", module: "writable" },
    },
  },
  {
    ignores: [
      "dist/**",
      "node_modules/**",
      "test/interop/.venv/**",
      "test/interop/.jl-env/**",
      "test/interop/out/**",
    ],
  },
];

const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");
const { renderDoc } = require("./scripts/render-doc");

const urlDev = "https://localhost:3000/";
const urlProd = "https://angus-lewis.github.io/IncExcel/";

// Replaces the source manifest's development warning in the built copy.
const PROD_MANIFEST_NOTE = `<!--
  INC for Excel — the published manifest. Give this file to Excel to install the
  add-in; see ${urlProd}install.html for how.
-->`;

async function getHttpsOptions() {
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";
  const config = {
    // Source maps for debugging only — production would publish them (and the
    // original sources) to the host, for ~1.2 MB of no user benefit.
    devtool: dev ? "source-map" : false,
    entry: {
      taskpane: ["./src/taskpane/taskpane.js", "./src/taskpane/taskpane.html"],
      // The acknowledgement dialog is a separate window, so a separate page.
      dialog: ["./src/taskpane/dialog.js", "./src/taskpane/dialog.html"],
    },
    output: {
      clean: true,
      // Content-hashed in production, so a deploy cannot be served stale.
      //
      // Excel fetches the task pane from the host every time the user opens it,
      // and nothing is installed on their machine — so a released fix reaches
      // them without touching the manifest. That only holds if their cache lets
      // it: an unhashed `taskpane.js` is the same URL on every deploy, and Office
      // layers its own stubborn webview cache over whatever the host sends.
      //
      // With a hash, a changed bundle is a changed URL, so only `taskpane.html`
      // — 3 KB, and the one file whose address the manifest fixes — has to be
      // re-fetched for the new code to load. HtmlWebpackPlugin rewrites the
      // <script> tag to whatever the name turns out to be, so nothing references
      // these by hand.
      //
      // Plain names in development: the dev server serves from memory and the
      // hash would only make the console harder to read.
      //
      // Everything the ADD-IN needs lives under app/, leaving the site root for
      // the pages a human visits. The manifest freezes the task pane's URL into
      // every install, so this layout has to be right before the first release —
      // moving it afterwards costs every user a reinstall.
      filename: dev ? "app/[name].js" : "app/[name].[contenthash].js",
    },
    resolve: {
      extensions: [".html", ".js", ".mjs"],
    },
    module: {
      rules: [
        {
          test: /\.js$/,
          exclude: /node_modules/,
          use: {
            loader: "babel-loader",
          },
        },
        {
          test: /\.html$/,
          exclude: /node_modules/,
          use: "html-loader",
        },
        {
          test: /\.(png|jpg|jpeg|gif|ico)$/,
          type: "asset/resource",
          generator: {
            filename: "assets/[name][ext][query]",
          },
        },
        // The pane's stylesheet, pulled in by html-loader from the <link> tag.
        // Named here only to keep it beside the pages that use it: without a
        // rule it lands at the site root, next to pages it has nothing to do
        // with. Hashed, so it is safe to cache for as long as anyone likes.
        {
          test: /\.css$/,
          type: "asset/resource",
          generator: {
            filename: "app/[contenthash][ext]",
          },
        },
      ],
    },
    plugins: [
      // Both pages go under app/ with their bundles. dialog.html is resolved at
      // runtime as `new URL("dialog.html", window.location.href)` — relative to
      // the pane — so it follows without any code change.
      new HtmlWebpackPlugin({
        filename: "app/taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["taskpane"],
      }),
      new HtmlWebpackPlugin({
        filename: "app/dialog.html",
        template: "./src/taskpane/dialog.html",
        chunks: ["dialog"],
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: "assets/*",
            to: "assets/[name][ext][query]",
          },
          // The website. Static pages and the one stylesheet, copied to
          // the site root — the add-in lives under app/, so there is no clash.
          { from: "site", to: "[name][ext]" },
          // ...and the two documents that are published as pages rather than
          // hand-copied into them. BEHAVIOUR.md and INSTALL.md stay canonical:
          // developers read them on GitHub, users read them here, and there is
          // one text to keep true. See scripts/render-doc.js.
          {
            from: "BEHAVIOUR.md",
            to: "behaviour.html",
            transform: (content) =>
              renderDoc(content.toString(), {
                current: "behaviour.html",
                source: "BEHAVIOUR.md",
              }),
          },
          {
            from: "INSTALL.md",
            to: "install.html",
            transform: (content) =>
              renderDoc(content.toString(), {
                current: "install.html",
                source: "INSTALL.md",
              }),
          },
          // MIT requires the notices travel with the distributed bundles.
          { from: "THIRD-PARTY-NOTICES.md", to: "[name][ext]" },
          { from: "LICENSE", to: "[name][ext]" },
          {
            from: "*.manifest.xml",
            to: "[name]" + "[ext]",
            transform(content) {
              if (dev) {
                return content;
              }
              // The source manifest opens with a comment warning that it is the
              // development copy — it is the first thing a visitor to the public
              // repository clicks, and sideloading it gives a blank pane and no
              // explanation. That warning must not survive into the built copy,
              // where it would be describing the published file as unpublished.
              // Swapped rather than stripped, so the built manifest says what it
              // is if someone opens it out of context.
              return content
                .toString()
                .replace(/(<\?xml[^>]*\?>\n)<!--[\s\S]*?-->\n/, `$1${PROD_MANIFEST_NOTE}\n`)
                .replace(new RegExp(urlDev, "g"), urlProd);
            },
          },
        ],
      }),
    ],
    devServer: {
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
      server: {
        type: "https",
        options:
          env.WEBPACK_BUILD || options.https !== undefined
            ? options.https
            : await getHttpsOptions(),
      },
      port: process.env.npm_package_config_dev_server_port || 3000,
    },
  };

  return config;
};

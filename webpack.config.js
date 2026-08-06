/* eslint-disable no-undef */

const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");
const webpack = require("webpack");

const urlDev = "https://localhost:3000/";
const urlProd = "https://ai-assistant.ffurlanetto.dev/"; // CHANGE THIS TO YOUR PRODUCTION DEPLOYMENT LOCATION

async function getHttpsOptions() {
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";
  const config = {
    devtool: "source-map",
    entry: {
      polyfill: ["core-js/stable", "regenerator-runtime/runtime"],
      react: ["react", "react-dom"],
      taskpane: {
        import: ["./src/taskpane/index.tsx", "./src/taskpane/taskpane.html"],
        dependOn: "react",
      },
      commands: "./src/commands/commands.ts",
    },
    output: {
      clean: true,
    },
    resolve: {
      extensions: [".ts", ".tsx", ".html", ".js"],
    },
    module: {
      rules: [
        {
          test: /\.ts$/,
          exclude: /node_modules/,
          use: {
            loader: "babel-loader",
          },
        },
        {
          test: /\.tsx?$/,
          exclude: /node_modules/,
          use: ["ts-loader"],
        },
        {
          test: /\.html$/,
          exclude: /node_modules/,
          use: {
            loader: "html-loader",
            options: {
              sources: {
                // Root-relative URLs point at files copied verbatim into dist/
                // by CopyWebpackPlugin (public/*.js — the CSP-mandated external
                // scripts). html-loader would otherwise try to resolve them
                // relative to the template's directory and fail the build, and
                // bundling them is exactly what must not happen: they have to
                // stay plain ES5 with no webpack runtime wrapper.
                urlFilter: (_attribute, value) => !value.startsWith("/"),
              },
            },
          },
        },
        {
          test: /\.(png|jpg|jpeg|ttf|woff|woff2|gif|ico)$/,
          type: "asset/resource",
          generator: {
            filename: "assets/[name][ext][query]",
          },
        },
      ],
    },
    plugins: [
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["polyfill", "taskpane", "react"],
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: "assets/*",
            to: "assets/[name][ext][query]",
          },
          {
            // Both manifests, not just the XML one. `manifest.json` is the
            // unified manifest this project actually distributes (CLAUDE.md B3,
            // docs/deployment.md "Which manifest to distribute"), and it used to
            // match no copy pattern at all: it never reached dist/ and never had
            // its URLs rewritten, so an admin following the deploy guide uploaded
            // a manifest pointing at https://localhost:3000 and got a blank task
            // pane. tests/manifest-packaging.test.ts fails the build if a
            // localhost URL survives into either built manifest.
            from: "manifest*.{xml,json}",
            to: "[name]" + "[ext]",
            transform(content) {
              if (dev) {
                return content;
              } else {
                return content.toString().replace(new RegExp(urlDev, "g"), urlProd);
              }
            },
          },
          {
            // Org policy template — never a real config.json (would impose the
            // example values on every deployment). Admins copy/edit this into
            // config.json on their hosting to enable the org policy (gap-5).
            from: "public/config.json.example",
            to: "config.json.example",
          },
          {
            // Unsupported-webview fallback referenced by taskpane.html. Copied
            // verbatim, never bundled — see the header comment in the file for
            // why (ES5 output + no inline script under the deployed CSP).
            from: "public/legacy-webview-check.js",
            to: "legacy-webview-check.js",
          },
          {
            // Behaviour for triage-confirm-dialog.html — external for the same
            // CSP reason, and copied because the dialog is a standalone page
            // outside the bundle graph.
            from: "public/triage-confirm-dialog.js",
            to: "triage-confirm-dialog.js",
          },
        ],
      }),
      new HtmlWebpackPlugin({
        filename: "commands.html",
        template: "./src/commands/commands.html",
        chunks: ["polyfill", "commands"],
      }),
      new HtmlWebpackPlugin({
        filename: "triage-confirm-dialog.html",
        template: "./src/taskpane/triage-confirm-dialog.html",
        inject: false,
      }),
      new webpack.ProvidePlugin({
        Promise: ["es6-promise", "Promise"],
      }),
    ],
    devServer: {
      hot: true,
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

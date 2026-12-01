const path = require("node:path");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const CustomFunctionsMetadataPlugin = require("custom-functions-metadata-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");
const devCerts = require("office-addin-dev-certs");

/**
 * @param {Record<string, unknown> | undefined} env
 * @returns {Promise<import("webpack").Configuration>}
 */
module.exports = async (env) => {
  // Only resolve localhost HTTPS certs during `webpack serve` so static builds
  // (`npm run build`) remain offline and never touch the OS certificate store.
  const isServe = Boolean(env && env.WEBPACK_SERVE);
  const httpsOptions = isServe
    ? await devCerts.getHttpsServerOptions()
    : undefined;

  return {
    devtool: "source-map",
    entry: {
      taskpane: "./src/index.tsx",
    },
    output: {
      path: path.resolve(__dirname, "dist"),
      filename: "[name].js",
      chunkFilename: "[name].[contenthash:8].js",
      publicPath: "auto",
      clean: true,
    },
    resolve: {
      extensions: [".ts", ".tsx", ".js"],
    },
    module: {
      rules: [
        {
          test: /\.tsx?$/,
          use: "ts-loader",
          exclude: /node_modules/,
        },
        {
          test: /\.css$/,
          use: ["style-loader", "css-loader"],
        },
      ],
    },
    plugins: [
      new CustomFunctionsMetadataPlugin({
        output: "functions.json",
        input: "./src/functions/functions.ts",
      }),
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane.html",
        chunks: ["taskpane"],
        scriptLoading: "defer",
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: "assets/*.png",
            to: "assets/[name][ext]",
          },
        ],
      }),
    ],
    devServer: {
      port: 3000,
      hot: false,
      liveReload: false,
      client: false,
      allowedHosts: "all",
      server: {
        type: "https",
        options: httpsOptions,
      },
      headers: {
        "Access-Control-Allow-Origin": "*",
        "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
        "Access-Control-Allow-Headers": "*",
        "Access-Control-Allow-Private-Network": "true",
      },
      setupMiddlewares: (middlewares) => {
        // Respond 204 (after set-headers attaches CORS/PNA headers) so Chromium
        // Private Network Access OPTIONS preflights for /functions.json succeed.
        middlewares.push({
          name: "cors-pna-preflight",
          middleware: (req, res, next) => {
            if (req.method === "OPTIONS") {
              res.statusCode = 204;
              res.end();
              return;
            }
            next();
          },
        });
        return middlewares;
      },
    },
  };
};

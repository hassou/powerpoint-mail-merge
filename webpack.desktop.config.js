/* eslint-disable no-undef */

// Builds the pane for the desktop add-in, which serves these files itself.
const path = require("path");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");

const OFFICE_JS = /<script src="https:\/\/appsforoffice\.microsoft\.com[^>]*><\/script>/;

module.exports = {
  mode: "production",
  entry: {
    taskpane: [
      "./src/desktop/officeShim.ts",
      "./src/taskpane/taskpane.ts",
      "./src/taskpane/taskpane.html",
    ],
  },
  output: { path: path.resolve(__dirname, "desktop/dist/web"), clean: true },
  resolve: {
    extensions: [".ts", ".html", ".js"],
    extensionAlias: { ".js": [".ts", ".js"] },
  },
  performance: { hints: false },
  module: {
    rules: [
      { test: /\.ts$/, exclude: /node_modules/, use: "babel-loader" },
      {
        test: /\.html$/,
        exclude: /node_modules/,
        use: {
          loader: "html-loader",
          options: { preprocessor: (content) => content.replace(OFFICE_JS, "") },
        },
      },
      { test: /\.(png|jpg|jpeg|gif|ico)$/, type: "asset/resource" },
    ],
  },
  plugins: [
    new HtmlWebpackPlugin({ filename: "taskpane.html", template: "./src/taskpane/taskpane.html" }),
    new CopyWebpackPlugin({
      patterns: [
        {
          from: path.resolve(__dirname, "src/email/default-email.html"),
          to: "assets/default-email-template.html",
        },
      ],
    }),
  ],
};

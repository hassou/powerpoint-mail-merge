/* eslint-disable no-undef */
// Collects the licences of the packages that end up inside the installed add-in.
const fs = require("fs");
const path = require("path");

const modules = path.resolve(__dirname, "../node_modules");
const { dependencies } = require("../package.json");
// jszip's own dependencies are bundled inside its published file.
const names = Object.keys(dependencies).filter(
  (name) => !["core-js", "regenerator-runtime"].includes(name)
);
const parts = names.map((name) => {
  const folder = path.join(modules, name);
  const { version, license } = JSON.parse(
    fs.readFileSync(path.join(folder, "package.json"), "utf8")
  );
  const file = fs.readdirSync(folder).find((item) => /^licen[cs]e/i.test(item));
  if (!file) throw new Error(`No licence file for ${name}.`);
  return `${name} ${version} (${license})\n\n${fs.readFileSync(path.join(folder, file), "utf8").trim()}`;
});
const text = `PowerPoint Mail Merge includes the following software.\nThe licence of Microsoft Edge WebView2 SDK is in LICENSE.txt.\n\n${parts.join(`\n\n${"=".repeat(72)}\n\n`)}\n`;
fs.writeFileSync(path.join(__dirname, "THIRD-PARTY-NOTICES.txt"), text.replace(/\r?\n/g, "\r\n"));

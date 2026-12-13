const fs = require("node:fs");
const path = require("node:path");
const catalogs = require("../src/i18n/de.messages.json");
const source = fs.readFileSync(path.join(__dirname, "../src/i18n/index.ts"), "utf8");

module.exports = source
  .replace(/^import .*;$/m, `const german = ${JSON.stringify(catalogs)};`)
  .replace(/^export /gm, "") + "\n";

const fs = require("node:fs");
const path = require("node:path");
const source = fs.readFileSync(path.join(__dirname, "../src/i18n/index.ts"), "utf8");

// Inline each language/template import for the small VM-based client tests.
module.exports = source
  .replace(/^import (\w+) from "(\.\/[^"\n]+\.json)";$/gm, (_line, name, file) =>
    `const ${name} = ${JSON.stringify(require(path.resolve(__dirname, "../src/i18n", file)))};`)
  .replace(/^export /gm, "") + "\n";

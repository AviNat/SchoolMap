// Builds specs-data.js for index.html (the specialization search) from the two Excel files - the terminal version
// of build-data-page.html. The work is done in specs-build-core.js, shared with that page.
// Run:  node build-specs-data.mjs <specializations.xlsx> <locations.xlsx>
// No npm packages.

import { readFileSync, writeFileSync } from "node:fs";
import { inflateRawSync } from "node:zlib";
import { createRequire } from "node:module";

const Build = createRequire(import.meta.url)("./specs-build-core.js");
const [specPath, locPath] = process.argv.slice(2);
if (!specPath || !locPath) {
  console.error("usage: node build-specs-data.mjs <specializations.xlsx> <locations.xlsx>");
  process.exit(1);
}
const inflate = async (b) => new Uint8Array(inflateRawSync(b));
const read = (p) => Build.readXlsx(new Uint8Array(readFileSync(p)), inflate);
try {
  const r = Build.build(await read(specPath), await read(locPath));
  writeFileSync(new URL("./specs-data.js", import.meta.url), Build.toJs(r.out), "utf8");
  console.log(r.summary + " -> specs-data.js");
  if (r.report.length) console.log("\nדוח:\n- " + r.report.join("\n- "));
} catch (e) {
  console.error(e.message);
  process.exit(1);
}

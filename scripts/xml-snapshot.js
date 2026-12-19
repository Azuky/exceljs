/* eslint-disable no-console, no-process-exit, no-await-in-loop, import/no-dynamic-require */
// Pin the timezone first: Dates are rendered in local time (e.g. in CSV), which would make snapshots machine-dependent.
process.env.TZ = 'UTC';
// Writes a set of deterministic workbooks and unpacks their XLSX parts to disk, so output can be
// diffed across toolchains.
// Usage: node scripts/xml-snapshot.js --entry <path-to-exceljs-entry> --out <dir>
const fs = require('fs');
const path = require('path');

function arg(name) {
  const i = process.argv.indexOf(name);
  return i === -1 ? undefined : process.argv[i + 1];
}
const entry = arg('--entry');
const out = arg('--out');
if (!entry || !out) {
  console.error('Usage: node scripts/xml-snapshot.js --entry <path> --out <dir>');
  process.exit(2);
}
const ExcelJS = require(path.resolve(entry));

const { writeScenario } = require('../spec/reference/lib/write');
const { unpackXlsx, normalizeParts } = require('../spec/reference/lib/parts');
const { FIXED_DATE } = require('../spec/reference/lib/fixed');
const { scenarios, csvCases } = require('../spec/reference/scenarios');

async function unpack(buffer, dir) {
  // Same sanctioned normalizations as the reference nets (random cf ext x14Id), so two runs of one lib match.
  const parts = normalizeParts(await unpackXlsx(buffer));
  for (const name of [...parts.keys()].sort()) {
    const target = path.join(dir, name);
    fs.mkdirSync(path.dirname(target), { recursive: true });
    fs.writeFileSync(target, parts.get(name));
  }
}

async function main() {
  if (fs.existsSync(out) && fs.readdirSync(out).length > 0) {
    console.error(`--out directory is not empty: ${out}. Remove it or pass a fresh directory.`);
    process.exit(2);
  }
  fs.mkdirSync(out, { recursive: true });
  for (const scenario of scenarios) {
    const buffer = await writeScenario(ExcelJS, scenario, scenario.writers[0]);
    await unpack(buffer, path.join(out, scenario.name));
  }

  for (const csvCase of csvCases) {
    const wb = new ExcelJS.Workbook();
    wb.created = FIXED_DATE;
    wb.modified = FIXED_DATE;
    csvCase.build(wb);
    const csvDir = path.join(out, csvCase.name);
    fs.mkdirSync(csvDir, { recursive: true });
    fs.writeFileSync(path.join(csvDir, 'out.csv'), await wb.csv.writeBuffer());
  }
  console.log(`snapshot written to ${out}`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});

/* eslint-disable no-console, no-process-exit, no-await-in-loop */
// Pin the timezone first: Dates are rendered in local time (e.g. in CSV), which would make output machine-dependent.
process.env.TZ = 'UTC';
// Writes the raw (not normalized) output of every reference scenario x writer and every CSV case, so the files can be
// opened by hand in Excel or LibreOffice.
// Usage: node scripts/reference/export-workbooks.js --out <dir>
const fs = require('fs');
const path = require('path');

const ExcelJS = require('../../build/lib/exceljs.nodejs');
const { writeScenario, writeCsvCase } = require('../../spec/reference/lib/write');
const { scenarios, csvCases } = require('../../spec/reference/scenarios');

function arg(name) {
  const i = process.argv.indexOf(name);
  return i === -1 ? undefined : process.argv[i + 1];
}

async function main() {
  const out = arg('--out');
  if (!out) {
    console.error('Usage: node scripts/reference/export-workbooks.js --out <dir>');
    process.exit(2);
  }
  if (fs.existsSync(out) && fs.readdirSync(out).length > 0) {
    console.error(`--out directory is not empty: ${out}. Remove it or pass a fresh directory.`);
    process.exit(2);
  }
  fs.mkdirSync(out, { recursive: true });

  const written = [];
  const save = (name, data) => {
    fs.writeFileSync(path.join(out, name), data);
    written.push(name);
  };

  // the lib warns that pivot tables are experimental
  const { warn } = console;
  console.warn = () => {};
  try {
    for (const scenario of scenarios) {
      for (const writerId of scenario.writers) {
        save(`${scenario.name}.${writerId}.xlsx`, await writeScenario(ExcelJS, scenario, writerId));
      }
    }
    for (const csvCase of csvCases) {
      save(`${csvCase.name}.csv`, await writeCsvCase(ExcelJS, csvCase));
    }
  } finally {
    console.warn = warn;
  }
  console.log(written.join('\n'));
  console.log(`${written.length} files written to ${out}`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});

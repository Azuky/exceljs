/* eslint-disable no-console, no-process-exit */
// Pin the timezone first: Dates are rendered in local time (e.g. in CSV), which would make references
// machine-dependent.
process.env.TZ = 'UTC';
// Regenerates the committed references under spec/reference/expected. Run on Node 24 (.nvmrc) only.
// Usage: pnpm run reference:update -- [--only scenarios|csv|fixtures|api]
const fs = require('fs');
const path = require('path');

const ExcelJS = require('../../build/lib/exceljs.nodejs');
const renames = require('../../spec/reference/renames.json');
const { EXPECTED_DIR, FIXTURE_FILES, FIXTURE_LOAD_OPTIONS, fixtureRefPath } = require('../../spec/reference/lib/paths');
const { writeScenario, writeCsvCase } = require('../../spec/reference/lib/write');
const { normalizeParts } = require('../../spec/reference/lib/normalize');
const { unpackXlsx } = require('../../spec/reference/lib/parts');
const { toStableJson } = require('../../spec/reference/lib/stable-json');
const {
  readScenarioModels,
  readMemoryModel,
  readStreamModel,
  readCsvModel,
  readCsvBufferModel,
} = require('../../spec/reference/lib/read');
const { writeRef } = require('../../spec/reference/lib/expected');
const { collectApiSurface } = require('../../spec/reference/lib/api-surface');
const { csvReadOnlyCases } = require('../../spec/reference/lib/csv-cases');
const { scenarios, csvCases } = require('../../spec/reference/scenarios');

const REQUIRED_NODE_MAJOR = 24;

const writeFile = (file, data) => {
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, data);
};

async function generateScenarios(expectedDir) {
  const root = path.join(expectedDir, 'scenarios');
  fs.rmSync(root, { recursive: true, force: true });
  for (const scenario of scenarios) {
    for (const writerId of scenario.writers) {
      const dir = path.join(root, scenario.name, writerId);
      const buffer = await writeScenario(ExcelJS, scenario, writerId);
      const parts = normalizeParts(await unpackXlsx(buffer));
      for (const [name, data] of parts) writeFile(path.join(dir, 'parts', ...name.split('/')), data);
      const models = await readScenarioModels(ExcelJS, buffer);
      writeFile(path.join(dir, 'model.memory.json'), toStableJson(models.memory));
      writeFile(path.join(dir, 'model.stream.json'), toStableJson(models.stream));
    }
  }
}

async function generateCsv(expectedDir) {
  const root = path.join(expectedDir, 'csv');
  fs.rmSync(root, { recursive: true, force: true });
  for (const csvCase of csvCases) {
    const dir = path.join(root, csvCase.name);
    const buffer = await writeCsvCase(ExcelJS, csvCase);
    writeFile(path.join(dir, 'out.csv'), buffer);
    writeFile(path.join(dir, 'model.json'), toStableJson(await readCsvBufferModel(ExcelJS, buffer)));
  }
  for (const readOnly of csvReadOnlyCases) {
    const model = await readCsvModel(ExcelJS, fs.createReadStream(readOnly.file));
    writeFile(path.join(root, readOnly.name, 'model.json'), toStableJson(model));
  }
}

async function generateFixtures(expectedDir) {
  fs.rmSync(path.join(expectedDir, 'fixtures'), { recursive: true, force: true });
  const dataDir = path.resolve(__dirname, '../../spec/integration/data');
  for (const file of FIXTURE_FILES) {
    // read from a buffer so no absolute path leaks into error messages; no normalization (ids come from the input)
    const buffer = fs.readFileSync(path.join(dataDir, ...file.split('/')));
    const refs = {
      memory: await readMemoryModel(ExcelJS, buffer, FIXTURE_LOAD_OPTIONS[file]),
      stream: await readStreamModel(ExcelJS, buffer),
    };
    for (const [reader, model] of Object.entries(refs)) {
      // fixtureRefPath is anchored to the default EXPECTED_DIR; re-anchor for a custom expectedDir
      const rel = path.relative(EXPECTED_DIR, fixtureRefPath(file, reader));
      writeRef(path.join(expectedDir, rel), toStableJson(model));
    }
  }
}

async function generateApi(expectedDir) {
  writeFile(path.join(expectedDir, 'api-surface.json'), toStableJson(await collectApiSurface(ExcelJS, renames)));
}

// A subtree is one function registered here.
const SUBTREES = { scenarios: generateScenarios, csv: generateCsv, fixtures: generateFixtures, api: generateApi };

function fail(message) {
  const error = new Error(message);
  error.exitCode = 2;
  return error;
}

async function generate({ only, expectedDir = EXPECTED_DIR, nodeVersion = process.versions.node } = {}) {
  if (Number(String(nodeVersion).split('.')[0]) !== REQUIRED_NODE_MAJOR) {
    throw fail(`references must be generated on Node ${REQUIRED_NODE_MAJOR} (.nvmrc); current: ${nodeVersion}`);
  }
  if (only !== undefined && !SUBTREES[only]) {
    throw fail(`--only ${only}: unknown (available: ${Object.keys(SUBTREES).join(', ')})`);
  }
  const selected = only === undefined ? Object.keys(SUBTREES) : [only];
  // the lib warns that pivot tables are experimental
  const { warn } = console;
  console.warn = () => {};
  try {
    for (const name of selected) await SUBTREES[name](expectedDir);
  } finally {
    console.warn = warn;
  }
  return selected;
}

if (require.main === module) {
  const i = process.argv.indexOf('--only');
  const only = i === -1 ? undefined : process.argv[i + 1];
  generate({ only }).then(
    (done) => console.log(`generated: ${done.join(', ')}`),
    (error) => {
      console.error(error.message);
      process.exit(error.exitCode || 1);
    },
  );
}

module.exports = { generate };

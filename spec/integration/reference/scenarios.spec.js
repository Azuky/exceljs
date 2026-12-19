const fs = require('fs');
const path = require('path');
const ExcelJS = require('../../../build/lib/exceljs.nodejs');
const { writeScenario } = require('../../reference/lib/write');
const { unpackXlsx, diffParts } = require('../../reference/lib/parts');
const { normalizeParts } = require('../../reference/lib/normalize');
const { toStableJson } = require('../../reference/lib/stable-json');
const { readScenarioModels } = require('../../reference/lib/read');
const { readExpectedParts, firstDifferingLine } = require('../../reference/lib/expected');
const { scenarioDir, EXPECTED_DIR } = require('../../reference/lib/paths');
const { pinTimezone, restoreTimezone } = require('../../reference/lib/fixed');
const { scenarios } = require('../../reference/scenarios');

let previousTz;
let warn;
beforeAll(() => {
  previousTz = pinTimezone();
  warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
});
afterAll(() => {
  warn.mockRestore();
  restoreTimezone(previousTz);
});

describe('reference scenarios (orphans)', () => {
  it('has no reference directory for an unregistered scenario or writer', () => {
    const root = path.join(EXPECTED_DIR, 'scenarios');
    const known = new Set(scenarios.flatMap((s) => s.writers.map((w) => `${s.name}/${w}`)));
    const found = [];
    for (const name of fs.readdirSync(root)) {
      for (const writerId of fs.readdirSync(path.join(root, name))) found.push(`${name}/${writerId}`);
    }
    const orphans = found.filter((entry) => !known.has(entry));
    expect(orphans, `orphan scenario references: ${orphans.join(', ')}`).to.deep.equal([]);
  });
});

const cases = scenarios.flatMap((scenario) => scenario.writers.map((writerId) => [scenario.name, writerId, scenario]));

describe.each(cases)('reference scenario %s (%s writer)', (name, writerId, scenario) => {
  const dir = scenarioDir(name, writerId);
  let buffer;
  beforeAll(async () => {
    buffer = await writeScenario(ExcelJS, scenario, writerId);
  });

  const expectJson = (actualModel, file) => {
    const expected = fs.readFileSync(path.join(dir, file), 'utf8');
    const diff = firstDifferingLine(toStableJson(actualModel), expected);
    expect(diff, `${file} differs at ${diff}`).to.equal('');
  };

  it('xml parts match reference', async () => {
    const actual = normalizeParts(await unpackXlsx(buffer));
    const diffs = diffParts(actual, await readExpectedParts(dir));
    expect(diffs, diffs.join('\n')).to.deep.equal([]);
  });

  it('in-memory read-back matches reference', async () => {
    expectJson((await readScenarioModels(ExcelJS, buffer)).memory, 'model.memory.json');
  });

  it('stream read-back matches reference', async () => {
    expectJson((await readScenarioModels(ExcelJS, buffer)).stream, 'model.stream.json');
  });
});

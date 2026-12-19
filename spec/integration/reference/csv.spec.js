const fs = require('fs');
const path = require('path');
const ExcelJS = require('../../../build/lib/exceljs.nodejs');
const { writeCsvCase } = require('../../reference/lib/write');
const { toStableJson } = require('../../reference/lib/stable-json');
const { readCsvModel, readCsvBufferModel } = require('../../reference/lib/read');
const { firstDifferingLine } = require('../../reference/lib/expected');
const { csvDir, EXPECTED_DIR } = require('../../reference/lib/paths');
const { pinTimezone, restoreTimezone } = require('../../reference/lib/fixed');
const { csvCases } = require('../../reference/scenarios');
const { csvReadOnlyCases } = require('../../reference/lib/csv-cases');

let previousTz;
beforeAll(() => {
  previousTz = pinTimezone();
});
afterAll(() => {
  restoreTimezone(previousTz);
});

const expectModel = (model, name) => {
  const expected = fs.readFileSync(path.join(csvDir(name), 'model.json'), 'utf8');
  const diff = firstDifferingLine(toStableJson(model), expected);
  expect(diff, `model.json differs at ${diff}`).to.equal('');
};

describe('reference csv (orphans)', () => {
  it('has no reference directory for an unknown csv case', () => {
    const known = new Set([...csvCases, ...csvReadOnlyCases].map((c) => c.name));
    const orphans = fs.readdirSync(path.join(EXPECTED_DIR, 'csv')).filter((name) => !known.has(name));
    expect(orphans, `orphan csv references: ${orphans.join(', ')}`).to.deep.equal([]);
  });
});

describe.each(csvCases.map((c) => [c.name, c]))('reference csv %s', (name, csvCase) => {
  let buffer;
  beforeAll(async () => {
    buffer = await writeCsvCase(ExcelJS, csvCase);
  });

  it('output matches reference', () => {
    const expected = fs.readFileSync(path.join(csvDir(name), 'out.csv'), 'utf8');
    const diff = firstDifferingLine(buffer.toString('utf8'), expected);
    expect(diff, `out.csv differs at ${diff}`).to.equal('');
  });

  it('csv read-back matches reference', async () => {
    expectModel(await readCsvBufferModel(ExcelJS, buffer), name);
  });
});

describe.each(csvReadOnlyCases.map((c) => [c.name, c]))('reference csv %s', (name, readOnly) => {
  it('csv read-back matches reference', async () => {
    expectModel(await readCsvModel(ExcelJS, fs.createReadStream(readOnly.file)), name);
  });
});

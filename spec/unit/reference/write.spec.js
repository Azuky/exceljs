const fs = require('fs');
const path = require('path');
const ExcelJS = require('../../../build/lib/exceljs.nodejs');
const { writeScenario } = require('../../reference/lib/write');
const { unpackXlsx, diffParts } = require('../../reference/lib/parts');
const { normalizeParts } = require('../../reference/lib/normalize');
const { pinTimezone, restoreTimezone } = require('../../reference/lib/fixed');
const { scenarios } = require('../../reference/scenarios');
const { PROTECTION } = require('../../reference/scenarios/sheet-views-protection');
const encryptor = require('../../../build/lib/utils/encryptor');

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

describe('reference writeScenario', () => {
  it('writes every registered scenario with each declared writer', async () => {
    expect(scenarios.length).to.be.above(0);
    for (const scenario of scenarios) {
      for (const writerId of scenario.writers) {
        const buffer = await writeScenario(ExcelJS, scenario, writerId);
        expect(buffer.subarray(0, 2).toString(), `${scenario.name}/${writerId}`).to.equal('PK');
      }
    }
  });

  it('rejects an undeclared writer', async () => {
    let error;
    try {
      await writeScenario(ExcelJS, { name: 'x', writers: ['memory'], build() {} }, 'stream');
    } catch (e) {
      error = e;
    }
    expect(error).to.be.an('error');
    expect(error.message).to.match(/not declared/);
  });

  it('sets created and modified to two distinct fixed dates', async () => {
    const buffer = await writeScenario(ExcelJS, { name: 'x', writers: ['memory'], build() {} }, 'memory');
    const parts = await unpackXlsx(buffer);
    const core = parts.get('docProps/core.xml').toString();
    expect(core).to.match(/<dcterms:created[^>]*>2020-01-01T00:00:00Z</);
    expect(core).to.match(/<dcterms:modified[^>]*>2020-01-02T00:00:00Z</);
  });

  it('registry names are unique and match file names', () => {
    const names = scenarios.map((s) => s.name);
    expect(new Set(names).size).to.equal(names.length);
    const files = fs
      .readdirSync(path.resolve(__dirname, '../../reference/scenarios'))
      .filter((f) => f !== 'index.js')
      .map((f) => path.basename(f, '.js'));
    expect([...names].sort()).to.deep.equal(files.sort());
  });

  it('every scenario writes identically twice', { timeout: 60000 }, async () => {
    for (const scenario of scenarios) {
      for (const writerId of scenario.writers) {
        const a = normalizeParts(await unpackXlsx(await writeScenario(ExcelJS, scenario, writerId)));
        const b = normalizeParts(await unpackXlsx(await writeScenario(ExcelJS, scenario, writerId)));
        expect(diffParts(a, b), `${scenario.name}/${writerId}`).to.deep.equal([]);
      }
    }
  });

  it('pivot source value missing from sharedItems throws', async () => {
    const scenario = {
      name: 'pivot-missing',
      writers: ['memory'],
      build(wb) {
        const source = wb.addWorksheet('Source');
        source.addRows([
          ['A', 'B', 'C'],
          ['a1', 'b1', 1],
          ['a2', 'b2', 2],
        ]);
        const pivot = wb.addWorksheet('Pivot');
        pivot.addPivotTable({ sourceSheet: source, rows: ['A'], columns: ['B'], values: ['C'], metric: 'sum' });
        // sharedItems were captured by addPivotTable; this value is not among them
        source.getCell('A3').value = 'a-new';
      },
    };
    let error;
    try {
      await writeScenario(ExcelJS, scenario, 'memory');
    } catch (e) {
      error = e;
    }
    expect(error).to.be.an('error');
    expect(error.message).to.match(/not in sharedItems/);
  });

  it('protect hash for the fixed salt is frozen', () => {
    expect(encryptor.convertPasswordToHash('pass', 'SHA512', PROTECTION.salt, 1)).to.equal(PROTECTION.hash);
  });
});

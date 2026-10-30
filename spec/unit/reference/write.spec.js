const fs = require('fs');
const path = require('path');
const ExcelJS = require('../../../lib/exceljs.nodejs');
const { writeScenario } = require('../../reference/lib/write');
const { unpackXlsx } = require('../../reference/lib/parts');
const { scenarios } = require('../../reference/scenarios');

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

  it('sets created/modified to FIXED_DATE', async () => {
    const buffer = await writeScenario(ExcelJS, { name: 'x', writers: ['memory'], build() {} }, 'memory');
    const parts = await unpackXlsx(buffer);
    expect(parts.get('docProps/core.xml').toString()).to.include('2020-01-01T00:00:00Z');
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
});

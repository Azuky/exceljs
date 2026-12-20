const fs = require('fs');
const path = require('path');
const ExcelJS = require('../../../build/lib/exceljs.nodejs');
const { collectApiSurface, compareApiSurface } = require('../../reference/lib/api-surface');
const { EXPECTED_DIR } = require('../../reference/lib/paths');
const renames = require('../../reference/renames.json');

const expected = () => JSON.parse(fs.readFileSync(path.join(EXPECTED_DIR, 'api-surface.json'), 'utf8'));

describe('reference api surface', () => {
  let actual;
  beforeAll(async () => {
    actual = await collectApiSurface(ExcelJS, renames);
  });

  it('live API surface matches reference', () => {
    const { errors } = compareApiSurface(actual, expected(), renames);
    expect(errors, errors.join('\n')).to.deep.equal([]);
  });

  // Internal (`_` prefixed or renamed through renames.json) changes never fail. They are printed with console.warn (the default reporter shows it as
  // `stderr | ...`; the agent/dot reporters hide it) and the test is skipped when there are any, so the summary line
  // also counts them.
  it('internal api surface (warnings only)', async (context) => {
    const { warnings } = compareApiSurface(actual, expected(), renames);
    if (!warnings.length) return;
    console.warn(`api surface: ${warnings.length} internal change(s) (not failing):\n${warnings.join('\n')}`);
    context.skip(`${warnings.length} internal api change(s)`);
  });

  it('covers the classes Stage 5 needs', () => {
    const names = [
      'Workbook',
      'Worksheet',
      'Row',
      'Cell',
      'Column',
      'Table',
      'WorkbookWriter',
      'WorksheetWriter',
      'WorkbookReader',
      'WorksheetReader',
      'DataValidations',
      'XLSX',
      'CSV',
    ];
    expect(Object.keys(actual.classes)).to.include.members(names);
  });
});

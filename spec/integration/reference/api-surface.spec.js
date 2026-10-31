const fs = require('fs');
const path = require('path');
const ExcelJS = require('../../../lib/exceljs.nodejs');
const { collectApiSurface, compareApiSurface } = require('../../reference/lib/api-surface');
const { EXPECTED_DIR } = require('../../reference/lib/paths');

const expected = () => JSON.parse(fs.readFileSync(path.join(EXPECTED_DIR, 'api-surface.json'), 'utf8'));

describe('reference api surface', () => {
  let actual;
  beforeAll(async () => {
    actual = await collectApiSurface(ExcelJS);
  });

  it('live API surface matches reference', () => {
    const { errors, warnings } = compareApiSurface(actual, expected());
    if (warnings.length) console.warn(`api surface: internal changes (not failing):\n${warnings.join('\n')}`);
    expect(errors, errors.join('\n')).to.deep.equal([]);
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

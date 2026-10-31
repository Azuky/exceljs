const path = require('path');

const EXPECTED_DIR = path.resolve(__dirname, '../expected');
// Real-world input files (relative to spec/integration/data, `/` separators), minus huge.xlsx. Explicit on purpose:
// a new fixture is a deliberate addition (the fixtures spec checks this list against the folder).
const FIXTURE_FILES = [
  '1519293514-KRISHNAPATNAM_LINE_UP.xlsx',
  '1904.xlsx',
  'bogus-defined-name.xlsx',
  'chart-sheet.xlsx',
  'dateIssue.xlsx',
  'duplicateRowTest.xlsx',
  'fibonacci.xlsx',
  'formulas.xlsx',
  'gold.xlsx',
  'hidden-test/google-sheets.xlsx',
  'hidden-test/libre-calc-as-excel-2007-365.xlsx',
  'hidden-test/libre-calc-as-office-open-xml-spreadsheet.xlsx',
  'images.xlsx',
  'invalid-xml.xlsx',
  'many-columns.xlsx',
  'missing-bits.xlsx',
  'numbers.numbers',
  'shared_string_with_escape.xlsx',
  'test-issue-1364.xlsx',
  'test-issue-1575.xlsx',
  'test-issue-163.xlsx',
  'test-issue-1669.xlsx',
  'test-issue-176.xlsx',
  'test-issue-1842.xlsx',
  'test-issue-257.xlsx',
  'test-issue-623.xlsx',
  'test-issue-771.xlsx',
  'test-issue-877.xlsx',
  'test-issue-880.xlsx',
  'test-issue-988.xlsx',
  'test-pr-1204.xlsx',
  'test-pr-1220.xlsx',
  'test-pr-567.xlsx',
  'test-pr-728.xlsx',
  'test-row-styles.xlsx',
];
// Per-fixture load options for the in-memory reader. test-issue-1842.xlsx declares a data validation over
// A1:XFD1048576: the in-memory reader never finishes on it without ignoreNodes (lib hang; see
// spec/integration/issues/issue-1842-*.spec.js). The stream model is frozen normally.
const FIXTURE_LOAD_OPTIONS = { 'test-issue-1842.xlsx': { ignoreNodes: ['dataValidations'] } };
const READERS = ['memory', 'stream'];

const scenarioDir = (name, writerId) => path.join(EXPECTED_DIR, 'scenarios', name, writerId);

function fixtureRefPath(file, reader) {
  if (!READERS.includes(reader)) throw new Error(`Unknown reader: ${reader}`);
  return path.join(EXPECTED_DIR, 'fixtures', `${file}.${reader}.json`);
}

const csvDir = (caseName) => path.join(EXPECTED_DIR, 'csv', caseName);

module.exports = { EXPECTED_DIR, FIXTURE_FILES, FIXTURE_LOAD_OPTIONS, scenarioDir, fixtureRefPath, csvDir };

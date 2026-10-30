const path = require('path');

const EXPECTED_DIR = path.resolve(__dirname, '../expected');
const READERS = ['memory', 'stream'];

const scenarioDir = (name, writerId) => path.join(EXPECTED_DIR, 'scenarios', name, writerId);

function fixtureRefPath(file, reader) {
  if (!READERS.includes(reader)) throw new Error(`Unknown reader: ${reader}`);
  return path.join(EXPECTED_DIR, 'fixtures', `${file}.${reader}.json`);
}

const csvDir = (caseName) => path.join(EXPECTED_DIR, 'csv', caseName);

module.exports = { EXPECTED_DIR, scenarioDir, fixtureRefPath, csvDir };

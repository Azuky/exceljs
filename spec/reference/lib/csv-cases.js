const path = require('path');

// Read-only CSV cases: an existing input file whose parsed model is frozen (no write side).
const csvReadOnlyCases = [
  { name: 'test-issue-991', file: path.resolve(__dirname, '../../integration/data/test-issue-991.csv') },
];

module.exports = { csvReadOnlyCases };

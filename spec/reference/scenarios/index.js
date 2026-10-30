const stylesAndNumfmt = require('./styles-and-numfmt');
const formulas = require('./formulas');
const mergesAndSizes = require('./merges-and-sizes');
const table = require('./table');
const image = require('./image');
const validationAndCf = require('./validation-and-cf');
const commentsNamesLinks = require('./comments-names-links');
const streamWriter = require('./stream-writer');

const scenarios = [
  stylesAndNumfmt,
  formulas,
  mergesAndSizes,
  table,
  image,
  validationAndCf,
  commentsNamesLinks,
  streamWriter,
];

const csvCases = [
  {
    name: 'csv-write',
    build(wb) {
      const ws = wb.addWorksheet('Csv');
      ws.addRows([
        ['a', 'b, with comma', 'c "quoted"'],
        [1, 2.5, new Date(Date.UTC(2020, 0, 1))],
        [true, null, { formula: 'A2+B2', result: 3.5 }],
      ]);
    },
  },
];

module.exports = { scenarios, csvCases };

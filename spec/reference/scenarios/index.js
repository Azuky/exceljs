const stylesAndNumfmt = require('./styles-and-numfmt');
const formulas = require('./formulas');
const formulasStream = require('./formulas-stream');
const mergesAndSizes = require('./merges-and-sizes');
const table = require('./table');
const image = require('./image');
const validationAndCf = require('./validation-and-cf');
const commentsNamesLinks = require('./comments-names-links');
const streamWriter = require('./stream-writer');
const notesAdvanced = require('./notes-advanced');
const pivotTable = require('./pivot-table');
const conditionalFormatting = require('./conditional-formatting');
const pageSetupPrint = require('./page-setup-print');
const sheetViewsProtection = require('./sheet-views-protection');
const workbookPropertiesNames = require('./workbook-properties-names');
const richText = require('./rich-text');
const dataTypes = require('./data-types');
const dataTypes1904 = require('./data-types-1904');
const autoFilter = require('./auto-filter');
const backgroundImage = require('./background-image');
const columnsAndRows = require('./columns-and-rows');
const workbookCalcProperties = require('./workbook-calc-properties');

const scenarios = [
  stylesAndNumfmt,
  formulas,
  formulasStream,
  mergesAndSizes,
  table,
  image,
  validationAndCf,
  commentsNamesLinks,
  streamWriter,
  notesAdvanced,
  pivotTable,
  conditionalFormatting,
  pageSetupPrint,
  sheetViewsProtection,
  workbookPropertiesNames,
  richText,
  dataTypes,
  dataTypes1904,
  autoFilter,
  backgroundImage,
  columnsAndRows,
  workbookCalcProperties,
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

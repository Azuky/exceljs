const { PassThrough } = require('stream');
const { FIXED_DATE, FIXED_MODIFIED } = require('./fixed');

async function writeMemory(ExcelJS, scenario) {
  const wb = new ExcelJS.Workbook();
  wb.created = FIXED_DATE;
  wb.modified = FIXED_MODIFIED;
  await scenario.build(wb, ExcelJS);
  return wb.xlsx.writeBuffer();
}

async function writeStream(ExcelJS, scenario, useSharedStrings) {
  const stream = new PassThrough();
  const chunks = [];
  stream.on('data', (chunk) => chunks.push(chunk));
  const done = new Promise((resolve, reject) => {
    stream.on('end', resolve);
    stream.on('error', reject);
  });
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ stream, useSharedStrings, useStyles: true });
  wb.created = FIXED_DATE;
  wb.modified = FIXED_MODIFIED;
  await scenario.build(wb, ExcelJS);
  await wb.commit();
  await done;
  return Buffer.concat(chunks);
}

const WRITERS = {
  memory: writeMemory,
  stream: (ExcelJS, scenario) => writeStream(ExcelJS, scenario, true),
  'stream-inline': (ExcelJS, scenario) => writeStream(ExcelJS, scenario, false),
};

// build() may commit rows/worksheets but never the workbook: this helper commits and collects the bytes.
async function writeScenario(ExcelJS, scenario, writerId) {
  if (!scenario.writers.includes(writerId)) {
    throw new Error(`writer "${writerId}" not declared by scenario "${scenario.name}"`);
  }
  return Buffer.from(await WRITERS[writerId](ExcelJS, scenario));
}

async function writeCsvCase(ExcelJS, csvCase) {
  const wb = new ExcelJS.Workbook();
  wb.created = FIXED_DATE;
  wb.modified = FIXED_DATE;
  csvCase.build(wb);
  return Buffer.from(await wb.csv.writeBuffer());
}

module.exports = { writeScenario, writeCsvCase };

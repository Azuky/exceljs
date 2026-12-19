/* eslint-disable no-console, no-unused-vars */
// Benchmark cases. The ExcelJS lib under test is always passed in (never required here), so the same cases can
// measure either the PR's lib or the base branch's lib. Fixture paths resolve relative to this checkout.
const fs = require('fs');
const os = require('os');
const path = require('path');
const { Readable } = require('stream');

const HUGE_XLSX = path.resolve(__dirname, '../../spec/integration/data/huge.xlsx');

const STREAM_WRITE_ROWS = 100000;
const MEMORY_ROWS = 40000;
const CSV_WRITE_ROWS = 300000;
// csv.read is ~0.2 ms/row (about 20x slower than csv.write), so it gets a smaller input to stay in the 1-5 s range.
const CSV_READ_ROWS = 15000;
const COLUMNS = 20;
const CSV_COLUMNS = 10;

const BASE_DATE = Date.UTC(2020, 0, 1);
const HEADER_STYLE = {
  font: { bold: true, color: { argb: 'FFFFFFFF' } },
  fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4472C4' } },
};

// Deterministic row: mixed number / string / date / boolean values.
const rowValues = (r, columns) => {
  const values = [];
  for (let c = 0; c < columns; c += 1) {
    switch (c % 4) {
      case 0:
        values.push(r * 1.5 + c);
        break;
      case 1:
        values.push(`text-${r}-${c}`);
        break;
      case 2:
        values.push(new Date(BASE_DATE + ((r * 7 + c) % 3650) * 86400000));
        break;
      default:
        values.push((r + c) % 2 === 0);
    }
  }
  return values;
};

const header = (columns) => Array.from({ length: columns }, (_, c) => `Column ${c + 1}`);

const styleHeader = (row) => {
  row.eachCell((cell) => {
    cell.font = HEADER_STYLE.font;
    cell.fill = HEADER_STYLE.fill;
  });
};

const buildWorkbook = (ExcelJS, rows) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Data');
  styleHeader(sheet.addRow(header(COLUMNS)));
  for (let r = 1; r <= rows; r += 1) {
    const row = sheet.addRow(rowValues(r, COLUMNS));
    if (r % 10 === 0) row.font = { bold: true };
  }
  return workbook;
};

const buildCsvWorkbook = (ExcelJS, rows) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Data');
  sheet.addRow(header(CSV_COLUMNS));
  for (let r = 1; r <= rows; r += 1) sheet.addRow(rowValues(r, CSV_COLUMNS));
  return workbook;
};

const cases = [
  {
    name: 'stream-read-events',
    run: (ExcelJS) =>
      new Promise((resolve, reject) => {
        // Data taken from http://eforexcel.com/wp/downloads-18-sample-csv-files-data-sets-for-testing-sales/
        const workbookReader = new ExcelJS.stream.xlsx.WorkbookReader(HUGE_XLSX);
        workbookReader.read();

        let worksheetCount = 0;
        let rowCount = 0;
        workbookReader.on('worksheet', (worksheet) => {
          worksheetCount += 1;
          console.log(`Reading worksheet ${worksheetCount}`);
          worksheet.on('row', () => {
            rowCount += 1;
            if (rowCount % 50000 === 0) console.log(`Reading row ${rowCount}`);
          });
        });

        workbookReader.on('end', () => {
          console.log(`Processed ${worksheetCount} worksheets and ${rowCount} rows`);
          resolve();
        });
        workbookReader.on('error', reject);
      }),
  },
  {
    name: 'stream-read-iter',
    run: async (ExcelJS) => {
      // Data taken from http://eforexcel.com/wp/downloads-18-sample-csv-files-data-sets-for-testing-sales/
      const workbookReader = new ExcelJS.stream.xlsx.WorkbookReader(HUGE_XLSX);
      let worksheetCount = 0;
      let rowCount = 0;
      for await (const worksheetReader of workbookReader) {
        worksheetCount += 1;
        console.log(`Reading worksheet ${worksheetCount}`);
        for await (const row of worksheetReader) {
          rowCount += 1;
          if (rowCount % 50000 === 0) console.log(`Reading row ${rowCount}`);
        }
      }

      console.log(`Processed ${worksheetCount} worksheets and ${rowCount} rows`);
    },
  },
  {
    name: 'stream-write',
    run: async (ExcelJS) => {
      const filename = path.join(
        os.tmpdir(),
        `exceljs-bench-${process.pid}-${Date.now()}-${Math.random().toString(36).slice(2)}.xlsx`,
      );
      try {
        const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({ filename, useStyles: true });
        const sheet = workbook.addWorksheet('Data');
        const headerRow = sheet.addRow(header(COLUMNS));
        styleHeader(headerRow);
        headerRow.commit();
        for (let r = 1; r <= STREAM_WRITE_ROWS; r += 1) {
          const row = sheet.addRow(rowValues(r, COLUMNS));
          if (r % 10 === 0) row.font = { bold: true };
          row.commit();
        }
        sheet.commit();
        await workbook.commit();
      } finally {
        fs.rmSync(filename, { force: true });
      }
    },
  },
  {
    name: 'memory-write',
    run: async (ExcelJS) => {
      await buildWorkbook(ExcelJS, MEMORY_ROWS).xlsx.writeBuffer();
    },
  },
  {
    name: 'memory-read',
    prepare: (ExcelJS) => buildWorkbook(ExcelJS, MEMORY_ROWS).xlsx.writeBuffer(),
    run: async (ExcelJS, buffer) => {
      await new ExcelJS.Workbook().xlsx.load(buffer);
    },
  },
  {
    name: 'csv-write',
    // Building the workbook is part of the untimed setup; only the CSV serialization is measured.
    prepare: async (ExcelJS) => buildCsvWorkbook(ExcelJS, CSV_WRITE_ROWS),
    run: async (ExcelJS, workbook) => {
      await workbook.csv.writeBuffer();
    },
  },
  {
    name: 'csv-read',
    prepare: (ExcelJS) => buildCsvWorkbook(ExcelJS, CSV_READ_ROWS).csv.writeBuffer(),
    run: async (ExcelJS, buffer) => {
      await new ExcelJS.Workbook().csv.read(Readable.from([buffer]));
    },
  },
];

module.exports = cases;

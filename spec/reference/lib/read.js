const { Readable } = require('stream');
const { FIXED_DATE } = require('./fixed');
const { normalizeModel } = require('./normalize');

const errorRef = (e) => ({ error: { name: e && e.name, message: e && e.message } });

async function readMemoryModel(ExcelJS, buffer, loadOptions) {
  try {
    const wb = new ExcelJS.Workbook();
    // a fresh Workbook stamps created/modified with now(); only files without dcterms:created/modified keep it
    wb.created = FIXED_DATE;
    wb.modified = FIXED_DATE;
    await wb.xlsx.load(buffer, loadOptions);
    return wb.model;
  } catch (e) {
    return errorRef(e);
  }
}

// Scenario read-backs only: masks the random cf x14Id. Never apply to CSV or fixture models (their ids are fixed by
// the input, so masking would hide a parse change).
const readScenarioModels = async (ExcelJS, buffer) => ({
  memory: normalizeModel(await readMemoryModel(ExcelJS, buffer)),
  stream: normalizeModel(await readStreamModel(ExcelJS, buffer)),
});

async function readCsvModel(ExcelJS, stream) {
  try {
    const wb = new ExcelJS.Workbook();
    // a fresh Workbook stamps created/modified with now(); csv.read never sets them
    wb.created = FIXED_DATE;
    wb.modified = FIXED_DATE;
    await wb.csv.read(stream);
    return wb.model;
  } catch (e) {
    return errorRef(e);
  }
}

const readCsvBufferModel = (ExcelJS, buffer) => readCsvModel(ExcelJS, Readable.from([buffer]));

async function readSheet(worksheet) {
  const rows = [];
  for await (const row of worksheet) {
    const cells = [];
    row.eachCell({ includeEmpty: false }, (cell) => {
      cells.push({ address: cell.address, type: cell.type, value: cell.value, style: cell.style });
    });
    rows.push({ number: row.number, height: row.height, hidden: row.hidden, outlineLevel: row.outlineLevel, cells });
  }
  // columns and dimensions are only populated while the rows are consumed: read them after the loop
  const columns = worksheet.columns
    ? worksheet.columns.map((c) => ({
        number: c.number,
        width: c.width,
        hidden: c.hidden,
        outlineLevel: c.outlineLevel,
        style: c.style,
      }))
    : null;
  const dimensions = worksheet.dimensions
    ? { range: worksheet.dimensions.range, model: worksheet.dimensions.model }
    : null;
  return { id: worksheet.id, name: worksheet.name, rows, columns, dimensions, hyperlinks: [] };
}

// XS-23: the stream reader skips mergeCells today; frozen as-is (no merge data in this model).
async function readStreamModel(ExcelJS, buffer) {
  try {
    const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([buffer]), {
      worksheets: 'emit',
      sharedStrings: 'cache',
      styles: 'cache',
      hyperlinks: 'emit',
      entries: 'emit',
    });
    const entries = [];
    reader.on('entry', (entry) => entries.push(entry.type));
    const worksheets = [];
    const hyperlinkGroups = [];
    for await (const { eventType, value } of reader.parse()) {
      if (eventType === 'worksheet') {
        worksheets.push(await readSheet(value));
      } else if (eventType === 'hyperlinks') {
        const links = [];
        value.on('hyperlink', (link) => links.push(link));
        await value.read();
        hyperlinkGroups.push({ id: value.id, links });
      }
    }
    // workbook-level info the reader exposes once workbook.xml is parsed (`properties` is the workbookPr xform)
    const workbook = {
      properties: (reader.properties && reader.properties.model) || null,
      model: reader.model || null,
    };
    const model = { entries, workbook, worksheets };
    for (const { id, links } of hyperlinkGroups) {
      const sheet = worksheets.find((w) => String(w.id) === String(id));
      if (sheet) sheet.hyperlinks = links;
      else (model.unmatchedHyperlinks = model.unmatchedHyperlinks || []).push({ id, links });
    }
    return model;
  } catch (e) {
    return errorRef(e);
  }
}

module.exports = { readScenarioModels, readMemoryModel, readStreamModel, readCsvModel, readCsvBufferModel };

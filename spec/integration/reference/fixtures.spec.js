const fs = require('fs');
const path = require('path');
const ExcelJS = require('../../../build/lib/exceljs.nodejs');
const { toStableJson } = require('../../reference/lib/stable-json');
const { readMemoryModel, readStreamModel } = require('../../reference/lib/read');
const { firstDifferingLine, readRef } = require('../../reference/lib/expected');
const { EXPECTED_DIR, FIXTURE_FILES, FIXTURE_LOAD_OPTIONS, fixtureRefPath } = require('../../reference/lib/paths');
const { pinTimezone, restoreTimezone } = require('../../reference/lib/fixed');

const DATA_DIR = path.resolve(__dirname, '../data');

let previousTz;
let warn;
beforeAll(() => {
  previousTz = pinTimezone();
  warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
});
afterAll(() => {
  warn.mockRestore();
  restoreTimezone(previousTz);
});

const listFixtures = () => {
  const out = [];
  for (const dir of ['', 'hidden-test']) {
    for (const name of fs.readdirSync(path.join(DATA_DIR, dir))) {
      if (/\.(xlsx|numbers)$/.test(name) && name !== 'huge.xlsx') out.push(dir ? `${dir}/${name}` : name);
    }
  }
  return out.sort();
};

describe('reference fixtures', () => {
  it('FIXTURE_FILES matches the data folder minus huge.xlsx', () => {
    expect(FIXTURE_FILES).to.deep.equal(listFixtures());
  });

  it('has no reference file for a fixture outside FIXTURE_FILES', () => {
    const root = path.join(EXPECTED_DIR, 'fixtures');
    const known = new Set(
      FIXTURE_FILES.flatMap((file) =>
        ['memory', 'stream'].flatMap((reader) => {
          const ref = path.relative(root, fixtureRefPath(file, reader)).split(path.sep).join('/');
          return [ref, `${ref}.gz`];
        }),
      ),
    );
    const found = [];
    const walk = (dir) => {
      for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
        const full = path.join(dir, entry.name);
        if (entry.isDirectory()) walk(full);
        else found.push(path.relative(root, full).split(path.sep).join('/'));
      }
    };
    walk(root);
    const orphans = found.filter((file) => !known.has(file));
    expect(orphans, `orphan fixture references: ${orphans.join(', ')}`).to.deep.equal([]);
  });
});

const readers = {
  memory: (xl, buffer, file) => readMemoryModel(xl, buffer, FIXTURE_LOAD_OPTIONS[file]),
  stream: (xl, buffer) => readStreamModel(xl, buffer),
};
const cases = FIXTURE_FILES.flatMap((file) => Object.keys(readers).map((reader) => [file, reader]));

describe.each(cases)('reference fixture %s (%s reader)', (file, reader) => {
  it('read model matches reference', async () => {
    const buffer = fs.readFileSync(path.join(DATA_DIR, ...file.split('/')));
    // No normalization here: ids come fixed from the input file, masking would hide a parse change.
    const model = await readers[reader](ExcelJS, buffer, file);
    const expected = readRef(fixtureRefPath(file, reader));
    const diff = firstDifferingLine(toStableJson(model), expected);
    expect(diff, `${file} (${reader}) differs at ${diff}`).to.equal('');
  });
});

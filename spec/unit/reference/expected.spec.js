const fs = require('fs');
const os = require('os');
const path = require('path');
const zlib = require('zlib');
const { writeRef, readRef } = require('../../reference/lib/expected');

describe('reference expected refs', () => {
  let dir;
  beforeAll(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'reference-expected-'));
  });
  afterAll(() => {
    fs.rmSync(dir, { recursive: true, force: true });
  });

  it('stores small refs plain and round-trips them', () => {
    const file = path.join(dir, 'small.json');
    expect(writeRef(file, '{"a":1}')).to.equal(false);
    expect(fs.existsSync(`${file}.gz`)).to.equal(false);
    expect(readRef(file)).to.equal('{"a":1}');
  });

  it('gzips refs above 1 MiB with a fixed header (OS byte 3, no mtime) and round-trips them', () => {
    const file = path.join(dir, 'big.json');
    const text = `"${'x'.repeat(1024 * 1024 + 10)}"`;
    expect(writeRef(file, text)).to.equal(true);
    expect(fs.existsSync(file)).to.equal(false);
    const bytes = fs.readFileSync(`${file}.gz`);
    expect(bytes[9]).to.equal(3);
    expect(bytes.readUInt32LE(4)).to.equal(0);
    expect(zlib.gunzipSync(bytes).toString('utf8')).to.equal(text);
    expect(readRef(file)).to.equal(text);
  });
});

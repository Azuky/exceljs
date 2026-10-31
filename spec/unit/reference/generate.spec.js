const fs = require('fs');
const os = require('os');
const path = require('path');
const { restoreTimezone } = require('../../reference/lib/fixed');

// the generator pins TZ=UTC when loaded: load it lazily and put TZ back
let generate;
beforeAll(() => {
  const previous = process.env.TZ;
  ({ generate } = require('../../../scripts/reference/generate'));
  restoreTimezone(previous);
});

describe('reference generator', () => {
  let dir;
  beforeEach(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'reference-gen-'));
  });
  afterEach(() => {
    fs.rmSync(dir, { recursive: true, force: true });
  });

  it('refuses on non-24 Node before touching any file', async () => {
    let error;
    try {
      await generate({ only: 'csv', expectedDir: dir, nodeVersion: '22.11.0' });
    } catch (e) {
      error = e;
    }
    expect(error.message).to.match(/Node 24/);
    expect(error.exitCode).to.equal(2);
    expect(fs.readdirSync(dir)).to.deep.equal([]);
  });

  it('only=csv leaves scenarios untouched', async () => {
    const marker = path.join(dir, 'scenarios', 'keep', 'marker.txt');
    fs.mkdirSync(path.dirname(marker), { recursive: true });
    fs.writeFileSync(marker, 'x');
    await generate({ only: 'csv', expectedDir: dir, nodeVersion: '24.0.0' });
    expect(fs.readFileSync(marker, 'utf8')).to.equal('x');
    expect(fs.existsSync(path.join(dir, 'csv', 'csv-write', 'out.csv'))).to.equal(true);
    expect(fs.existsSync(path.join(dir, 'csv', 'test-issue-991', 'model.json'))).to.equal(true);
  });

  it('only=fixtures writes exactly one of .json / .json.gz per fixture and reader', async () => {
    await generate({ only: 'fixtures', expectedDir: dir, nodeVersion: '24.0.0' });
    const files = fs.readdirSync(path.join(dir, 'fixtures'));
    expect(files).to.include('1904.xlsx.memory.json');
    expect(files).to.include('test-issue-877.xlsx.memory.json.gz');
    expect(files).to.not.include('test-issue-877.xlsx.memory.json');
    expect(fs.existsSync(path.join(dir, 'fixtures', 'hidden-test', 'google-sheets.xlsx.stream.json'))).to.equal(true);
  }, 10000);

  it('exits 2 for an unknown subtree', async () => {
    let error;
    try {
      await generate({ only: 'nope', expectedDir: dir, nodeVersion: '24.0.0' });
    } catch (e) {
      error = e;
    }
    expect(error.exitCode).to.equal(2);
  });

  it('only=api writes api-surface.json', async () => {
    await generate({ only: 'api', expectedDir: dir, nodeVersion: '24.0.0' });
    const surface = JSON.parse(fs.readFileSync(path.join(dir, 'api-surface.json'), 'utf8'));
    expect(Object.keys(surface)).to.deep.equal(['classes', 'exports', 'internal']);
  }, 10000);
});

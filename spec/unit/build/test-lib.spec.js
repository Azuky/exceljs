const fs = require('fs');
const os = require('os');
const path = require('path');
const { execFileSync } = require('child_process');
const { LIB_DIR } = require('../../reference/lib/api-surface');

describe('test copy of lib in build/lib', () => {
  it('verquire loads from build/lib', () => {
    verquire('utils/col-cache');
    const loaded = Object.keys(require.cache).find((f) => f.endsWith(`${path.sep}utils${path.sep}col-cache.js`));
    expect(loaded.startsWith(path.resolve(__dirname, '../../../build/lib') + path.sep)).to.equal(true);
  });

  it('LIB_DIR points into build/lib with the platform separator', () => {
    expect(LIB_DIR).to.equal(path.resolve(__dirname, '../../../build/lib') + path.sep);
  });

  it('build-lib globalSetup builds when build/lib is absent', { timeout: 60000 }, () => {
    const out = fs.mkdtempSync(path.join(os.tmpdir(), 'build-lib-'));
    try {
      execFileSync(process.execPath, [path.resolve(__dirname, '../../config/build-lib.mjs'), '--standalone'], {
        env: { ...process.env, BUILD_LIB_OUT: out },
        stdio: 'pipe',
      });
      expect(fs.existsSync(path.join(out, 'exceljs.nodejs.js'))).to.equal(true);
    } finally {
      fs.rmSync(out, { recursive: true, force: true });
    }
  });
});

describe('cjs-to-ts codemod', () => {
  let transform;
  beforeAll(async () => {
    ({ transform } = await import('../../../scripts/codemod/cjs-to-ts.mjs'));
  });

  it('converts a single-binding require to import = require', () => {
    expect(transform("const colCache = require('./col-cache');").code).to.equal(
      "import colCache = require('./col-cache');",
    );
  });

  it('strips the node: scheme from the module binding', () => {
    expect(transform("const { readFileSync } = require('node:fs');").code).to.contain(
      "import fs = require('node:fs');",
    );
  });

  it('converts node built-ins', () => {
    expect(transform("const crypto = require('crypto');").code).to.equal("import crypto = require('crypto');");
  });

  it('converts a destructured require through a camelCased module binding', () => {
    const r = transform("const { slideFormula } = require('../utils/shared-formula');");
    expect(r.code).to.equal(
      "import sharedFormula = require('../utils/shared-formula');\nconst { slideFormula } = sharedFormula;",
    );
    expect(r.manual).to.deep.equal([]);
  });

  it('converts a multi-line destructured require', () => {
    const r = transform("const {\n  a,\n  b,\n} = require('../utils/utils');");
    expect(r.code).to.equal("import utils = require('../utils/utils');\nconst {\n  a,\n  b,\n} = utils;");
  });

  it('converts module.exports = Identifier to export =', () => {
    expect(transform('module.exports = ColCache;').code).to.equal('export = ColCache;');
  });

  it('leaves other patterns unchanged and reports their 1-based lines', () => {
    const src =
      "const a = 1;\nmodule.exports = {\n  a,\n};\nexports.x = x;\nObject.assign(ExcelJS, require('./doc/enums'));";
    const r = transform(src);
    expect(r.code).to.equal(src);
    expect(r.manual).to.deep.equal([2, 5, 6]);
  });

  it('leaves a destructure whose names clash with the module binding unchanged', () => {
    const src = "const { utils } = require('./utils');";
    const r = transform(src);
    expect(r.code).to.equal(src);
    expect(r.manual).to.deep.equal([1]);
  });
});

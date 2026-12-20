const ExcelJS = require('../../../build/lib/exceljs.nodejs');
const { collectApiSurface, compareApiSurface, isInternalName } = require('../../reference/lib/api-surface');
const { toStableJson } = require('../../reference/lib/stable-json');

const base = () => ({
  exports: { Workbook: { type: 'class', name: 'Workbook' } },
  classes: {
    Cell: {
      extends: [],
      members: {
        value: { kind: 'accessor', get: true, set: true },
        toString: { kind: 'method', arity: 0 },
      },
      statics: {},
      instance: { row: { kind: 'property', type: 'object', ctor: 'Row' } },
    },
    Worksheet: {
      extends: [],
      members: { addTable: { kind: 'method', arity: 1 } },
      statics: {},
      instance: {},
    },
  },
  internal: {
    Cell: { members: { _value: { kind: 'property', type: 'object' } }, statics: {}, instance: {} },
  },
});

const clone = (value) => JSON.parse(JSON.stringify(value));

describe('compareApiSurface', () => {
  it('equal surfaces report nothing', () => {
    expect(compareApiSurface(base(), base())).to.deep.equal({ errors: [], warnings: [] });
  });

  it('added public member is an error', () => {
    const actual = base();
    actual.classes.Worksheet.members.foo = { kind: 'method', arity: 0 };
    expect(compareApiSurface(actual, base()).errors).to.deep.equal(['added: Worksheet.foo']);
  });

  it('removed public member is an error', () => {
    const actual = base();
    delete actual.classes.Worksheet.members.addTable;
    expect(compareApiSurface(actual, base()).errors).to.deep.equal(['removed: Worksheet.addTable']);
  });

  it('arity change is an error', () => {
    const actual = base();
    actual.classes.Worksheet.members.addTable.arity = 2;
    expect(compareApiSurface(actual, base()).errors).to.deep.equal([
      'changed: Worksheet.addTable (method(1) → method(2))',
    ]);
  });

  it('accessor change names get/set', () => {
    const actual = base();
    actual.classes.Cell.members.value.set = false;
    expect(compareApiSurface(actual, base()).errors).to.deep.equal([
      'changed: Cell.value (accessor get/set → accessor get)',
    ]);
  });

  it('whole classes and exports are reported', () => {
    const actual = clone(base());
    delete actual.classes.Worksheet;
    actual.classes.Foo = { extends: [], members: {}, statics: {}, instance: {} };
    delete actual.exports.Workbook;
    actual.exports.Bar = { type: 'function', arity: 0 };
    expect(compareApiSurface(actual, base()).errors).to.deep.equal([
      'added: class Foo',
      'added: export Bar',
      'removed: class Worksheet',
      'removed: export Workbook',
    ]);
  });

  it('nested export removal and addition are reported by dotted path', () => {
    const withNested = () => {
      const surface = base();
      surface.exports.stream = { type: 'object' };
      surface.exports['stream.xlsx'] = { type: 'object' };
      surface.exports['stream.xlsx.WorkbookReader'] = { type: 'class', name: 'WorkbookReader' };
      return surface;
    };
    const removed = withNested();
    delete removed.exports['stream.xlsx.WorkbookReader'];
    expect(compareApiSurface(removed, withNested()).errors).to.deep.equal([
      'removed: export stream.xlsx.WorkbookReader',
    ]);
    const added = withNested();
    added.exports['stream.xlsx.WorkbookWriter'] = { type: 'class', name: 'WorkbookWriter' };
    expect(compareApiSurface(added, withNested()).errors).to.deep.equal(['added: export stream.xlsx.WorkbookWriter']);
  });

  it('extends change is an error', () => {
    const actual = base();
    actual.classes.Worksheet.extends = ['Base'];
    expect(compareApiSurface(actual, base()).errors).to.deep.equal(['changed: Worksheet extends (nothing → Base)']);
  });

  it('enum export value change is an error', () => {
    const expected = base();
    expected.exports.ValueType = { type: 'enum', values: { Null: 0, Merge: 1 } };
    const actual = clone(expected);
    actual.exports.ValueType.values.Merge = 2;
    const { errors } = compareApiSurface(actual, expected);
    expect(errors).to.have.length(1);
    expect(errors[0]).to.match(/^changed: export ValueType \(/);
    expect(errors[0]).to.include('"Merge":1').and.to.include('"Merge":2');
  });

  it('internal change is only a warning', () => {
    const actual = base();
    delete actual.internal.Cell.members._value;
    actual.internal.Cell.members._renamed = { kind: 'property', type: 'object' };
    expect(compareApiSurface(actual, base())).to.deep.equal({
      errors: [],
      warnings: ['added: Cell._renamed', 'removed: Cell._value'],
    });
  });
});

describe('rename map', () => {
  const entry = (from, to, section = 'members') => ({ class: 'Cell', section, from, to, visibility: 'private' });

  it('renamed internal member reports nothing', () => {
    const actual = base();
    delete actual.internal.Cell.members._value;
    actual.internal.Cell.members.rawValue = { kind: 'property', type: 'object' };
    expect(compareApiSurface(actual, base(), [entry('_value', 'rawValue')])).to.deep.equal({
      errors: [],
      warnings: [],
    });
  });

  it('undocumented public member renamed to internal reports nothing', () => {
    const actual = base();
    const { toString, ...rest } = actual.classes.Cell.members;
    actual.classes.Cell.members = rest;
    actual.internal.Cell.members.describe = toString;
    expect(compareApiSurface(actual, base(), [entry('toString', 'describe')])).to.deep.equal({
      errors: [],
      warnings: [],
    });
  });

  it('removal listed with to null reports nothing', () => {
    const actual = base();
    delete actual.classes.Cell.members.toString;
    expect(compareApiSurface(actual, base(), [entry('toString', null)])).to.deep.equal({ errors: [], warnings: [] });
  });

  it('unlisted public removal is still an error', () => {
    const actual = base();
    delete actual.classes.Cell.members.toString;
    expect(compareApiSurface(actual, base(), []).errors).to.deep.equal(['removed: Cell.toString']);
  });

  it('map entry whose from is not in the reference is an error', () => {
    expect(compareApiSurface(base(), base(), [entry('_missing', 'x')]).errors).to.deep.equal([
      'rename map: Cell._missing not in reference',
    ]);
  });

  it('prototype names are looked up as own keys only', () => {
    expect(compareApiSurface(base(), base(), [entry('constructor', 'x')]).errors).to.deep.equal([
      'rename map: Cell.constructor not in reference',
    ]);
  });

  it('an entry already applied to the reference is skipped', () => {
    const reference = base();
    delete reference.internal.Cell.members._value;
    reference.internal.Cell.members.rawValue = { kind: 'property', type: 'object' };
    expect(compareApiSurface(reference, reference, [entry('_value', 'rawValue')])).to.deep.equal({
      errors: [],
      warnings: [],
    });
  });

  it('an absent from with to null is skipped', () => {
    expect(compareApiSurface(base(), base(), [entry('_gone', null)])).to.deep.equal({ errors: [], warnings: [] });
  });

  it('an invalid entry is an error', () => {
    const bad = { class: 'Cell', section: 'rows', from: '_a', to: 'a', visibility: 'private' };
    expect(compareApiSurface(base(), base(), [bad]).errors).to.deep.equal([
      `rename map: invalid entry ${JSON.stringify(bad)}`,
    ]);
  });

  it('a mapped name is classified internal', () => {
    const map = [{ class: 'Worksheet', section: 'instance', from: '_rows', to: 'rows', visibility: 'private' }];
    expect(isInternalName('Worksheet', 'instance', 'rows', map)).to.equal(true);
    expect(isInternalName('Worksheet', 'instance', 'name', [])).to.equal(false);
    expect(isInternalName('X', 'members', '_a', [])).to.equal(true);
  });
});

describe('collectApiSurface', () => {
  it('walk is deterministic', async () => {
    const first = await collectApiSurface(ExcelJS);
    const second = await collectApiSurface(ExcelJS);
    expect(toStableJson(second)).to.equal(toStableJson(first));
  }, 10000);

  it('a mapped public Cell member lands under internal', async () => {
    const map = [{ class: 'Cell', section: 'members', from: 'text', to: 'text', visibility: 'internal' }];
    const surface = await collectApiSurface(ExcelJS, map);
    expect(surface.classes.Cell.members).to.not.have.property('text');
    expect(surface.internal.Cell.members).to.have.property('text');
  }, 10000);
});

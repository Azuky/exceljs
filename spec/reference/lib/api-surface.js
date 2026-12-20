const path = require('path');
const { PassThrough, Readable } = require('stream');
const { toStableJson } = require('./stable-json');
const { FIXED_DATE, pinTimezone, restoreTimezone } = require('./fixed');

// Snapshot of the runtime public API surface of the lib (input of the Stage 4 rewrite net and of Stage 5's typings
// check). Shape of collectApiSurface():
//   exports:  { <top-level key>: { type: 'class', name } | { type: 'function', arity } | { type: 'enum', values }
//                                 | { type: 'object' } (its members follow as `a.b` keys) | { type: <typeof> } }
//             keyed by dotted path for nested objects, e.g. `stream.xlsx.WorkbookReader`
//   classes:  { <constructor.name>: { extends: [<ancestor names>], members, statics, instance } }  (public names)
//   internal: { <constructor.name>: { members, statics, instance } }          (`_` names and rename-map targets)
//     members:  prototype members (lib prototypes only):  { kind: 'method', arity } | { kind: 'accessor', get, set }
//     statics:  own members of the constructor, same shapes (plus properties)
//     instance: own instance properties: { kind: 'property', type, ctor? }; `type`/`ctor` are sorted lists when the
//               instances seen disagree
// A "lib class" is a constructor exported (module.exports, or a function-valued property of it) by a module under
// lib/ that is loaded in require.cache. Only instances of lib classes are walked; everything else (Node built-ins,
// EventEmitter, dependency classes) is recorded as a plain property value (`type` + `ctor`) or as an `extends` name.
// Lib-entry only: the dist bundles have no per-file modules, so this cannot run against them.

const LIB_DIR = path.resolve(__dirname, '../../../build/lib') + path.sep;
// `arguments`/`caller` are own properties of sloppy-mode functions (e.g. StreamBuf) on Node <= 24 only: engine, not API
const EXCLUDED_STATICS = new Set(['length', 'name', 'prototype', 'arguments', 'caller']);

// `_` names are internal; so are the `to` names of the committed rename map (spec/reference/renames.json), which
// are internal members whose underscore was dropped.
const isInternalName = (className, section, name, renames = []) =>
  name.startsWith('_') || renames.some((r) => r.class === className && r.section === section && r.to === name);

function collectLibConstructors() {
  const ctors = new Set();
  for (const [filename, mod] of Object.entries(require.cache)) {
    if (!filename.startsWith(LIB_DIR) || !mod.exports) continue;
    const exported = mod.exports;
    if (typeof exported === 'function') ctors.add(exported);
    if (exported && (typeof exported === 'object' || typeof exported === 'function')) {
      for (const value of Object.values(exported)) if (typeof value === 'function') ctors.add(value);
    }
  }
  return ctors;
}

function describeValue(value) {
  if (value === null) return { type: 'null' };
  if (Array.isArray(value)) return { type: 'array' };
  const type = typeof value;
  if (type !== 'object') return { type };
  const proto = Object.getPrototypeOf(value);
  return proto && proto.constructor && proto.constructor.name ? { type, ctor: proto.constructor.name } : { type };
}

function describeDescriptor(descriptor) {
  if (descriptor.get || descriptor.set) return { kind: 'accessor', get: !!descriptor.get, set: !!descriptor.set };
  if (typeof descriptor.value === 'function') return { kind: 'method', arity: descriptor.value.length };
  return { kind: 'property', ...describeValue(descriptor.value) };
}

const sortedOrSingle = (set) => {
  const list = [...set].sort();
  return list.length === 1 ? list[0] : list;
};

function mergeProperty(acc, name, described) {
  if (!acc.has(name)) acc.set(name, { types: new Set(), ctors: new Set() });
  const slot = acc.get(name);
  slot.types.add(described.type);
  if (described.ctor) slot.ctors.add(described.ctor);
}

function propertyEntries(acc) {
  const out = {};
  for (const name of [...acc.keys()].sort()) {
    const { types, ctors } = acc.get(name);
    out[name] = { kind: 'property', type: sortedOrSingle(types) };
    if (ctors.size) out[name].ctor = sortedOrSingle(ctors);
  }
  return out;
}

const emptyGroup = () => ({ members: {}, statics: {}, instance: {} });
const sortKeys = (obj) =>
  Object.fromEntries(
    Object.keys(obj)
      .sort()
      .map((key) => [key, obj[key]]),
  );

function isPlain(value) {
  const proto = Object.getPrototypeOf(value);
  return Array.isArray(value) || proto === Object.prototype || proto === null;
}

function walk(roots, libCtors, renames) {
  const byName = new Map(); // constructor.name -> { ctor, instanceProps: Map }
  const visited = new Set();
  const queue = [...roots];

  const register = (instance) => {
    const ctor = instance.constructor;
    if (!ctor.name) throw new Error('Anonymous lib constructor in the api walk');
    let entry = byName.get(ctor.name);
    if (entry && entry.ctor !== ctor) {
      throw new Error(`Two different lib constructors share the name "${ctor.name}"`);
    }
    if (!entry) {
      entry = { ctor, instanceProps: new Map() };
      byName.set(ctor.name, entry);
    }
    return entry;
  };

  // lib instances are recorded; plain objects/arrays are only traversed to find lib instances inside them
  const visit = (value) => {
    if (value === null || typeof value !== 'object' || visited.has(value)) return;
    visited.add(value);
    if (isPlain(value)) {
      for (const key of Reflect.ownKeys(value)) {
        const descriptor = Object.getOwnPropertyDescriptor(value, key);
        if ('value' in descriptor) queue.push(descriptor.value);
      }
      return;
    }
    if (!libCtors.has(value.constructor)) return;
    const entry = register(value);
    for (const key of Object.getOwnPropertyNames(value)) {
      const descriptor = Object.getOwnPropertyDescriptor(value, key);
      if (!('value' in descriptor)) continue;
      mergeProperty(entry.instanceProps, key, describeValue(descriptor.value));
      queue.push(descriptor.value);
    }
  };
  for (let i = 0; i < queue.length; i++) visit(queue[i]);

  const classes = {};
  const internal = {};
  for (const name of [...byName.keys()].sort()) {
    const { ctor, instanceProps } = byName.get(name);
    const pub = emptyGroup();
    const priv = emptyGroup();
    const place = (section, key, entry) =>
      ((isInternalName(name, section, key, renames) ? priv : pub)[section][key] = entry);

    const extendsChain = [];
    for (let proto = Object.getPrototypeOf(ctor.prototype); proto && proto !== Object.prototype;) {
      extendsChain.push(proto.constructor.name);
      proto = Object.getPrototypeOf(proto);
    }
    // members: lib prototypes only, nearest definition wins; stops at the first non-lib prototype
    for (let proto = ctor.prototype; proto && libCtors.has(proto.constructor); proto = Object.getPrototypeOf(proto)) {
      for (const [key, descriptor] of Object.entries(Object.getOwnPropertyDescriptors(proto))) {
        if (key !== 'constructor' && !Object.hasOwn(pub.members, key) && !Object.hasOwn(priv.members, key)) {
          place('members', key, describeDescriptor(descriptor));
        }
      }
    }
    for (const [key, descriptor] of Object.entries(Object.getOwnPropertyDescriptors(ctor))) {
      if (!EXCLUDED_STATICS.has(key)) place('statics', key, describeDescriptor(descriptor));
    }
    const instance = propertyEntries(instanceProps);
    for (const [key, entry] of Object.entries(instance)) place('instance', key, entry);

    classes[name] = {
      extends: extendsChain,
      members: sortKeys(pub.members),
      statics: sortKeys(pub.statics),
      instance: sortKeys(pub.instance),
    };
    const hasInternal = Object.values(priv).some((group) => Object.keys(group).length);
    if (hasInternal) {
      internal[name] = {
        members: sortKeys(priv.members),
        statics: sortKeys(priv.statics),
        instance: sortKeys(priv.instance),
      };
    }
  }
  return { classes, internal };
}

// Flat map keyed by dotted path (`stream.xlsx.WorkbookReader`): objects holding objects/functions are recorded as
// `{ type: 'object' }` and recursed into, so a nested addition or removal is reported by its own path.
function describeExports(ExcelJS, libCtors) {
  const out = {};
  const seen = new Set();
  const describe = (prefix, container) => {
    seen.add(container);
    for (const key of Object.keys(container).sort()) {
      const value = container[key];
      const id = prefix ? `${prefix}.${key}` : key;
      if (typeof value === 'function') {
        out[id] = libCtors.has(value) ? { type: 'class', name: value.name } : { type: 'function', arity: value.length };
      } else if (value !== null && typeof value === 'object') {
        if (Object.values(value).every((v) => v === null || (typeof v !== 'object' && typeof v !== 'function'))) {
          out[id] = { type: 'enum', values: sortKeys(value) };
        } else {
          out[id] = { type: 'object' };
          if (!seen.has(value)) describe(id, value);
        }
      } else {
        out[id] = { type: typeof value };
      }
    }
  };
  describe('', ExcelJS);
  return out;
}

const PNG_1PX = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
  'base64',
);

// Builds every root through normal use of the API. Returns the roots and an async `finish` that completes/destroys
// the streams that were opened (writer commit, reader iteration is already complete).
async function buildRoots(ExcelJS) {
  const roots = [];

  const wb = new ExcelJS.Workbook();
  wb.created = FIXED_DATE;
  wb.modified = FIXED_DATE;
  const ws = wb.addWorksheet('Api');
  const row = ws.addRow([null, 1, 'text', FIXED_DATE]);
  ws.getCell('E1').value = { text: 'link', hyperlink: 'https://example.com/' };
  ws.getCell('F1').value = { formula: 'B1+1', result: 2 };
  ws.getCell('G1').value = { formula: 'B1+2', result: 3 };
  ws.getCell('H1').value = { sharedFormula: 'G1', result: 4 };
  ws.getCell('I1').value = {
    richText: [{ text: 'rich', font: { bold: true } }, { text: ' text' }],
  };
  ws.getCell('J1').value = true;
  ws.getCell('K1').value = { error: '#N/A' };
  ws.getCell('A2').value = 'merged';
  ws.mergeCells('A2:B3');
  const cell = ws.getCell('B1');
  cell.note = 'a note';
  cell.dataValidation = {
    type: 'whole',
    operator: 'between',
    formulae: [1, 9],
  };
  ws.getColumn(1).width = 10;
  ws.addTable({
    name: 'ApiTable',
    ref: 'A6',
    columns: [{ name: 'a' }, { name: 'b' }],
    rows: [[1, 2]],
  });
  const imageId = wb.addImage({ buffer: PNG_1PX, extension: 'png' });
  ws.addImage(imageId, 'D6:E8');
  wb.definedNames.add('Api!$A$1', 'ApiName');
  ws.addConditionalFormatting({
    ref: 'A1:B1',
    rules: [
      {
        type: 'cellIs',
        operator: 'greaterThan',
        formulae: [0],
        style: { font: { bold: true } },
      },
    ],
  });
  roots.push(wb, ws, row, cell, ...ws.getRow(1)._cells, ws.getColumn(1), ws.getTable('ApiTable'));
  roots.push(...ws.getImages(), ws.dataValidations, wb.definedNames, cell.note, wb.xlsx, wb.csv);
  roots.push(new ExcelJS.ModelContainer({}));
  const xlsxBuffer = Buffer.from(await wb.xlsx.writeBuffer());
  roots.push(wb.xlsx, wb.csv);

  // stream writer
  const out = new PassThrough();
  const done = new Promise((resolve, reject) => {
    out.on('data', () => {});
    out.on('end', resolve);
    out.on('error', reject);
  });
  const writer = new ExcelJS.stream.xlsx.WorkbookWriter({
    stream: out,
    useSharedStrings: true,
    useStyles: true,
  });
  const sheetWriter = writer.addWorksheet('Stream');
  sheetWriter.addRow(['a', 1]).commit();
  roots.push(writer, sheetWriter);

  // stream reader: first worksheet and its rows, iterated to the end so nothing stays open
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([xlsxBuffer]), { hyperlinks: 'emit' });
  let first = true;
  for await (const worksheetReader of reader) {
    if (first) roots.push(reader, worksheetReader);
    for await (const readerRow of worksheetReader) {
      if (first) roots.push(readerRow);
      first = false;
    }
    first = false;
  }

  return {
    roots,
    async finish() {
      await writer.commit();
      await done;
    },
  };
}

async function collectApiSurface(ExcelJS, renames = []) {
  const previousTz = pinTimezone();
  try {
    const { roots, finish } = await buildRoots(ExcelJS);
    try {
      const libCtors = collectLibConstructors();
      const { classes, internal } = walk(roots, libCtors, renames);
      return { exports: describeExports(ExcelJS, libCtors), classes, internal };
    } finally {
      await finish();
    }
  } finally {
    restoreTimezone(previousTz);
  }
}

const describeEntry = (entry) => {
  if (entry.kind === 'method') return `method(${entry.arity})`;
  if (entry.kind === 'accessor')
    return `accessor ${[entry.get && 'get', entry.set && 'set'].filter(Boolean).join('/')}`;
  if (entry.kind === 'property') {
    const ctor = entry.ctor ? ` ${JSON.stringify(entry.ctor)}` : '';
    return `property ${JSON.stringify(entry.type)}${ctor}`;
  }
  return JSON.stringify(entry);
};

function diffMaps(actual, expected, errors) {
  for (const key of Object.keys(expected)) {
    if (!Object.hasOwn(actual, key)) errors.push(`removed: ${key}`);
    else if (toStableJson(actual[key]) !== toStableJson(expected[key])) {
      errors.push(`changed: ${key} (${describeEntry(expected[key])} → ${describeEntry(actual[key])})`);
    }
  }
  for (const key of Object.keys(actual)) if (!Object.hasOwn(expected, key)) errors.push(`added: ${key}`);
}

// Flattens class groups into `Class.member` / `Class.member (static)` / `Class.member (instance)` entries.
function flattenGroups(section) {
  const flat = {};
  for (const [name, group] of Object.entries(section || {})) {
    for (const [key, entry] of Object.entries(group.members || {})) flat[`${name}.${key}`] = entry;
    for (const [key, entry] of Object.entries(group.statics || {})) flat[`${name}.${key} (static)`] = entry;
    for (const [key, entry] of Object.entries(group.instance || {})) flat[`${name}.${key} (instance)`] = entry;
  }
  return flat;
}

const RENAME_SECTIONS = ['members', 'statics', 'instance'];
const RENAME_VISIBILITIES = ['private', 'protected', 'internal'];

// Applies the rename map to a copy of the reference: each `from` leaves its group; a non-null `to` re-enters as
// internal. An entry already applied to the reference (a reference regenerated through the map) is skipped.
function applyRenames(expected, renames, errors) {
  const copy = JSON.parse(JSON.stringify(expected));
  for (const entry of renames) {
    const { class: className, section, from, to, visibility } = entry;
    if (
      typeof className !== 'string' ||
      typeof from !== 'string' ||
      !RENAME_SECTIONS.includes(section) ||
      !(typeof to === 'string' || to === null) ||
      !RENAME_VISIBILITIES.includes(visibility)
    ) {
      errors.push(`rename map: invalid entry ${JSON.stringify(entry)}`);
      continue;
    }
    const has = (g, name) => Object.hasOwn(copy[g]?.[className]?.[section] ?? {}, name);
    const group = ['classes', 'internal'].find((g) => has(g, from));
    if (!group) {
      if (to === null || has('internal', to)) continue;
      errors.push(`rename map: ${className}.${from} not in reference`);
      continue;
    }
    const descriptor = copy[group][className][section][from];
    delete copy[group][className][section][from];
    if (to === null) continue;
    copy.internal = copy.internal || {};
    const target = (copy.internal[className] = copy.internal[className] || { members: {}, statics: {}, instance: {} });
    (target[section] = target[section] || {})[to] = descriptor;
  }
  return copy;
}

function compareApiSurface(actual, reference, renames = []) {
  const errors = [];
  const warnings = [];
  const expected = applyRenames(reference, renames, errors);

  const flatExports = (surface) =>
    Object.fromEntries(Object.entries(surface.exports || {}).map(([key, entry]) => [`export ${key}`, entry]));
  diffMaps(flatExports(actual), flatExports(expected), errors);

  const actualClasses = actual.classes || {};
  const expectedClasses = expected.classes || {};
  for (const name of Object.keys(expectedClasses))
    if (!Object.hasOwn(actualClasses, name)) errors.push(`removed: class ${name}`);
  for (const name of Object.keys(actualClasses))
    if (!Object.hasOwn(expectedClasses, name)) errors.push(`added: class ${name}`);
  const common = (section) =>
    Object.fromEntries(
      Object.entries(section || {}).filter(
        ([name]) => Object.hasOwn(actualClasses, name) && Object.hasOwn(expectedClasses, name),
      ),
    );
  diffMaps(flattenGroups(common(actualClasses)), flattenGroups(common(expectedClasses)), errors);
  for (const name of Object.keys(expectedClasses)) {
    if (!Object.hasOwn(actualClasses, name)) continue;
    const before = expectedClasses[name].extends.join(' > ');
    const after = actualClasses[name].extends.join(' > ');
    if (before !== after) errors.push(`changed: ${name} extends (${before || 'nothing'} → ${after || 'nothing'})`);
  }

  diffMaps(flattenGroups(actual.internal), flattenGroups(expected.internal), warnings);
  return { errors: errors.sort(), warnings: warnings.sort() };
}

module.exports = { collectApiSurface, compareApiSurface, isInternalName, LIB_DIR };

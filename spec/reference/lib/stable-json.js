const crypto = require('crypto');

const sha256 = (bytes) => crypto.createHash('sha256').update(bytes).digest('hex');

const bytesOf = (value) => {
  if (value instanceof ArrayBuffer) return Buffer.from(value);
  if (ArrayBuffer.isView(value)) return Buffer.from(value.buffer, value.byteOffset, value.byteLength);
  return null;
};

function fail(what, path) {
  throw new TypeError(`Cannot serialize ${what} at ${path}`);
}

// Reduces a value to plain JSON-safe data with sorted keys; `stack` holds the current ancestors.
function encode(value, path, stack) {
  if (value === null) return null;
  switch (typeof value) {
    case 'string':
    case 'boolean':
      return value;
    case 'number':
      if (Number.isNaN(value)) return { $number: 'NaN' };
      if (!Number.isFinite(value)) return { $number: value > 0 ? 'Infinity' : '-Infinity' };
      return Object.is(value, -0) ? 0 : value;
    case 'function':
      return fail('function', path);
    case 'bigint':
      return fail('bigint', path);
    case 'symbol':
      return fail('symbol', path);
    default:
  }

  if (value instanceof Date) return { $date: value.toISOString() };
  const bytes = bytesOf(value);
  if (bytes) return { $bytes: { length: bytes.length, sha256: sha256(bytes) } };
  if (value instanceof Map || value instanceof Set) return fail(value.constructor.name, path);
  if (stack.includes(value)) return fail('circular reference', path);

  stack.push(value);
  let out;
  if (Array.isArray(value)) {
    out = value.map((item, i) => (item === undefined ? null : encode(item, `${path}[${i}]`, stack)));
  } else {
    out = {};
    Object.keys(value)
      .sort()
      .forEach((key) => {
        if (value[key] !== undefined) out[key] = encode(value[key], `${path}.${key}`, stack);
      });
  }
  stack.pop();
  return out;
}

function toStableJson(value) {
  return `${JSON.stringify(encode(value, '$', []), null, 2)}\n`;
}

module.exports = { toStableJson };

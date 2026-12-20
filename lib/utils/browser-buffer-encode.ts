// eslint-disable-next-line node/no-unsupported-features/node-builtins
const textEncoder = typeof TextEncoder === 'undefined' ? null : new TextEncoder();
import buffer = require('buffer');
const { Buffer } = buffer;

function stringToBuffer(str: string): Buffer;
function stringToBuffer<T>(str: T): T;
function stringToBuffer(str: unknown): unknown {
  if (typeof str !== 'string') {
    return str;
  }
  if (textEncoder) {
    return Buffer.from(textEncoder.encode(str).buffer);
  }
  return Buffer.from(str);
}

const browserBufferEncode: { stringToBuffer: typeof stringToBuffer } = { stringToBuffer };

export = browserBufferEncode;

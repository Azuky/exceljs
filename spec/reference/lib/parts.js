const crypto = require('crypto');
const { TextDecoder } = require('util');
const JSZip = require('jszip');
const { normalizeParts, RULES } = require('./normalize');

const CONTEXT = 60; // chars shown on each side of the first differing column
const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

async function unpackXlsx(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const names = Object.keys(zip.files)
    .filter((name) => !zip.files[name].dir)
    .sort();
  const parts = new Map();
  for (const name of names) {
    parts.set(name, await zip.files[name].async('nodebuffer'));
  }
  return parts;
}

const sha = (buf) => crypto.createHash('sha256').update(buf).digest('hex');

// Index of the first character where two strings differ (the shorter length when one is a prefix of the other).
function firstDiffIndex(a, b) {
  const max = Math.min(a.length, b.length);
  let i = 0;
  while (i < max && a[i] === b[i]) i++;
  return i;
}

// ~CONTEXT chars either side of `index`, with an ellipsis where the line is clipped.
function snippet(line, index) {
  const start = Math.max(0, index - CONTEXT);
  const end = Math.min(line.length, index + CONTEXT);
  return `${start > 0 ? '…' : ''}${line.slice(start, end)}${end < line.length ? '…' : ''}`;
}

// Returns the text of a buffer, or null when it is binary (NUL byte or invalid UTF-8).
function asText(buf) {
  if (buf.includes(0)) return null;
  try {
    return utf8.decode(buf);
  } catch (e) {
    return null;
  }
}

function diffPart(name, actual, expected) {
  if (actual.equals(expected)) return null;
  const a = asText(actual);
  const e = asText(expected);
  if (a === null || e === null) {
    return `differs: ${name} (binary, sha256 ${sha(expected).slice(0, 8)}… vs ${sha(actual).slice(0, 8)}…)`;
  }
  const aLines = a.split('\n');
  const eLines = e.split('\n');
  const max = Math.max(aLines.length, eLines.length);
  for (let i = 0; i < max; i++) {
    if (aLines[i] !== eLines[i]) {
      const expectedLine = eLines[i] || '';
      const actualLine = aLines[i] || '';
      const col = firstDiffIndex(actualLine, expectedLine);
      return `differs: ${name} line ${i + 1} col ${col + 1}: expected «${snippet(expectedLine, col)}» got «${snippet(actualLine, col)}»`;
    }
  }
  // Bytes differ but no line does (e.g. a stray BOM): never report equal.
  return `differs: ${name} (bytes differ, no line difference)`;
}

function diffParts(actual, expected) {
  const problems = [];
  for (const name of expected.keys()) {
    if (!actual.has(name)) problems.push(`missing part: ${name}`);
  }
  for (const [name, buf] of actual) {
    if (!expected.has(name)) problems.push(`extra part: ${name}`);
    else {
      const line = diffPart(name, buf, expected.get(name));
      if (line) problems.push(line);
    }
  }
  return problems.sort();
}

module.exports = { unpackXlsx, normalizeParts, diffParts, RULES };

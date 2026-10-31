const fs = require('fs');
const path = require('path');

// Reads the committed `parts/` tree of a reference directory; keys use `/` on every OS, sorted.
async function readExpectedParts(dir) {
  const root = path.join(dir, 'parts');
  const names = [];
  const walk = (current, prefix) => {
    for (const entry of fs.readdirSync(current, { withFileTypes: true })) {
      const rel = prefix ? `${prefix}/${entry.name}` : entry.name;
      if (entry.isDirectory()) walk(path.join(current, entry.name), rel);
      else names.push(rel);
    }
  };
  if (fs.existsSync(root)) walk(root, '');
  names.sort();
  const parts = new Map();
  for (const name of names) parts.set(name, await fs.promises.readFile(path.join(root, ...name.split('/'))));
  return parts;
}

// Describes the first differing line of two texts, or '' when they are equal.
function firstDifferingLine(actual, expected) {
  if (actual === expected) return '';
  const a = actual.split('\n');
  const b = expected.split('\n');
  const max = Math.max(a.length, b.length);
  for (let i = 0; i < max; i++) {
    if (a[i] !== b[i]) return `line ${i + 1}:\n  actual:   ${a[i]}\n  expected: ${b[i]}`;
  }
  return '';
}

module.exports = { readExpectedParts, firstDifferingLine };

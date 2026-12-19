const fs = require('fs');
const path = require('path');
const zlib = require('zlib');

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

const GZIP_THRESHOLD = 1048576; // refs larger than 1 MiB are stored gzipped

const GZIP_OS_UNIX = 3;

// gzipSync stamps the header OS byte (offset 9) with the platform it runs on; pin it so any OS writes the same bytes.
function gzipDeterministic(buf) {
  const out = zlib.gzipSync(buf, { level: 9 });
  out[9] = GZIP_OS_UNIX;
  return out;
}

// Writes a reference as `<jsonPath>` or, above 1 MiB, `<jsonPath>.gz` (level 9, no mtime: deterministic). Exactly one
// variant exists afterwards.
function writeRef(jsonPath, text) {
  const buf = Buffer.from(text, 'utf8');
  const gzipped = buf.length > GZIP_THRESHOLD;
  fs.mkdirSync(path.dirname(jsonPath), { recursive: true });
  fs.rmSync(jsonPath, { force: true });
  fs.rmSync(`${jsonPath}.gz`, { force: true });
  fs.writeFileSync(gzipped ? `${jsonPath}.gz` : jsonPath, gzipped ? gzipDeterministic(buf) : buf);
  return gzipped;
}

// Reads what writeRef wrote; throws unless exactly one of `<jsonPath>` / `<jsonPath>.gz` exists.
function readRef(jsonPath) {
  const plain = fs.existsSync(jsonPath);
  const gz = fs.existsSync(`${jsonPath}.gz`);
  if (plain === gz)
    throw new Error(`expected exactly one of ${jsonPath} / ${jsonPath}.gz, found ${plain ? 'both' : 'neither'}`);
  return plain
    ? fs.readFileSync(jsonPath, 'utf8')
    : zlib.gunzipSync(fs.readFileSync(`${jsonPath}.gz`)).toString('utf8');
}

module.exports = { gzipDeterministic, readExpectedParts, firstDifferingLine, writeRef, readRef };

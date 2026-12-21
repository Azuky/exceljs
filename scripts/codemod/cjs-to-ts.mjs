// Usage: node scripts/codemod/cjs-to-ts.mjs <file.js>...
// git-mv each file to .ts, rewrite CommonJS module syntax to import = require / export =,
// and print every line left alone that still needs a manual edit (`file:line: manual`).
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const SINGLE = /^const (\w+) = require\('([^']+)'\);$/;
const DESTRUCT_ONE = /^const (\{[^}]*\}) = require\('([^']+)'\);$/;
const DESTRUCT_OPEN = /^const \{$/;
const DESTRUCT_CLOSE = /^\} = require\('([^']+)'\);$/;
const EXPORT = /^module\.exports = (\w+);$/;
const NEEDS_MANUAL = /require\(|module\.exports|exports\./;

const moduleBinding = (path) =>
  path
    .split(/[/:]/)
    .pop()
    .replace(/[-_.]+(\w)/g, (_, c) => c.toUpperCase());

const destructuredNames = (text) =>
  text
    .replace(/[{}]/g, '')
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean)
    .map((s) => s.split('=')[0].split(':').pop().trim());

function transform(source) {
  const lines = source.split('\n');
  const out = [];
  const manual = [];
  const keep = (i, n = 1) => {
    out.push(...lines.slice(i, i + n));
    if (NEEDS_MANUAL.test(lines[i])) manual.push(i + 1);
  };

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    let m;
    if ((m = SINGLE.exec(line))) {
      out.push(`import ${m[1]} = require('${m[2]}');`);
    } else if ((m = EXPORT.exec(line))) {
      out.push(`export = ${m[1]};`);
    } else if ((m = DESTRUCT_ONE.exec(line))) {
      const binding = moduleBinding(m[2]);
      if (destructuredNames(m[1]).includes(binding)) keep(i);
      else out.push(`import ${binding} = require('${m[2]}');`, `const ${m[1]} = ${binding};`);
    } else if (DESTRUCT_OPEN.test(line)) {
      let end = i + 1;
      while (end < lines.length && !/^\}/.test(lines[end])) end++;
      const close = lines[end] && DESTRUCT_CLOSE.exec(lines[end]);
      const binding = close && moduleBinding(close[1]);
      if (!close || destructuredNames(lines.slice(i + 1, end).join(',')).includes(binding)) {
        keep(i);
        continue;
      }
      out.push(`import ${binding} = require('${close[1]}');`, ...lines.slice(i, end), `} = ${binding};`);
      i = end;
    } else {
      keep(i);
    }
  }
  return { code: out.join('\n'), manual };
}

export { transform };

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  for (const file of process.argv.slice(2)) {
    const target = file.replace(/\.js$/, '.ts');
    execFileSync('git', ['mv', '--', file, target]);
    const { code, manual } = transform(readFileSync(target, 'utf8'));
    writeFileSync(target, code);
    for (const line of manual) console.log(`${target}:${line}: manual`);
  }
}

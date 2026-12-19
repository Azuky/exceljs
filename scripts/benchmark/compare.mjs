/* eslint-disable no-console, no-process-exit */
// Compares benchmark JSON files (base vs head) and prints a markdown table.
// Usage: node scripts/benchmark/compare.mjs --base a.json[,a2.json] --head b.json[,b2.json] [--margin 0.10]
// Always exits 0 (slowdowns are warnings, never failures) unless the arguments are invalid (exit 2).
import fs from 'node:fs';
import { pathToFileURL } from 'node:url';

const DEFAULT_MARGIN = 0.1;

const median = (values) => {
  const sorted = [...values].sort((a, b) => a - b);
  const mid = sorted.length >> 1;
  return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
};

// Pools the runs of every result object per case. A case is `null` when it is absent or errored on any side file.
const pool = (results) => {
  const pooled = new Map();
  for (const result of results) {
    for (const [name, entry] of Object.entries(result.cases || {})) {
      const valid = entry && !entry.error && Array.isArray(entry.runsMs) && entry.runsMs.length > 0;
      if (!pooled.has(name)) pooled.set(name, valid ? [] : null);
      const current = pooled.get(name);
      if (current === null) continue;
      if (valid) current.push(...entry.runsMs);
      else pooled.set(name, null);
    }
  }
  return pooled;
};

export const compare = (base, head, margin = DEFAULT_MARGIN) => {
  const baseCases = pool(base);
  const headCases = pool(head);
  const names = [...new Set([...baseCases.keys(), ...headCases.keys()])];
  const rows = [];
  const warnings = [];

  for (const name of names) {
    const baseRuns = baseCases.get(name);
    const headRuns = headCases.get(name);
    const row = { name, baseMs: null, headMs: null, deltaPct: null, status: 'n/a' };
    if (baseRuns) row.baseMs = median(baseRuns);
    if (headRuns) row.headMs = median(headRuns);

    if (baseRuns && headRuns) {
      row.deltaPct = ((row.headMs - row.baseMs) / row.baseMs) * 100;
      if (row.headMs > row.baseMs * (1 + margin)) row.status = 'slower';
      else if (row.headMs < row.baseMs * (1 - margin)) row.status = 'faster';
      else row.status = 'ok';
    } else if (headRuns && !baseCases.has(name)) {
      row.status = 'new';
    }

    if (row.status === 'slower') {
      warnings.push(
        `::warning::Benchmark slower: ${name} is ${row.deltaPct.toFixed(1)}% slower than base ` +
          `(${row.baseMs.toFixed(0)} ms -> ${row.headMs.toFixed(0)} ms, margin ${(margin * 100).toFixed(0)}%)`,
      );
    }
    rows.push(row);
  }
  return { rows, warnings };
};

const fmtMs = (ms) => (ms === null ? '-' : ms.toFixed(0));
const fmtPct = (pct) => (pct === null ? '-' : `${pct > 0 ? '+' : ''}${pct.toFixed(1)}%`);

export const renderTable = (rows) =>
  [
    '| case | base ms | head ms | Δ% | status |',
    '| --- | ---: | ---: | ---: | --- |',
    ...rows.map((r) => `| ${r.name} | ${fmtMs(r.baseMs)} | ${fmtMs(r.headMs)} | ${fmtPct(r.deltaPct)} | ${r.status} |`),
  ].join('\n');

const parseArgs = (argv) => {
  const args = { margin: DEFAULT_MARGIN };
  // pnpm forwards the `--` separator to the script: ignore it (benchmark.js does the same)
  const tokens = argv.filter((token) => token !== '--');
  for (let i = 0; i < tokens.length; i += 2) {
    const flag = tokens[i];
    const value = tokens[i + 1];
    if (value === undefined) throw new Error(`Missing value for ${flag}`);
    if (flag === '--base') args.base = value.split(',').filter(Boolean);
    else if (flag === '--head') args.head = value.split(',').filter(Boolean);
    else if (flag === '--margin') {
      args.margin = Number(value);
      if (!Number.isFinite(args.margin) || args.margin < 0) throw new Error(`Invalid margin: ${value}`);
    } else throw new Error(`Unknown argument: ${flag}`);
  }
  if (!args.base?.length || !args.head?.length) throw new Error('Both --base and --head are required');
  return args;
};

const main = () => {
  let args;
  let base;
  let head;
  try {
    args = parseArgs(process.argv.slice(2));
    const load = (file) => JSON.parse(fs.readFileSync(file, 'utf8'));
    base = args.base.map(load);
    head = args.head.map(load);
  } catch (err) {
    console.error(`${err.message}\nUsage: compare.mjs --base a.json[,b.json] --head c.json[,d.json] [--margin 0.10]`);
    process.exit(2);
  }
  const { rows, warnings } = compare(base, head, args.margin);
  console.log(renderTable(rows));
  if (warnings.length) console.log(`\n${warnings.join('\n')}`);
};

// Node resolves the main module to its realpath, so compare against the realpath of argv[1] (symlinked checkouts).
if (process.argv[1] && import.meta.url === pathToFileURL(fs.realpathSync(process.argv[1])).href) main();

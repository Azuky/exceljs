/* eslint-disable no-console, no-process-exit */
// Usage: node --expose-gc benchmark [--lib <entry>] [--json <file>] [--runs <n>] [--only <case,...>]
// Run via `pnpm run benchmark` so --expose-gc is set.
const fs = require('fs');
const path = require('path');
const cases = require('./scripts/benchmark/cases');

const parseArgs = (argv) => {
  const args = { lib: './build/lib/exceljs.nodejs.js', json: null, runs: 3, only: null };
  for (let i = 0; i < argv.length; i += 2) {
    const flag = argv[i];
    const value = argv[i + 1];
    if (value === undefined) throw new Error(`Missing value for ${flag}`);
    if (flag === '--lib') args.lib = value;
    else if (flag === '--json') args.json = value;
    else if (flag === '--runs') {
      args.runs = Number(value);
      if (!Number.isInteger(args.runs) || args.runs < 1) throw new Error(`Invalid --runs: ${value}`);
    } else if (flag === '--only') args.only = value.split(',').filter(Boolean);
    else throw new Error(`Unknown argument: ${flag}`);
  }
  return args;
};

const currentMemoryUsage = ({ runGarbageCollector }) => {
  if (runGarbageCollector) global.gc();
  return Math.round((process.memoryUsage().heapUsed / 1024 / 1024) * 100) / 100;
};

const elapsedMs = (start) => Number(process.hrtime.bigint() - start) / 1e6;
const fmtMs = (ms) => `${Math.round(ms)}ms`;

const median = (values) => {
  const sorted = [...values].sort((a, b) => a - b);
  const mid = sorted.length >> 1;
  return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
};

async function runProfiling(name, run, runs) {
  console.log('');
  console.log('####################################################');
  console.log(`WARMUP: Current memory usage: ${currentMemoryUsage({ runGarbageCollector: true })} MB`);
  console.log(`WARMUP: ${name} profiling started`);
  const warmupStart = process.hrtime.bigint();
  await run();
  console.log(`WARMUP: ${name} profiling finished in ${fmtMs(elapsedMs(warmupStart))}`);
  console.log(`WARMUP: Current memory usage (before GC): ${currentMemoryUsage({ runGarbageCollector: false })} MB`);
  console.log(`WARMUP: Current memory usage (after GC): ${currentMemoryUsage({ runGarbageCollector: true })} MB`);

  const runsMs = [];
  let heapAfterGcMb = 0;
  for (let i = 1; i <= runs; i += 1) {
    console.log('');
    console.log('####################################################');
    console.log(`RUN ${i}: ${name} profiling started`);
    const start = process.hrtime.bigint();
    await run(); // eslint-disable-line no-await-in-loop
    const ms = elapsedMs(start);
    runsMs.push(ms);
    console.log(`RUN ${i}: ${name} profiling finished in ${fmtMs(ms)}`);
    console.log(`RUN ${i}: Current memory usage (before GC): ${currentMemoryUsage({ runGarbageCollector: false })} MB`);
    heapAfterGcMb = currentMemoryUsage({ runGarbageCollector: true });
    console.log(`RUN ${i}: Current memory usage (after GC): ${heapAfterGcMb} MB`);
  }
  const medianMs = median(runsMs);
  console.log('');
  console.log(`SUMMARY: ${name} median ${fmtMs(medianMs)} over ${runs} runs (${runsMs.map(fmtMs).join(', ')})`);
  return { runsMs, medianMs, heapAfterGcMb };
}

(async () => {
  if (typeof global.gc !== 'function') {
    console.error(
      'global.gc is not available. Run the benchmark via `pnpm run benchmark` (or `node --expose-gc benchmark`).',
    );
    process.exit(2);
  }
  let args;
  try {
    args = parseArgs(process.argv.slice(2).filter((a) => a !== '--'));
  } catch (err) {
    console.error(err.message);
    process.exit(2);
  }

  const ExcelJS = require(path.resolve(args.lib));
  const selected = args.only ? cases.filter((c) => args.only.includes(c.name)) : cases;
  if (args.only) {
    const unknown = args.only.filter((n) => !cases.some((c) => c.name === n));
    if (unknown.length) {
      console.error(`Unknown case(s): ${unknown.join(', ')}. Available: ${cases.map((c) => c.name).join(', ')}`);
      process.exit(2);
    }
  }

  const result = { node: process.version, lib: args.lib, runs: args.runs, cases: {} };
  let failed = false;
  for (const benchCase of selected) {
    try {
      // eslint-disable-next-line no-await-in-loop
      const ctx = benchCase.prepare ? await benchCase.prepare(ExcelJS) : undefined;
      // eslint-disable-next-line no-await-in-loop
      result.cases[benchCase.name] = await runProfiling(benchCase.name, () => benchCase.run(ExcelJS, ctx), args.runs);
    } catch (err) {
      failed = true;
      console.error(`Case ${benchCase.name} failed:`, err);
      result.cases[benchCase.name] = { error: String((err && err.message) || err) };
    }
  }

  if (args.json) fs.writeFileSync(args.json, `${JSON.stringify(result, null, 2)}\n`);
  // With --json the errors are recorded per case (compare reports them as n/a); without it, fail loudly as before.
  if (failed && !args.json) process.exit(1);
})();

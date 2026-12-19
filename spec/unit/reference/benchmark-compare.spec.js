const fs = require('fs');
const os = require('os');
const path = require('path');
const { spawnSync } = require('child_process');
const { pathToFileURL } = require('url');

const COMPARE = path.resolve(__dirname, '../../../scripts/benchmark/compare.mjs');

const result = (cases) => ({ node: 'v24', lib: 'x', runs: 3, cases });
const ok = (runsMs) => {
  const sorted = [...runsMs].sort((a, b) => a - b);
  return { runsMs, medianMs: sorted[Math.floor(sorted.length / 2)], heapAfterGcMb: 1 };
};

describe('benchmark compare', () => {
  let compare;
  beforeAll(async () => {
    ({ compare } = await import(pathToFileURL(COMPARE).href));
  });

  it('flags a case slower than the margin', () => {
    const { rows, warnings } = compare([result({ a: ok([100]) })], [result({ a: ok([115]) })], 0.1);
    expect(rows).to.have.length(1);
    expect(rows[0]).to.include({ name: 'a', baseMs: 100, headMs: 115, status: 'slower' });
    expect(rows[0].deltaPct).to.be.closeTo(15, 0.001);
    expect(warnings).to.have.length(1);
    expect(warnings[0]).to.match(/^::warning::/);
    expect(warnings[0]).to.include('a');
  });

  it('marks ok within the margin and faster below it', () => {
    const { rows, warnings } = compare(
      [result({ a: ok([100]), b: ok([100]) })],
      [result({ a: ok([105]), b: ok([80]) })],
      0.1,
    );
    expect(rows.map((r) => r.status)).to.deep.equal(['ok', 'faster']);
    expect(warnings).to.have.length(0);
  });

  it('pools runs from several files', () => {
    const { rows } = compare(
      [result({ a: ok([100, 100, 100]) }), result({ a: ok([300, 300, 300]) })],
      [result({ a: ok([100, 100, 100]) }), result({ a: ok([100, 100, 100]) })],
      0.1,
    );
    // pooled base runs: 100x3 + 300x3 -> median (sorted idx 3 of 6 => mean of 100 and 300) = 200
    expect(rows[0].baseMs).to.equal(200);
    expect(rows[0].headMs).to.equal(100);
    expect(rows[0].status).to.equal('faster');
  });

  it('handles a missing case on one side without throwing', () => {
    const { rows, warnings } = compare([result({ gone: ok([10]) })], [result({ fresh: ok([10]) })], 0.1);
    const byName = Object.fromEntries(rows.map((r) => [r.name, r]));
    expect(byName.fresh.status).to.equal('new');
    expect(byName.gone.status).to.equal('n/a');
    expect(warnings).to.have.length(0);
  });

  it('treats a case that errored on a side as n/a', () => {
    const { rows } = compare([result({ a: { error: 'boom' } })], [result({ a: ok([10]) })], 0.1);
    expect(rows[0].status).to.equal('n/a');
  });

  describe('cli', () => {
    let dir;
    beforeAll(() => {
      dir = fs.mkdtempSync(path.join(os.tmpdir(), 'bench-compare-'));
    });
    afterAll(() => {
      fs.rmSync(dir, { recursive: true, force: true });
    });

    const run = (args) => spawnSync(process.execPath, [COMPARE, ...args], { encoding: 'utf8' });

    it('exits 0 with slower cases', () => {
      const base = path.join(dir, 'base.json');
      const head = path.join(dir, 'head.json');
      fs.writeFileSync(base, JSON.stringify(result({ a: ok([100]) })));
      fs.writeFileSync(head, JSON.stringify(result({ a: ok([200]) })));
      const res = run(['--base', base, '--head', head]);
      expect(res.status).to.equal(0);
      expect(res.stdout).to.include('| case | base ms | head ms | Δ% | status |');
      expect(res.stdout).to.include('slower');
      expect(res.stdout).to.include('::warning::');
    });

    it('ignores the -- separator that pnpm forwards', () => {
      const base = path.join(dir, 'sep-base.json');
      const head = path.join(dir, 'sep-head.json');
      fs.writeFileSync(base, JSON.stringify(result({ a: ok([100]) })));
      fs.writeFileSync(head, JSON.stringify(result({ a: ok([100]) })));
      const res = run(['--', '--base', base, '--head', head]);
      expect(res.status, res.stderr).to.equal(0);
      expect(res.stdout).to.include('| a |');
    });

    it('exits 2 on invalid arguments', () => {
      expect(run([]).status).to.equal(2);
      expect(run(['--base', 'a.json']).status).to.equal(2);
    });
  });
});

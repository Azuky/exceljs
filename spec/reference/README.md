# Reference workbooks

Committed references that freeze exceljs's current behavior. They are regression nets, not a statement that the
output is correct: a pinned bug stays pinned until someone fixes it on purpose.

## The nets

| Net | What it checks | References |
| --- | --- | --- |
| Scenarios | Each scenario (`spec/reference/scenarios`) is written by every writer it declares (`memory`, `stream`, `stream-inline`). The unpacked XLSX parts must equal the references (after normalization), and the file read back by the in-memory and streaming readers must give the same models. | `expected/scenarios/<scenario>/<writer>/parts/**`, `model.memory.json`, `model.stream.json` |
| CSV | Each `csvCases` entry is written to CSV and read back; the read-only CSV inputs are read. | `expected/csv/<case>/out.csv`, `model.json` |
| Fixtures | Real-world files in `spec/integration/data` (`FIXTURE_FILES`) are read by both readers; the models must equal the references. | `expected/fixtures/**` |
| API surface | The runtime public API (classes, members, enums) must equal the snapshot. | `expected/api-surface.json` |

Specs: `spec/integration/reference/*.spec.js` (the nets), `spec/unit/reference/*.spec.js` (the helpers in
`spec/reference/lib`). Run them with `pnpm vitest run --project integration spec/integration/reference`.

Fixed conventions that are not normalizations:

- Workbooks created for reading get `created` and `modified` = `FIXED_DATE` before load (the constructor defaults to
  `now()`; a real `core.xml` overwrites it).
- The sheet-protection scenario passes a fixed salt and hash to `ws.protect` (owner decision).
- `test-issue-1842.xlsx` is read in memory with `ignoreNodes: ['dataValidations']` because the in-memory reader never
  finishes on it (owner decision, see `FIXTURE_LOAD_OPTIONS`).
- The timezone is pinned to UTC (dates are rendered in local time).

## Regenerate

```sh
pnpm run reference:update                    # everything
pnpm run reference:update -- --only csv      # scenarios | csv | fixtures | api
```

Node 24 only (`.nvmrc`); the script refuses other majors. Regenerate only after a deliberate change to the output or
the read model, and review the diff: it is part of the PR. A reference that changes without a deliberate reason is a
regression, not something to regenerate.

## Known-bug rule

References freeze today's output, bugs included. When you fix a bug that a reference pins, regenerate the affected
references in the same change, so the diff shows exactly what the fix changed. See also `spec/KNOWN-BUGS.md`.

## No new normalizations

Output is compared byte for byte except for these owner-approved rules, all in `spec/reference/lib/normalize.js`:

1. `docProps/core.xml` created/modified timestamps: the writer stamps the current time.
2. cf ext rule ids in `xl/worksheets/*.xml` (`id="{GUID}"` attributes and `<x14:id>` text): random GUIDs, replaced by
   placeholders numbered by first appearance.
3. Model-level `x14Id` (scenario read-back models only, never CSV or fixture models): the same random GUIDs, numbered
   the same way.

Any new rule needs owner approval and goes in `normalize.js` with a one-line reason. Never normalize to make a flaky
test pass; fix the source of the difference instead.

## Size rule

A reference larger than 1 MiB is stored as `<name>.json.gz` (gzip level 9, no mtime, so it is deterministic); smaller
ones are plain `.json`. `writeRef` and `readRef` (`spec/reference/lib/expected.js`) handle both; exactly one of the
two must exist.

## Performance net

`benchmark.js` covers all read/write paths (`scripts/benchmark/cases.js`).

```sh
pnpm run benchmark -- --runs 3 --json /tmp/head.json            # this checkout
node --expose-gc benchmark.js --lib <other-checkout>/lib/exceljs.nodejs.js --runs 3 --json /tmp/base.json
pnpm run benchmark:compare -- --base /tmp/base.json --head /tmp/head.json   # markdown table, --margin 0.10
```

In CI the pull-request job runs base and head alternately twice and posts the table; slowdowns are warnings, never
failures.

## Manual check

```sh
pnpm run reference:export -- --out <empty-dir>
```

Writes the raw (not normalized) output of every scenario and writer as `<scenario>.<writer>.xlsx`, and every CSV case
as `<case>.csv`, to open by hand in Excel or LibreOffice. The directory must be empty or new.

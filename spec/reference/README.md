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
`spec/reference/lib`). The specs and scripts load the lib from `build/lib/` (a per-file build of `lib/`, built by the vitest globalSetup or
`pnpm run build:lib`). Run them with `pnpm vitest run --project integration spec/integration/reference`.

Fixed conventions that are not normalizations:

- Workbooks created for reading get `created` and `modified` = `FIXED_DATE` before load (the constructor defaults to
  `now()`; a real `core.xml` overwrites it).
- The sheet-protection scenario passes a fixed salt and hash to `ws.protect` (owner decision).
- `test-issue-1842.xlsx` is read in memory with `ignoreNodes: ['dataValidations']` because the in-memory reader never
  finishes on it (owner decision, see `FIXTURE_LOAD_OPTIONS`).
- Scenario workbooks are written with two distinct fixed dates (`created` = `FIXED_DATE`, `modified` =
  `FIXED_MODIFIED`), so `docProps/core.xml` is compared byte for byte and a created/modified swap is caught.
- The timezone is pinned to UTC (dates are rendered in local time).

A reference with no registered source fails its own test: a directory under `expected/scenarios/<scenario>/<writer>`
for an unregistered scenario/writer, `expected/csv/<case>` for an unknown case, or a file under `expected/fixtures`
for a name outside `FIXTURE_FILES`. Removing a scenario, case or fixture means regenerating (the script wipes and
rewrites each subtree).

## Internal API warnings

Changes to `_`-prefixed members and rename-map targets (internal) never fail the API net; `compareApiSurface` returns them as `warnings`.
`internal api surface (warnings only)` in `spec/integration/reference/api-surface.spec.js` prints them with
`console.warn` and reports itself as skipped when there are any (the default reporter prints the `stderr | ...` block;
the agent/dot reporters hide console output, so use `--reporter=default` or `--reporter=verbose`). No warnings means a
plain pass.

Triage them in Stage 4 (the rewrite) like this:

- Warnings that are only renamed or moved private members are expected: regenerate the api net
  (`pnpm run reference:update -- --only api`) once the rewrite is done.
- Arity (`fn.length`) is part of the public section: a TypeScript default parameter (`fn(a, b = 1)`) lowers
  `fn.length`, so a faithful port can show `changed: Class.method (method(2) -> method(1))`. Check the behaviour, then
  accept it by regenerating.
- Incidental reachable classes (xforms, `StreamBuf`, ...) appear in the public `classes` section because the walk
  reaches them from the roots; they are not documented API. If the rewrite removes or renames one, decide whether it is
  reachable by users before treating it as a break.
- Nested exports are recorded by dotted path (`export stream.xlsx.WorkbookReader`), so a removed or added nested export
  is reported on its own line.
- Check that no rename-map `to` names an existing public member (the walk would then classify that public member as
  internal).

## Rename map

`spec/reference/renames.json` is the committed list of Stage 4 member renames, so the API net can tell a renamed
private member from a new public one. Without it, `_rows` becoming `rows` would look like a new public member.
Each entry:

```json
{ "class": "Worksheet", "section": "instance", "from": "_rows", "to": "rows", "visibility": "private" }
```

- `section` is `members`, `statics` or `instance`; `visibility` is `private`, `protected` or `internal`.
- `to` is the new name, or `null` when the member is removed.
- `from` is removed from the reference (public or internal) before diffing; a non-null `to` is classified as
  internal, so the change only warns (a rename with an unchanged descriptor reports nothing). An entry whose `from`
  is not in the reference is an error, unless the reference already reflects it (`to` is `null` or already internal).
- Every Stage 4 rename gets an entry in the same commit as the rename.
- The API net may be regenerated in Stage 4: `generate.js` applies the map, so renamed members stay under
  `internal`. Entries stay in `renames.json` (they are the changelog list).
- A renamed base-class member needs one entry per class the walk records it under.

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

1. cf ext rule ids in `xl/worksheets/*.xml` (`id="{GUID}"` attributes and `<x14:id>` text): random GUIDs, replaced by
   placeholders numbered by first appearance.
2. Model-level `x14Id` (scenario read-back models only, never CSV or fixture models): the same random GUIDs, numbered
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
node --expose-gc benchmark.js --lib <other-checkout>/build/lib/exceljs.nodejs.js --runs 3 --json /tmp/base.json
# (run `pnpm run build:lib` in <other-checkout> first)
# a pre-Stage-4 checkout has no build config: use <other-checkout>/lib/exceljs.nodejs.js
pnpm run benchmark:compare -- --base /tmp/base.json --head /tmp/head.json   # markdown table, --margin 0.10
```

In CI the pull-request job runs base and head alternately twice and posts the table; slowdowns are warnings, never
failures: the CI benchmark job is also `continue-on-error`, so an infrastructure problem never turns the run red.
`memory-read` and `csv-read` build their inputs with the lib under test, so a write-side change also moves them; this
is intentional (changing it would change what is measured).

## Manual check

```sh
pnpm run reference:export -- --out <empty-dir>
```

Writes the raw (not normalized) output of every scenario and writer as `<scenario>.<writer>.xlsx`, and every CSV case
as `<case>.csv`, to open by hand in Excel or LibreOffice. The directory must be empty or new.

# Contract Layout Acceptance

This task adds `docx/contracts`, a deterministic contract layout path for sheets with legal pagination rules.

## Behaviour

- Eight acceptance sheets, each with 41 price-table rows and 26 to 40 clauses, stay within 8 pages.
- Each price-table continuation starts with the column headers. The planner writes one table part per page.
- Every table row is written with `w:cantSplit`; the planner never places a row across a page boundary.
- The signature block is kept with a body note on the final page.
- Footer `PAGE` and `NUMPAGES` fields are written dirty. Their archived total is the exact planned page count.
- Comfortable, tight, compact and minimum profiles change margins, paragraph spacing, table padding and font size only.
  Body and signature leading remains 18 points in every profile.
- When a sheet cannot fit, `renderContract` returns `problems` instead of silently returning a non-compliant result.

## Files

- `src/contracts/contract-layout.ts`: planner, DOCX builder, page-number estimator, stored ZIP packer and package audit.
- `src/contracts/index.ts`: optional `docx/contracts` entry.
- `test/contract-layout.spec.ts`: eight-sheet acceptance tests, checked against `docx/layout` and the packed XML.
- `task/contract-layout/fixtures.mjs`: the eight deterministic contract shapes used by tests and the benchmark.
- `task/contract-layout/bench.mjs`: one fresh Node process per sheet, measuring render, pack, peak RSS and audit.
- `docs/usage/contract-layout.md`: public usage.

## Commands

```sh
npm run test:contracts
npm run bench:contracts
```

`npm run bench:contracts` builds the package first and writes `artifacts/contract-layout-benchmark.json`.

## Verified result

The acceptance run has 7 passing tests. It checks:

- all eight sheets at 5 to 7 pages
- actual `docx/layout` page count equal to the planned count
- column headers on every table page
- every row carrying `w:cantSplit`
- signature and body text on the last page
- footer total equal to the planned count
- 18-point leading present and 16-point leading absent
- deterministic repeated plans and input validation

The benchmark runs each sheet in its own Node process. The recorded result is:

- 8/8 sheets at 5 to 7 pages
- maximum render plus pack time: 64.5 ms
- maximum peak RSS: 84.3 MiB
- all eight table and footer audits valid

The ZIP entries are stored rather than DEFLATE-compressed. A contract is about 200 KB instead of 15 KB, but the stored
form removes a multi-megabyte compression copy and keeps the resident-memory cap.

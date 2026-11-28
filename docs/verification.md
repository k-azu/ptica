# Verification

Run `pnpm verify --list` from the repository root to see each suite, the observation it makes, and the command behind it. `pnpm verify` (or `pnpm verify ci`) runs the same four suites that CI distributes across runners. `pnpm verify sdk` is the starting point for an SDK change. The package and browser runners still accept individual tests for development.

## Choosing evidence

| Question | Reference and acceptance condition | Scope of the result |
| --- | --- | --- |
| Can a host embed Ptica and keep user and agent edits? | An empty project installs the packed public SDK. It accepts a proposal alongside a human edit, undoes the proposal, and reopens the exported text. Package tests exercise conflicts, extension registration, diagnostics and deterministic archives. | Public API behavior, observable document state and serialization. |
| Does the interaction work in a host? | Chromium checks selection, input, IME events, clipboard and document state. The VS Code extension runs in VS Code and checks persisted files, MCP, undo and reopening. | Host integration. Wall-clock measurements depend on the machine. |
| Is the exported package structurally valid? | Microsoft's Open XML SDK validates OOXML packages and embedded chart workbooks. The validator also checks cross-part invariants for master/layout IDs and theme ownership. The host suites validate files produced in the current invocation. | Schema and package relationships for the specified Office version. |
| Does a supported import keep its meaning? | For pinned decks, source XML supplies text and structure, source media supplies image bytes, and fixture expectations specify allowed approximations. Tests inspect native slide XML after editing and re-export. | Selected content and diagnostics, with explicit fixtures for the supported cases. |
| Has the importer silently changed? | A separate corpus compares Ptica's current document digest, result, counts and diagnostic frequencies with a reviewed previous import. Investigate a difference against the original before updating the snapshot. | Version-to-version regression detection. An error shared by both versions can pass. |
| Does printing preserve the browser view? | The print suite compares Chromium screenshots with Chromium's own PDF, including slide and element regions. | Screen-to-print consistency. Both paths share Ptica's layout. |
| Will a recipient see comparable slides and be able to edit them? | Desktop PowerPoint opens the exact exported PPTX. Its direct PNGs supply appearance, and its PDF supplies text positions. The native editing cases change body text, a table cell and a value in an embedded bar-chart workbook. They check the saved and reopened values, including the chart series in Office and Ptica. | Rendering for the measured decks, fonts and Office version, and real editing for the tested objects. The workbook edit covers a two-series bar chart. |
| How well do published presentations render after import? | Select a PPTX from the public catalog. Compare Ptica with desktop PowerPoint opening that original, or compare visible slides with an optional publisher PDF after checking its digest, producer and page mapping. Both routes record font substitutions and slide-level differences. | Screen rendering against the tested PowerPoint version, or print layout against that publisher's edition. |

## Running compatibility checks

- `pnpm import-pptx-check --list` lists the public PPTX catalog with IDs, tiers and available references. The tier controls when a deck runs. Optional import expectations and publisher references control what can be checked. Register each edition once in [external.json](../tests/import-pptx/fixtures/external.json) with its source, license, slide count and SHA-256. The SDK sample files are locally downloaded from an MIT-licensed repository; redistribution of individual embedded assets has not been established. Add a publisher PDF only when its edition and page mapping can be verified.
- `pnpm verify imports --fetch` runs the required external import checks before release. Ordinary CI uses generated inputs offline. Use `pnpm import-pptx-check --tier all`, `--tier optional` or `--id digital-workshop` for wider or targeted investigation. Append `--fetch` to download missing files. Both import and rendering use the same hash-verified originals in `out/import-pptx/external/`.
- All selected decks must retain the slide count, every nonempty ordinary paragraph in native shapes and table cells on its own slide, including repeated paragraphs, and the imported document and assets after saving. Paragraphs containing dynamic fields are excluded from this shared text check. The three Open XML SDK examples additionally compare all supported body text and media against the source, check exact diagnostics, edit and undo/redo, and inspect re-exported OOXML. A passing import does not establish visual fidelity.
- `pnpm import-pptx-check --id powerpoint-text --compare desktop` imports the original for the browser and opens the same original in desktop PowerPoint for PNG and PDF references, including hidden slides. It requires PowerPoint on Windows or WSL. Use `--compare pdf` for the publisher’s visible pages when a reference exists. Results are under `out/import-pptx/results/<comparison>/<id>/`.
- `pnpm verify corpus --fetch` checks the pinned Open XML SDK collection against reviewed historical outcomes, including intentional rejections. `pnpm verify scale` runs the larger generated decks offline to check behavior as content is repeated.
- `pnpm verify desktop` runs the native editing case and the direct rendering comparisons on Windows or WSL with desktop PowerPoint, Excel and the reference fonts. The comparison records a report for each deck under `out/visual-desktop/`. A required comparison with an unresolved active font is reported as `font-substitution`, even when the measured pixels match. The report retains the raw `visualMatch`. Use the slide and element results to locate differences in pixels, line breaks, positions, and spacing.
- `pnpm verify publications --fetch` checks publisher-provided pairs and writes results under `out/import-pptx/results/pdf/`. Active font substitutions can prevent a pass. The result records how far each pair got.
- For a published compatibility claim, record the suite, covered feature, input, reference, environment and remaining differences. A passing CI run alone supplies no fresh desktop result. A missing reference is unverified. PowerPoint UI repair warnings and unrestricted compatibility across Office versions need separate evidence.

## Reducing a failure from a public deck

Record the catalog ID, slide, failing stage and observable difference. Inspect the original XML or desktop reference to identify a condition that changes the result. Rebuild just that condition with invented text and assets. Keep a passing control that changes only the suspected trigger, with an independent expected value. Put that test beside the importer or renderer that owns the behavior and rerun the original deck after a fix. Keep unresolved pixel differences or missing fonts in the local comparison report.

The import matrix crosses shared and distinct images with the presence of a table on two slides. Dedicated examples exercise four inheritance variants, two layout slides and six group-text variants. Table-style tests check header, band and last-row precedence. Large repetitions belong in the scale suite. Add a combination when it distinguishes a failure these examples cannot detect.

## Where a new check belongs

Keep document invariants and operation behavior in the package that owns them. Choose a shared test in `tests/` for an installed package, a cross-package workflow, a host or an external reference. Use the browser registry to attach a focused interaction to the existing Playwright suite. Add a suite or step in `tools/testing-policy.ts` when a new claim requires a different reference or execution environment. Keep private inputs, local reports and screenshots in the ignored output tree.

## Tool responsibilities

| Files under `tools/` | Why they exist |
| --- | --- |
| `gen-schema.ts`, `schema-check-code.ts`, `public-api.ts`, `public-api.json`, `gen-presets.ts`, `data/` | Generate schema checks and DrawingML preset geometry. Record the exported API and its types so a contract change appears in review. Generation tests catch stale outputs. |
| `package-contents.ts`, `build-vscode.ts` | Inspect the published surface of every tarball and install the consumer fixture. Build the reference extension and its bundled assets for host verification. |
| `dependency-policy.ts`, `repository-policy.ts`, `check-licenses.ts`, `licenses/` | Check declared dependencies and package boundaries, look for specific private-path patterns, and check dependency licenses and notices. A pattern scan still requires human review of newly tracked material. |
| `ooxml-validate/` | Restore the pinned .NET validator and use Microsoft's SDK to open and validate real files, including embedded workbooks. Used by both package tests and host exports. |
| `test-groups.ts`, `testing-policy.ts`, `guard-run.ts`, `hang-guard.cjs`, `timing-budget.ts` | Discover unit and integration tests, connect each suite to its reference, bound child processes, and record machine-dependent timing separately from functional assertions in CI. |
| `harness/` | Run developer checks from edit, stop, commit and push hooks. The full-check runner coordinates environment checks, lint, types, tests and licenses, and keeps logs for diagnosing a failing step. |
| `doctor.ts`, `tsconfig.json` | Diagnose toolchain prerequisites and type-check the tools and cross-package tests. |

Tests in [tests/tools/](../tests/tools/) exercise the infrastructure in the corresponding row. For instance, a validator setup test checks restoration of the validator. Running it against an actual export supplies the structural evidence.

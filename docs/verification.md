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
| How well do real published presentations import? | The paired-input suite checks both source digests, PDF producer, page count and hidden-slide mapping. It compares the imported visible slides to the publisher's PDF and records diagnostics and font substitution. | Import and print fidelity for these editions. The publisher's PDF and a live PowerPoint slide export are distinct references. |

## Running compatibility checks

- `pnpm verify imports --fetch` prepares the pinned importer inputs and checks them. Omit `--fetch` to use the verified local copies.
- `pnpm verify desktop` runs the native editing case and the direct rendering comparisons on Windows or WSL with desktop PowerPoint, Excel and the reference fonts. The comparison records a report for each deck under `out/visual-desktop/`. A required comparison with an unresolved active font is reported as `font-substitution`, even when the measured pixels match. The report retains the raw `visualMatch`. Use the slide and element results to locate differences in pixels, line breaks, positions, and spacing.
- `pnpm verify publications --fetch` checks publisher-provided pairs and writes results under `out/public-pairs/current/`. Active font substitutions can prevent a pass. The result records how far each pair got.
- For a published compatibility claim, record the suite, covered feature, input, reference, environment and remaining differences. A passing CI run alone supplies no fresh desktop result. A missing reference is unverified. PowerPoint UI repair warnings and unrestricted compatibility across Office versions need separate evidence.

## Where a new check belongs

Keep document invariants and operation behavior in the package that owns them. Choose a shared test in `tests/` for an installed package, a cross-package workflow, a host or an external reference. Use the browser registry to attach a focused interaction to the existing Playwright suite. Add a suite or step in `tools/testing-policy.ts` when a new claim requires a different reference or execution environment. Keep private inputs, local reports and screenshots in the ignored output tree.

`tools/` provides build and generation utilities, package and repository policy, the Open XML SDK adapter, and test execution infrastructure. A passing hook, environment check or schema generator establishes a prerequisite. The executable suite catalog identifies the check that supplies product evidence.

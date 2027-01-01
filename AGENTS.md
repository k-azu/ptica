# Contributing to Ptica

Ptica is an embeddable slide editing SDK. Humans and agents edit the same document through operations. The reference applications exercise the SDK through its public interfaces.

## Source of truth

- Keep document types, serialization, and public APIs in code. Capture expected behavior in executable tests. Add a regression test with each bug fix.
- Write contributor guidance, public API documentation, errors, diagnostics, tool output and MCP text (tool descriptions, parameter documentation, help and errors) in English. Preserve user-supplied text in its original language.
- The reference editor UI (`editor-ui`, `canvas` and the reference apps) and default document content, such as layout names and `ja-JP` text, are in Japanese for now. Keep UI wording in those layers instead of building it into errors and diagnostics.
- Write new comments and test names in English. Many existing ones are still in Japanese. When you change one, translate it instead of mixing languages.
- Keep the core independent of the DOM and Node.js. Preserve package boundaries and test the public entry points used by consumers.
- Edit documents through operations on the editor. Add new operations to the randomized undo and redo tests.
- Store resolved values in the document. Use the integer units of OOXML, such as EMU for lengths, 1/100 pt for font sizes, 1/60000 degree for angles and 1/1000 percent for percentages. Follow PowerPoint's meaning for each value. Change a rendering approximation only when a comparison with a reference supports it.
- Keep PPTX output deterministic. Write XML elements in the order the Office Open XML schema (XSD) requires, and report unsupported features through diagnostics.
- Treat document format names, schema versions, extension IDs and identifiers written into documents or PPTX as contracts. When a change breaks stored documents, increase `SCHEMA_VERSION` or `TEMPLATE_SET_VERSION`. Before 1.0, converting older documents is optional. Extend `migrateDeck` when a conversion is practical, and say in the pull request when older documents stop opening.
- Regenerate the schema and public API snapshots when their contracts change. Review the resulting diffs alongside the implementation.

## Verification

Use the tool versions in `mise.toml`. Set up each worktree with the steps in [Set up a worktree](tools/README.md#set-up-a-worktree). They install the tools and dependencies, build the Open XML validator and enable the Git hooks that check staged files before a commit and run `pnpm check:push` before a push.

When changing repository tools, follow the [tool contribution guidelines](tools/AGENTS.md).

Start with a failure a host or document author could observe. Choose the reference that can detect it. See [Verification](docs/verification.md) for evidence, prerequisites and acceptance criteria.

Run `pnpm verify --list` to inspect the executable catalog in `tools/testing-policy.ts`. CI and local validation use the same named suites. The [verification guide](docs/verification.md#when-each-check-runs) lists what runs after an edit, at the end of an agent's turn, on commit, on push and in CI.

Coding agents leave routine verification to those hooks and CI. Do not run tests, type checks, lint or a named suite just to confirm a change. Run a check yourself only when you can name what its result decides:

- You need to reproduce a bug, find its cause, or see a new regression test fail without the fix.
- A hook or CI reported a failure, and you need its details or want to check the repair.
- You have to regenerate or review a snapshot or recorded result that the change is meant to alter.
- The change needs evidence that neither the hooks nor CI produce, such as a comparison with desktop PowerPoint.
- The user asks for it.

Run the narrowest check that answers the question, usually one test file or one browser check, and do not repeat a check that passed on the same content. Still write the tests that a change needs. When you report the work, say what ran and what is left to CI.

Keep each test well within its timeout, since concurrent checks can slow tests several times. A full check lists tests that use more than a fifth of their timeout. Make such a test faster, or, when its work is inherently heavy, give it an explicit timeout with a comment that explains why. Report desktop editing, desktop rendering, published PDF comparisons and importer regressions separately.

Use synthetic or redistributable test fixtures and retain their provenance. Keep private source documents, evaluation transcripts, machine-specific paths, personal configuration, and local build outputs outside version control.

Depend only on packages whose licenses `tools/check-licenses.ts` allows: MIT, BSD-2-Clause, BSD-3-Clause, Apache-2.0, ISC and 0BSD. Record any exception there with its reason. Do not depend on GPL, AGPL or commercial libraries, and do not copy code from AGPL projects, even as a reference. Ship the upstream license and notice files with any package that contains vendored code or derived data.

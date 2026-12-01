# Contributing to Ptica

Ptica is an embeddable slide editing SDK. Humans and agents edit the same document through operations. The reference applications exercise the SDK through its public interfaces.

## Source of truth

- Keep document types, serialization, and public APIs in code. Capture expected behavior in executable tests. Add a regression test with each bug fix.
- Write contributor guidance, public API documentation, errors, diagnostics, tool output and MCP text (tool descriptions, parameter documentation, help and errors) in English. Preserve user-supplied text in its original language.
- The reference editor UI (`editor-ui`, `canvas` and the reference apps) and default document content, such as layout names and `ja-JP` text, are in Japanese for now. Keep UI wording in those layers instead of building it into errors and diagnostics.
- Write new comments and test names in English. Many existing ones are still in Japanese. When you change one, translate it instead of mixing languages.
- Keep the core independent of the DOM and Node.js. Preserve package boundaries and test the public entry points used by consumers.
- Edit documents through operations on the editor. Cover new operations in undo and redo tests. Keep PPTX output deterministic and report unsupported features through diagnostics.
- Regenerate the schema and public API snapshots when their contracts change. Review the resulting diffs alongside the implementation.

## Verification

Use the tool versions in `mise.toml`. Install dependencies with `mise exec -- pnpm install --frozen-lockfile`.

When changing repository tools, follow the [tool contribution guidelines](tools/AGENTS.md).

Start with a failure a host or document author could observe. Choose the reference that can detect it. See [Verification](docs/verification.md) for evidence, prerequisites and acceptance criteria.

Run `pnpm verify --list` to inspect the executable catalog in `tools/testing-policy.ts`. CI and local validation use the same named suites. Use `pnpm test:unit` for fast feedback and `pnpm check` before pushing. Report desktop editing, desktop rendering, published PDF comparisons and importer regressions separately.

Use synthetic or redistributable test fixtures and retain their provenance. Keep private source documents, evaluation transcripts, machine-specific paths, personal configuration, and local build outputs outside version control. Check new dependencies for compatibility with the project's permissive licensing policy.

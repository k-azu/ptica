# Contributing to Ptica

Ptica is an embeddable slide editing SDK. Humans and agents edit the same document through operations. The reference applications exercise the SDK through its public interfaces.

## Source of truth

- Keep document types, serialization, and public APIs in code. Capture expected behavior in executable tests. Add a regression test with each bug fix.
- Write contributor guidance, code comments, and developer-facing diagnostics in English. Use English for MCP tool descriptions, parameter documentation, help, and errors. Preserve user-supplied text in its original language.
- Keep the core independent of the DOM and Node.js. Preserve package boundaries and test the public entry points used by consumers.
- Edit documents through operations on the editor. Cover new operations in undo and redo tests. Keep PPTX output deterministic and report unsupported features through diagnostics.
- Regenerate the schema and public API snapshots when their contracts change. Review the resulting diffs alongside the implementation.

## Verification

Use the tool versions in `mise.toml`. Install dependencies with `mise exec -- pnpm install --frozen-lockfile`. The root `package.json` defines the available build and verification commands. Run the checks for the affected packages during development and the full check before pushing.

Use synthetic or redistributable test fixtures and retain their provenance. Keep private source documents, evaluation transcripts, machine-specific paths, personal configuration, and local build outputs outside version control. Check new dependencies for compatibility with the project's permissive licensing policy.

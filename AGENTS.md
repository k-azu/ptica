# Contributing to Ptica

Ptica is an embeddable slide editing SDK. Humans and agents edit the same document through operations. The reference applications exercise the SDK through its public interfaces.

## Source of truth

- Keep document types, serialization, and public APIs in code. Capture expected behavior in executable tests. Add a regression test with each bug fix.
- Write contributor guidance, code comments, and developer-facing diagnostics in English. Use English for MCP tool descriptions, parameter documentation, help, and errors. Preserve user-supplied text in its original language.
- Keep the core independent of the DOM and Node.js. Preserve package boundaries and test the public entry points used by consumers.
- Edit documents through operations on the editor. Cover new operations in undo and redo tests. Keep PPTX output deterministic and report unsupported features through diagnostics.
- Regenerate the schema and public API snapshots when their contracts change. Review the resulting diffs alongside the implementation.

## Verification

Use the tool versions in `mise.toml`. Install dependencies with `mise exec -- pnpm install --frozen-lockfile`. Use `pnpm test:unit` for individual operations and `pnpm check` before pushing. CI also exercises packed packages and the reference hosts.

| Change | Evidence to keep |
| --- | --- |
| Document model, human edits, and agent proposals | Exercise the same editor operations headlessly. Verify conflict reporting, non-conflicting edits, undo/redo, and persistence of content and images. |
| Public SDK and extensions | Exercise a minimal host with an optional extension. Verify public types and package boundaries. `pnpm package-check` packs the packages and runs the installed SDK outside the workspace. |
| PPTX import and export | Compare supported content and diagnostics, deterministic output, and native structures using the Open XML SDK. Chromium covers editing an imported deck and recovering from a failed or cancelled import. |
| Canvas, VS Code, and MCP | Use a real host for input, focus, document discovery, save/reopen, and proposal review. Keep calculations and editor semantics in unit or headless integration tests. |
| Rendering fidelity and performance | CI compares the screen and PDF paths. Use `pnpm test:powerpoint` with desktop PowerPoint and reference fonts for Office rendering changes. Use the pinned public corpus for importer comparisons and a specified benchmark environment for elapsed-time claims. |

`tools/browser/registry.ts` selects Chromium cases. `tools/testing-policy.ts` distinguishes CI checks from checks that require reference data or a specific environment. The public importer corpus can be prepared with `pnpm import-pptx-prepare --fetch --inheritance --layout`. Use `pnpm import-pptx-convert-check --local-source <directory>` to include the separately archived historical samples.

Use synthetic or redistributable test fixtures and retain their provenance. Keep private source documents, evaluation transcripts, machine-specific paths, personal configuration, and local build outputs outside version control. Check new dependencies for compatibility with the project's permissive licensing policy.

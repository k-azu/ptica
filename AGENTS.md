# Contributing to Ptica

Ptica is an embeddable slide editing SDK. Humans and agents edit the same document through operations. The reference applications exercise the SDK through its public interfaces.

## Source of truth

- Keep document types, serialization, and public APIs in code. Capture expected behavior in executable tests. Add a regression test with each bug fix.
- Write contributor guidance, code comments, and developer-facing diagnostics in English. Use English for MCP tool descriptions, parameter documentation, help, and errors. Preserve user-supplied text in its original language.
- Keep the core independent of the DOM and Node.js. Preserve package boundaries and test the public entry points used by consumers.
- Edit documents through operations on the editor. Cover new operations in undo and redo tests. Keep PPTX output deterministic and report unsupported features through diagnostics.
- Regenerate the schema and public API snapshots when their contracts change. Review the resulting diffs alongside the implementation.

## Verification

Use the tool versions in `mise.toml`. Install dependencies with `mise exec -- pnpm install --frozen-lockfile`.

Start with a failure a host or document author could observe. Cover it in the owning package when possible. Put checks that need several packages, an installed consumer, a browser, or a reference deck in `tests/`. Add a standalone tool when reproducing the failure needs a separate executable or environment.

| What must work | How to verify it |
| --- | --- |
| A host can install Ptica and edit slides without a browser. | `pnpm package-check` inspects every tarball, installs the SDK in an empty project, and exercises a human edit, a proposal, undo/redo, and editable PowerPoint text. |
| Human and agent edits preserve other changes. Documents reopen with their content and images. | `pnpm check` runs the package and cross-package tests, including conflicts, extensions, native PPTX structures, unsupported-feature diagnostics, and deterministic archives. It also checks types, package boundaries, and licenses. |
| An embedded canvas handles real input, clipboard, IME composition, and focus. A reference host can save and reopen an edit. | `pnpm browser-check` runs the Chromium cases. `pnpm vscode:check` exercises the VS Code host and MCP. CI also builds the VSIX and checks screen/PDF rendering. |
| Supported Office features survive exchange with other applications. | `pnpm import-pptx-check --fetch` checks the pinned synthetic and public decks, their source inventories, editing, and re-export. Subsequent runs reuse verified downloads. Use `pnpm test:powerpoint` on a machine with desktop PowerPoint and reference fonts to compare Office rendering. |

Run `pnpm test:unit` for the fast package and tooling tests. Run `pnpm check` before pushing. CI selects executable checks in `.github/workflows/ci.yml`. The additional importer corpus and paired PPTX/PDF comparisons use their pinned reference data.

Use synthetic or redistributable test fixtures and retain their provenance. Keep private source documents, evaluation transcripts, machine-specific paths, personal configuration, and local build outputs outside version control. Check new dependencies for compatibility with the project's permissive licensing policy.

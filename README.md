# Ptica

Ptica is a TypeScript SDK in development for building slide editors. It represents each presentation as a structured document. Edits made on the canvas and changes proposed by an AI assistant use the same operations.

## Goals

- **Let people and AI assistants edit the same deck.** If an assistant suggests a new title while someone edits the body, accepting the suggestion should preserve both edits. Undoing it should restore only the previous title. If the edits conflict, the editor should surface the conflict for review.
- **Make the editor easy to embed.** A web app should be able to add a canvas and supply its own controls. A service should be able to apply edits, accept or reject proposals, and read and write `.ptica` and PPTX files without a browser. Measuring text, which fits the height of a text box to its text, and rendering slides need a browser. Without one, text boxes keep the height they were given, AI layout commands need explicit heights, and slides with a flow layout cannot be reflowed. A custom element that PowerPoint cannot show natively, such as a Vega-Lite chart, exports to PPTX only with an image of it that the document already stores. The host application decides where to store documents and whether to connect an AI assistant.
- **Let applications define their own slide elements.** A reporting app could define a metric card whose label and value can be edited separately, while the card moves and resizes as a single element. The extension specifies how to render and export the card.
- **Keep presentations editable after export.** In a PPTX file, text should remain text, shapes should remain shapes, and supported charts should retain their data so the recipient can keep working in PowerPoint.

## Non-goals

- **A standalone presentation app.** The playground and reference integrations are places to test the SDK and show how to build with it.
- **A hosted AI slide generator.** Model selection, prompting, and the workflow for reviewing suggestions belong to the host application.
- **Lossless round-tripping of every PPTX feature.** Ptica aims for faithful handling of the features it supports and clear diagnostics when it has to approximate or omit content.

## Updating proposal handlers

When rebasing a proposal, `Editor.propose` treats a whole element as one conflict target. Edits to different cells of one table or different parts of one text box now conflict. Children of a group remain separate targets. An insertion must stay between all surviving predecessors and successors. If a reorder makes this impossible, the proposal conflicts. Read the latest deck and submit a new proposal when a conflict occurs.

Handle overlapping text edits as `concurrent-edit` instead of the former `text-overlap` code. Each conflict now has a `target` such as `element:title`, `order:s1` for the elements of slide s1, or `order:` for the slide list. It is `null` if the target cannot be identified. The LLM tools include this field in edit conflicts and proposal status. Validation errors may omit it. Callers of the internal `rebase` helper should check both `errors` and `conflicts` on a failed result.

## PowerPoint compatibility

Exported text, table cells and supported charts can be edited in desktop PowerPoint. Slide appearance can vary with font availability. The desktop comparison also finds differences in text layout and rendering when the requested fonts are available. See the [verification guide](docs/verification.md) for the supported checks and comparison methods.

## Try Ptica locally

From a checkout with [mise](https://mise.jdx.dev/) installed, start the reference editor with these commands.

```sh
mise install
mise exec -- pnpm install --frozen-lockfile
mise exec -- pnpm playground
```

Open the URL printed by the server. The reference editor and the VS Code extension currently have a Japanese user interface. New documents default to Japanese text (`ja-JP`) with Aptos and Yu Gothic as theme fonts. The [Playground guide](apps/playground/README.md) shows how to load a sample deck. To embed the SDK, see the [standalone host example](tests/fixtures/packed-sdk.mjs). To mount the editor UI or the canvas alone, see the [UI host example](tests/fixtures/packed-ui.ts). For contributor setup and checks, see the [development guide](tools/README.md).

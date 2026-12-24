# KPI card extension

This example adds a KPI card, a custom element with a title, a value, a unit, and a background color. People edit the card in the format panel of the standard editor, and AI assistants edit it with the same command. The PPTX export turns the card into a colored rectangle and a text box that PowerPoint can edit. The extension also exports the cards of a document to JSON.

To write an extension of your own, follow [Write a Ptica extension](../../docs/extensions.md). This README maps the guide to the code of the KPI card.

## Entries and bundles

| Entry | Bundle | The host passes it to | It adds |
|---|---|---|---|
| `@ptica/example-kpi` | `kpiExtension` | `createSlideSdk` | The element definition, the update command, and the JSON export. It needs no DOM. |
| `@ptica/example-kpi/renderer` | `kpiRenderExtension` | `createRenderSdk` | The renderer that draws the card. |
| `@ptica/example-kpi/ui` | `kpiEditorExtension` | `createEditorSdk` | The format panel of the card. |

## Where each part is

- [`src/index.ts`](src/index.ts) defines the data schema `KpiData` and the element with `defineCustomElement`.
	- `create` builds a card from the same fields as `KpiData`. Every insertion uses it, so the extension has no insert command. Its `aspectRatio` gives the proportions of a card that an AI assistant or the canvas inserts, and its `defaultWidth` makes a card that the canvas inserts 260 pt wide.
	- `migrate` converts the data of version 0, which named the value `amount`, to version 1.
	- `toNative` converts the card to a group of a rectangle and a text box for the PPTX export.
	- `example.kpi.update` checks the card with `findCustomElement` before it writes the new data.
	- `kpiJsonExporter` is in `exporters`. Hosts list it in `sdk.exporters` and run it with `sdk.exportAs`.
- [`src/renderer.ts`](src/renderer.ts) draws the card as HTML. It scales its padding and font sizes from EMU with `ctx.scale`.
- [`src/ui.ts`](src/ui.ts) adds a UI extension with one section for the format panel. The section builds its fields with `PropertyFields`, and runs `example.kpi.update` when a field changes. The value field is required, so an empty value writes nothing.

The KPI card uses a UI extension because its controls belong in the format panel. The [text card](../example-text-card/README.md) uses a canvas plugin instead, because it reacts to a key on the canvas.

## Tests

- [`create.integration.test.ts`](src/create.integration.test.ts) checks that `create` builds the same card as `createKpi`, and that it rejects an invalid color.
- [`ui.integration.test.ts`](src/ui.integration.test.ts) edits the card in the format panel of the standard editor.
- [`workflow.integration.test.ts`](src/workflow.integration.test.ts) saves and reopens a document with a card, runs the command as an AI assistant does and undoes it, exports the PPTX, and validates it with the Open XML SDK.

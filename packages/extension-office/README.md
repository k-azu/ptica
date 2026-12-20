# Office extension

`@ptica/extension-office` lets Ptica edit the drawings of PowerPoint files: every preset shape for shapes and image crops, custom geometry, and gradient fills with all of their DrawingML options. It also bundles the chart and SmartArt extensions, so a host that opens PPTX files from PowerPoint passes this one extension. The stored document stays a basic deck. The extension keeps the Office properties in the deck's property extensions and resolves them into the Office document that editing and rendering use.

## Entries

| Entry | For | It holds |
|---|---|---|
| `@ptica/extension-office` | Applications | `officeExtension` for `createSlideSdk`: the Office model, the `office.setGeometry` and `office.setFill` commands, and the chart and SmartArt extensions. It needs no DOM. |
| `@ptica/extension-office/renderer` | Applications | `officeRenderExtension` for `createRenderSdk`. It adds the chart renderers and the SmartArt text. |
| `@ptica/extension-office/ui` | Applications | `officeEditorExtension` for `createEditorSdk`. It adds the standard UI for charts, SmartArt, freeform drawing, vertex editing, and the preset shapes. |
| `@ptica/extension-office/model` | Applications | The application API of `@ptica/core`, typed with the Office document. |
| `@ptica/extension-office/app-api` | Extensions | The extension API of `@ptica/core/app-api`, typed with the Office document. |
| `@ptica/extension-office/schema/deck.schema.json`, `@ptica/extension-office/schema/template-set.schema.json` | Applications | The JSON Schemas of the Office document and template set at the current schema version. |

[`tools/public-api.ts`](../../tools/public-api.ts) records who each entry is for.

## Why `./model` and `./app-api` repeat the names of core

The names of `@ptica/core` are typed with the basic document. Its `Deck`, `ShapeElement`, and `Fill` cannot hold a custom geometry or an Office gradient, and its `Editor` and `validateDeck` check documents against the basic model. `./model` exports the same names with the Office document types, and with functions that check against the Office model. An application that edits Office documents imports from one entry and gets the Office types everywhere.

The two lists stay equal on purpose. An application that moves between `@ptica/core` and `./model` finds the same names, plus the Office shape edits such as `createFreeform` and `setShapeAdjustments`. [A test](../../tests/tools/public-api.integration.test.ts) fails when `@ptica/core` exports a name that `./model` lacks. When you add a name to the application API of core, add it to [`src/model.ts`](src/model.ts) too. `./app-api` re-exports all of `@ptica/core/app-api` and replaces the same types, so it follows core without a second list.

# Text card extension

This example implements a slide element with named title and body text slots using the public Core and Canvas APIs. The package tests exercise editing and persistence. A minimal host loads it in the SDK canvas integration check. [Implementation](src) · [Browser check](../../tests/browser/sdk/sdk-canvas-check.ts)

Its `./ui` bundle, `textCardEditorExtension`, adds a canvas plugin instead of a UI extension: Alt+Shift+T on the canvas inserts a card. To choose between the two, and to write an extension of your own, see [Write a Ptica extension](../../docs/extensions.md).

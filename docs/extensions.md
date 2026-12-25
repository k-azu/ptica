# Write a Ptica extension

An extension adds a slide element that Ptica does not have. This guide builds `@acme/ptica-progress`, a package with one custom element: a progress bar with a label, a percentage, and a color. People and AI assistants insert and edit it, the canvas draws it, and the PPTX export turns it into shapes that PowerPoint can edit.

The [tests of this guide](../tests/extension-guide.integration.test.ts) type-check and run every TypeScript block below. For larger examples, see the [KPI card](../packages/example-kpi/README.md), the [text card](../packages/example-text-card/README.md), the [bar chart](../packages/extension-bar-chart/src) and the [Vega-Lite chart](../packages/extension-vega-lite/src).

## Split the package into three layers

A host registers an extension at one of three layers. Each layer is an entry point of the package that exports one bundle. Each bundle spreads the bundle of the layer before it and adds what its layer needs.

| Entry | Bundle | Type | The host passes it to | It adds |
|---|---|---|---|---|
| `.` | `progressExtension` | `SlideExtension` from `@ptica/sdk` | `createSlideSdk` from `@ptica/sdk` | The element definition, the commands, and PPTX import and export. It needs no DOM. |
| `./renderer` | `progressRenderExtension` | `RenderExtension` from `@ptica/sdk/render` | `createRenderSdk` from `@ptica/sdk/render` | The renderer that draws the element in a browser. |
| `./ui` | `progressEditorExtension` | `EditorExtension` from `@ptica/editor-ui` | `createEditorSdk` from `@ptica/editor-ui` | The parts of the standard editor and the plugins of the canvas. |

Do not import `./renderer` or `./ui` from the main entry, and do not import `./ui` from `./renderer`. A server that imports `@acme/ptica-progress` then loads no renderer and no editor code. Export only the bundles and the types that hosts need. Keep the renderer, the UI parts, and the plugins inside their bundles.

## Set up the package

The Ptica packages are not on npm yet. Before you run `pnpm install`, point your project at packed Ptica packages as [Install Ptica before it is published](#install-ptica-before-it-is-published) describes.

1. Create the package manifest. List the Ptica packages as peer dependencies, so that the host installs one copy of each. A second copy of `@ptica/core` breaks the registries that the SDK combines.

	```json
	{
	  "name": "@acme/ptica-progress",
	  "version": "0.1.0",
	  "type": "module",
	  "exports": {
	    ".": { "types": "./dist/index.d.ts", "default": "./dist/index.js" },
	    "./renderer": { "types": "./dist/renderer.d.ts", "default": "./dist/renderer.js" },
	    "./ui": { "types": "./dist/ui.d.ts", "default": "./dist/ui.js" }
	  },
	  "files": ["dist"],
	  "scripts": { "build": "tsc" },
	  "dependencies": { "typebox": "1.4.3" },
	  "peerDependencies": {
	    "@ptica/canvas": "0.0.0",
	    "@ptica/core": "0.0.0",
	    "@ptica/editor-ui": "0.0.0",
	    "@ptica/renderer": "0.0.0",
	    "@ptica/sdk": "0.0.0"
	  },
	  "peerDependenciesMeta": {
	    "@ptica/canvas": { "optional": true },
	    "@ptica/editor-ui": { "optional": true },
	    "@ptica/renderer": { "optional": true },
	    "@ptica/sdk": { "optional": true }
	  },
	  "devDependencies": {
	    "@ptica/canvas": "0.0.0",
	    "@ptica/core": "0.0.0",
	    "@ptica/editor-ui": "0.0.0",
	    "@ptica/renderer": "0.0.0",
	    "@ptica/sdk": "0.0.0",
	    "typescript": "7.0.2"
	  }
	}
	```

	Replace `0.0.0` with the Ptica version that you build against. Use the `typebox` version that `@ptica/core` uses. The optional peers are the packages that only some entries import at run time. A host that imports only `@acme/ptica-progress` needs neither a renderer nor the editor. The source imports only types from `@ptica/sdk`.

2. Create `tsconfig.json`. The source files import each other with `.ts` extensions, and `rewriteRelativeImportExtensions` changes them to `.js` in `dist`.

	```json
	{
	  "compilerOptions": {
	    "target": "es2023",
	    "lib": ["es2023", "DOM", "DOM.Iterable"],
	    "module": "nodenext",
	    "strict": true,
	    "verbatimModuleSyntax": true,
	    "rewriteRelativeImportExtensions": true,
	    "declaration": true,
	    "rootDir": "src",
	    "outDir": "dist"
	  },
	  "include": ["src"]
	}
	```

3. Write `src/index.ts`, `src/renderer.ts` and `src/ui.ts` as the next sections describe.

4. Run `pnpm build`, then `pnpm pack`.

## Define the element

A custom element stores its content in `data`. Describe `data` with a TypeBox schema. The registry checks the data against the schema when it creates an element, opens a document, and applies an edit, so your callbacks receive data of the schema's type.

```ts
// src/index.ts
import { createFrame, createGroup, createParagraph, createShape, createTextBody, createTextBox, createTextRun, points } from "@ptica/core";
import { defineCommand, defineCustomElement, ExtensionRegistry, findCustomElement, OperationError } from "@ptica/core/app-api";
import type { SlideExtension } from "@ptica/sdk";
import Type, { type Static } from "typebox";

export const PROGRESS_ID = "acme:progress";

export const ProgressData = Type.Object(
  {
    label: Type.String({ maxLength: 64 }),
    percent: Type.Number({ minimum: 0, maximum: 100 }),
    color: Type.String({ pattern: "^[0-9A-F]{6}$" }),
  },
  { additionalProperties: false },
);
export type ProgressData = Static<typeof ProgressData>;
```

Store resolved values. Use the integer units of Office Open XML for lengths and sizes, such as EMU for lengths and 1/100 pt for font sizes. Set `additionalProperties: false`, so that a typo in a key fails the check instead of being saved.

Write the definition with `defineCustomElement`. It returns the definition unchanged and lets TypeScript infer the type of `data` from `schema`.

```ts
// src/index.ts
export const progressElement = defineCustomElement({
  id: PROGRESS_ID,
  version: 1,
  schema: ProgressData,
  create: {
    description: "Progress bar with { label, percent, color }. percent is 0 to 100. color is six uppercase hexadecimal digits.",
    schema: ProgressData,
    aspectRatio: 4,
    defaultWidth: points(320),
    build: (input) => ({ data: input, name: input.label }),
  },
  mapText: (data, map) => ({ ...data, label: map(data.label) }),
  toNative(element, { allocateId }) {
    const { frame, data } = element;
    const fill = (value: string) => ({ fill: { kind: "solid" as const, color: { kind: "rgb" as const, value } } });
    const track = createShape(allocateId(`${element.id}.track`), "rect", createFrame(frame.x, frame.y, frame.cx, frame.cy), fill("E5E7EB"));
    const width = Math.round((frame.cx * data.percent) / 100);
    const bar = createShape(allocateId(`${element.id}.bar`), "rect", createFrame(frame.x, frame.y, width, frame.cy), fill(data.color));
    const text = createTextBox(
      allocateId(`${element.id}.label`),
      createFrame(frame.x, frame.y, frame.cx, frame.cy),
      createTextBody([createParagraph([createTextRun(`${data.label} ${data.percent}%`, { size: 1400 })])], { anchor: "middle" }),
    );
    const group = createGroup(element.id, width > 0 ? [track, bar, text] : [track, text]);
    group.frame = { ...frame };
    group.name = element.name;
    return [group];
  },
});
```

The members do the following:

- `id` and `version` identify the element type and the format of its data. Documents store both. An ID has letters, digits, and the characters `.`, `_`, `:` and `-`. Prefix it with your organization, as in `acme:progress`.
- `create` builds a new element from input and a frame. The registry sets the common fields (type, ID, frame, extension, and version), and `build` returns only the content. Every insertion of the element calls `build`, so the extension needs no command to insert it:
  - The standard editor and canvas plugins call `canvas.place({ kind: "custom", extension: id, input, name })`. The person then presses where the element goes, drags its size, or presses Enter for a free place near the middle of the slide. `canvas.insert` takes the same thing and puts it in the free place at once. A press gives the element `defaultWidth`, in EMU, and the height that `aspectRatio` gives. When that frame does not fit inside the slide 10% in from each edge, the canvas shrinks it to fit and keeps the ratio. Without `defaultWidth`, the element takes the largest frame of `aspectRatio` that fits that area. Without `aspectRatio`, it fills that area. `defaultWidth` needs `aspectRatio`.
  - AI assistants read `description` and `schema` through the `get_extensions` tool and insert the element with the `addContent` and `composeSlide` edits. Write `description` for a language model. These edits always give the width. When a placement leaves out the height, the tools take it from `aspectRatio`.
  - A host without a canvas calls `editor.extensions.createElement(id, elementId, input, frame)` and inserts the result with an `insertElement` operation.
- `mapText` returns the data with each text that the element shows replaced by what `map` returns for it. Find and replace in the editor reads and changes the texts through it. Call `map` in the order in which a person reads the texts, and the same way each time. Without `mapText`, a search passes over the data of the element.
- `toNative` converts the element to built-in elements for the PPTX export. The element's frame is in EMU from the top left of the slide. Give each new element an ID from `allocateId`.

The definition also takes these optional members:

- `validate(data)` returns error messages for data that the schema cannot reject, such as two fields that must agree.
- `migrate(data, from)` converts the data of an older version. See [Change the data format](#change-the-data-format).
- `summarize(data)` returns a short value that the `read_deck` tool shows to AI assistants instead of all of the data.
- `frameConstraint: "axisAligned"` keeps elements of the type from being rotated or flipped.

## Edit the element with commands

A command turns an input into operations. People, AI assistants, and your UI run the same command, and each run is one undo step.

```ts
// src/index.ts
const updateProgress = defineCommand({
  name: "acme.progress.update",
  description: "Change the label, percent, or color of a progress bar.",
  schema: Type.Object({ elementId: Type.String(), data: ProgressData }, { additionalProperties: false }),
  execute(deck, { elementId, data }) {
    if (!findCustomElement(deck, elementId, progressElement)) throw new OperationError("not-found", `Progress bar not found: ${elementId}`);
    return [{ type: "setCustomData", elementId, dataVersion: 1, data }];
  },
});
```

The registry checks the input against `schema` before it calls `execute`. `findCustomElement` returns the element only when it belongs to the definition's extension at the definition's version, typed by the schema. Check the element this way before you edit it, and write the version that you checked into `setCustomData`. Refuse an edit by throwing an `OperationError` with a code that a host can branch on, such as `not-found` when the element is missing or has another version, or `extension-input` when the schema accepts the input but the command cannot use it. The registry gives the code `extension-command` to any other error that `execute` throws. AI assistants see the commands in `get_extensions` and run them with the `run_extension_command` tool, so write `description` for a language model too.

## Export the main bundle

```ts
// src/index.ts
/** The progress bar extension for createSlideSdk. It needs no DOM. */
export const progressExtension = {
  id: PROGRESS_ID,
  model: new ExtensionRegistry({ elements: [progressElement], commands: [updateProgress] }),
} satisfies SlideExtension;
```

Write the bundle as a constant with `satisfies` instead of a type annotation. The declaration then keeps the members, and the bundles of the next layers can spread it. `SlideExtension` has these other members:

| Member | Use it to |
|---|---|
| `import.readers` | Read a PPTX graphic frame into your element. See `barChartReader` in [the bar chart](../packages/extension-bar-chart/src/pptx.ts). |
| `export.writers` | Write your element as a PPTX graphic frame, such as a native chart. |
| `exporters` | Export the document to another format. The KPI card exports its cards to JSON. An error that `export` throws without a code reaches the host with the code `extension-export`. |
| `drawing` | Resolve stored values to the values that rendering uses. Only `officeExtension` uses it. |

## Choose how the element goes into a PPTX

The PPTX export uses the first of these that applies to an element:

1. A writer in `export.writers` with the element's extension and version.
2. The definition's `toNative`.
3. An image from the renderer's `static.render`. A canvas or `createRenderSdk` draws it. On a server, `createSlideSdk` writes a box that says the element is unsupported, and returns a warning.

The data of a custom element does not go into the PPTX. When the export uses `toNative` or an image, it reports a `custom-data-not-exported` warning. Importing that PPTX gives the shapes or the image instead of your element.

## Draw the element

A renderer creates a DOM node for each element on a slide. `CustomRenderer<ProgressData>` types the element's data with your schema.

```ts
// src/renderer.ts
import { type CustomRenderer, CustomRendererRegistry, type CustomRenderInstance } from "@ptica/renderer";
import type { RenderExtension } from "@ptica/sdk/render";
import { PROGRESS_ID, type ProgressData, progressExtension } from "./index.ts";

const progressRenderer: CustomRenderer<ProgressData> = {
  id: PROGRESS_ID,
  version: 1,
  create(element, context) {
    const node = context.document.createElement("div");
    const bar = context.document.createElement("div");
    const label = context.document.createElement("div");
    node.append(bar, label);
    Object.assign(node.style, { position: "relative", width: "100%", height: "100%", background: "#E5E7EB" });
    Object.assign(bar.style, { position: "absolute", inset: "0 auto 0 0" });
    Object.assign(label.style, { position: "absolute", inset: "0", display: "flex", alignItems: "center" });
    const update: CustomRenderInstance<ProgressData>["update"] = ({ data }, ctx) => {
      bar.style.width = `${data.percent}%`;
      bar.style.background = `#${data.color}`;
      label.textContent = `${data.label} ${data.percent}%`;
      // ctx.scale is CSS pixels per EMU. 14 pt is 177800 EMU, and the PPTX text box has 0.1 inch (91440 EMU) insets.
      label.style.fontSize = `${177800 * ctx.scale}px`;
      label.style.padding = `0 ${91440 * ctx.scale}px`;
      label.style.fontFamily = ctx.theme.fonts.minor.latin;
    };
    update(element, context);
    return { element: node, update, dispose: () => node.remove() };
  },
};
```

The renderer places the returned node in the element's frame. When it draws the slide again, such as after an edit, it calls `update` on the same instance. It calls `dispose` when the element leaves the slide. Create nodes with `context.document`, the document that the slide is drawn in. The context has these values:

- `scale` is the number of CSS pixels for one EMU at the current zoom.
- `theme` is the theme of the slide's master. Take fonts and colors from it to match the slide.
- `interactive` is true while a person works inside the element on the canvas. Only a renderer with `interactive: true` allows it. At other times the node gets no pointer events.
- `reportError` and `reportWarning` pass a problem to the host, such as an error in work that finishes after `update` returns.

A renderer can also set these members:

- `textSlotRects` gives the frames of named text slots that people edit on the canvas. See [the text card](../packages/example-text-card/src/renderer.ts).
- `static` draws an image for the PPTX export. See [the Vega-Lite chart](../packages/extension-vega-lite/src/renderer.ts). An error that `static.render` throws without a code fails the export with the code `render-failed`.
- `interactive: true` lets the canvas enter a mode in which the node gets pointer events and keys, for an element that people operate inside its frame.

Add the renderer to the bundle of `./renderer`:

```ts
// src/renderer.ts
/** The progress bar extension for createRenderSdk: progressExtension with the renderer of progress bars. */
export const progressRenderExtension = {
  ...progressExtension,
  renderers: new CustomRendererRegistry([progressRenderer]),
} satisfies RenderExtension;
```

## Add parts to the editor

The standard editor of `@ptica/editor-ui` shows the parts of a UI extension (`EditorUiExtension`). In the part below, an item of the toolbar gives the person an element to put on the slide with `canvas.place`, which builds it with the definition's `create` and selects it. The format panel edits the element with your command.

```ts
// src/ui.ts
import type { CanvasPlugin } from "@ptica/canvas";
import type { CustomElement } from "@ptica/core";
import { findCustomElement } from "@ptica/core/app-api";
import { type EditorExtension, type EditorUiExtension, PropertyFields } from "@ptica/editor-ui";
import { PROGRESS_ID, type ProgressData, progressElement } from "./index.ts";
import { progressRenderExtension } from "./renderer.ts";

const progressUi: EditorUiExtension = {
  id: PROGRESS_ID,
  label: "Progress bar",
  insert: {
    label: "Progress bar",
    run({ canvas }) {
      const input: ProgressData = { label: "Progress", percent: 50, color: "2563EB" };
      canvas.place({ kind: "custom", extension: PROGRESS_ID, input, name: "Progress bar" });
    },
  },
  bubble: ({ id }, { showSection }) => [{ id: "values", label: "Edit values", icon: "edit", run: () => showSection(id, "progress") }],
  customElement: { version: 1 },
  sections(element, { canvas }) {
    const { id, data } = element as CustomElement<ProgressData>;
    return [
      {
        id: "progress",
        title: "Progress",
        summary: `${data.percent} %`,
        open: true,
        render(host) {
          const fields = new PropertyFields(host);
          fields.input("label", "Label", data.label);
          // fields.onChange skips a change while a field holds no value to apply, such as an empty percent.
          fields.number("percent", "Percent", data.percent, { min: 0, max: 100 });
          fields.onChange(() => {
            canvas.executeCommand("acme.progress.update", {
              elementId: id,
              data: { ...data, label: fields.value("label"), percent: fields.stored("percent") },
            });
          });
        },
      },
    ];
  },
};
```

- `id` is the ID of the element's extension when the part has `customElement`.
- `customElement.version` is the data version that the panel edits. `createEditorSdk` throws when no registered extension has the element at this version.
- `sections` returns the sections that the format panel shows when one of your elements is selected. They come above those that the editor adds for every element: `text`, `paragraph` and `text-box` when the element has text, then `arrange` and `description`. A section has an `id`, a `title`, and a `render` that fills it. `summary` is what stands beside the title, such as the value that holds, so that a person reads it without opening the section. `open` tells whether the section is open until the person closes it. The editor remembers what the person opened and closed, and asks for the sections again after each change. When `render` returns a function, the editor calls it before it draws the section again.
- A section with the `id` of a built-in one goes to the top of that one, such as one with the ID `arrange` for an extension that places its elements itself. The built-in IDs are listed in [Sections of the format panel](#sections-of-the-format-panel).
- `PropertyFields` builds fields that look like the rest of the panel. `number` takes and gives a value as the document stores it: name its `unit`, such as `cm`, and the field shows centimeters, steps with the arrow keys, says the range below when a number is outside `min` and `max`, and gives EMU from `stored`. `onChange` runs after a field changes, unless that field holds no value to apply. The panel then says why below the field and keeps what the person typed. For a check of your own, call `showFieldProblem(field, reason)`, and call it with `undefined` once the value is good. When something else fails, call `canvas.showFailure(what, error)`, which shows a notice.
- When one of these functions throws, the panel says so in the place of that section. The other sections go on working.
- `insert` adds an item to the menu そのほか at the end of the toolbar. `toolbarMenus` adds a tool of its own with a menu of pictures, such as the kinds of charts.
- `bubble` returns the few controls that come first in the bubble beside a selected element, the most used first. A control runs something, opens a list of `options`, changes a `color`, or opens a popover that `render` fills with fields, as a section does. Give a `reason` while it cannot be used: the bubble then shows it as disabled with the reason. The bubble adds its own controls for the text, when every text slot of the element has text, and the menu of the element after yours. `showSection` selects the element, opens one of its sections and moves the focus there.
- `data` opens the data of an element, such as the table of a chart, in an area under the canvas. The slide above moves up and shows the result of each edit. `openData` of the context opens it, and so does a double click on the element. It ends with Escape, the button 完了 or a press outside, and the element stays selected. To make what a person types in one place a single undo step, pass the same `mergeKey` to `edit` each time.
- `emptyReason` returns why an element shows nothing and what to do, in the words of the person. The editor shows it in the place of the element, and leaves it out of presentations and exported files. The second argument is the error that your renderer reported with `reportError` for the data as it is.
- `elementContent` returns what an element shows in a few words, such as the title of a chart. A screen reader reads it after the name of the element, unless the element has an alternative text. The editor reads the text slots itself.
- Everything has to work without a pointer. Enter does what a double click does: it opens the data, or edits the first text slot, from where Tab goes to the next. Give a part that a person chooses with a press a place in the panel as well.
- To let a person choose one part of an element, such as a series of a chart, mark what the renderer draws for it with the attribute `data-part`. A press on a selected element then chooses the part under the pointer and outlines it, and Escape goes back to the whole element. `part` of the context returns the value of that attribute, so that `bubble` can offer what changes the part.
- `keys` adds the keys of your own tool to the key list. Let the tool match its key presses with a `KeyTable`, and give the list the keys of that table, so that both stay the same.

A canvas plugin (`CanvasPlugin` from `@ptica/canvas`) handles input on the canvas and can draw on a layer above the slide. This plugin changes the selected progress bar with the keyboard:

```ts
// src/ui.ts
const progressKeys: CanvasPlugin = {
  id: "acme.progress.keys",
  create({ canvas }) {
    return {
      // Alt+Up and Alt+Down change the selected progress bar by 10 percent.
      handleKeyDown(event) {
        const step = event.key === "ArrowUp" ? 10 : event.key === "ArrowDown" ? -10 : 0;
        const [id] = canvas.state.selection;
        if (!event.altKey || !step || !id) return false;
        const element = findCustomElement(canvas.editor.deck, id, progressElement);
        if (!element) return false;
        const percent = Math.min(100, Math.max(0, element.data.percent + step));
        return canvas.executeCommand("acme.progress.update", { elementId: id, data: { ...element.data, percent } });
      },
      dispose() {},
    };
  },
};
```

Choose between the two by where the feature lives:

- Use a UI extension (`ui`) for controls in the standard editor: a format panel, a toolbar button, or a menu. Only `StandardEditor` shows them.
- Use a canvas plugin (`canvas.plugins`) for input on the slide, such as keys or pointer gestures, and for marks drawn over the slide. Every `SlideCanvas` that spreads `sdk.canvasOptions()` loads it, including a host's own canvas without the standard editor.

Both edit the document only through the canvas, with `canvas.executeCommand` or `canvas.execute`. Put both in the bundle of `./ui`:

```ts
// src/ui.ts
/** The progress bar extension for createEditorSdk: progressRenderExtension with its format panel, button, and keys. */
export const progressEditorExtension = {
  ...progressRenderExtension,
  ui: [progressUi],
  canvas: { plugins: [progressKeys] },
} satisfies EditorExtension;
```

### Sections of the format panel

| What is selected | IDs of the built-in sections |
|---|---|
| Text box, shape or line | `placeholder` in the layouts, `page-number`, `fill`, `line`, `line-ends`, `shape`, `text`, `paragraph`, `text-box`, `arrange`, `description` |
| Image | `image`, `line`, `shape`, `arrange`, `description` |
| Table or its cells | `table`, `cell`, `borders`, `text`, `paragraph`, `rows-and-columns`, `arrange`, `description` |
| Group | `children`, `arrange`, `description` |
| Several elements | `fill`, `line`, `text`, `paragraph`, `text-box`, `arrange` |

A selection has only the sections that apply to every element in it. `hiddenSections` leaves out those that your extension decides itself, such as `arrange` for an item that the layout of its group places.

## Register the extension in a host

A host passes one bundle of each extension to the function of its layer. A server without a DOM uses `createSlideSdk`:

```ts
// host.ts
import { createDocumentEditor, SlideCanvas } from "@ptica/canvas";
import { createEmptyDeck, createFrame, createSlide, type Deck } from "@ptica/core";
import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import type { SlideView } from "@ptica/renderer";
import { createSlideSdk } from "@ptica/sdk";
import { createRenderSdk } from "@ptica/sdk/render";
import { PROGRESS_ID, progressExtension } from "@acme/ptica-progress";
import { progressRenderExtension } from "@acme/ptica-progress/renderer";
import { progressEditorExtension } from "@acme/ptica-progress/ui";

/** A server without a DOM adds a progress bar, edits it with the extension's command, and writes a PPTX. */
export async function exportProgress(): Promise<Uint8Array> {
  const sdk = createSlideSdk(progressExtension);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"));
  const editor = sdk.createEditor(deck);
  const data = { label: "Migration", percent: 40, color: "2563EB" };
  const element = sdk.extensions.createElement(PROGRESS_ID, "p1", data, createFrame(914400, 914400, 4572000, 1143000));
  editor.transact({ operations: [{ type: "insertElement", slideId: "s1", parentId: null, index: 0, element }] });
  editor.transact({ operations: editor.command("acme.progress.update", { elementId: "p1", data: { ...data, percent: 75 } }) });
  const { data: pptx } = await sdk.exportPptx(editor.deck);
  return pptx;
}
```

A page that draws slides without an editor, such as a list of thumbnails, uses `createRenderSdk`:

```ts
// host.ts
/** A page draws one slide without an editor, such as a thumbnail, and calls dispose on the view when it removes the slide. */
export function drawSlide(deck: Deck, slideId: string): SlideView {
  return createRenderSdk(progressRenderExtension).renderSlide(deck, slideId);
}
```

A page with the standard editor or a canvas uses `createEditorSdk`. Load the style sheet `@ptica/canvas/canvas.css`. For the standard editor, load `@ptica/editor-ui/style.css` after it. A page whose document takes a while to arrive can start with the HTML of `editorFrame()` from `@ptica/editor-ui/frame` in the element of the editor, whose parts then do not move. Both follow the theme of VS Code. Another host shows a dark or a high contrast theme with the class that VS Code puts on the body: `vscode-dark`, `vscode-high-contrast`, or `vscode-high-contrast vscode-high-contrast-light`.

```ts
// host.ts
/** A page shows the standard editor with the progress bar's button, format panel, and keys. */
export function mountEditor(root: HTMLElement, deck: Deck): StandardEditor {
  return new StandardEditor(root, { sdk: createEditorSdk(progressEditorExtension), deck });
}

/** A page shows the canvas alone and brings its own controls. */
export function mountCanvas(root: HTMLElement, deck: Deck): SlideCanvas {
  const sdk = createEditorSdk(progressEditorExtension);
  const editor = createDocumentEditor(deck, {
    document: root.ownerDocument,
    createEditor: (document, options) => sdk.createEditor(document, options),
  });
  return new SlideCanvas(root, { ...sdk.canvasOptions(), editor });
}
```

To register the Office features too, pass `officeExtension`, `officeRenderExtension` or `officeEditorExtension` from the same layer of `@ptica/extension-office`, as in `createEditorSdk(officeEditorExtension, progressEditorExtension)`.

The functions check the bundles when they create the SDK, and throw an `OperationError` whose `code` a host can branch on:

| Code | Error | Cause |
|---|---|---|
| `duplicate-id` | `Duplicate SDK extension IDs.` | Two bundles have the same `id`, or you passed one extension twice. |
| `missing-renderer` | `No renderer for the custom element acme:progress@1. Register the bundle from the ./renderer entry of its extension.` | You passed `progressExtension` to `createRenderSdk` or `createEditorSdk`. |
| `unknown-extension` | `The SDK does not register version 1 of the custom element acme:progress. Add its extension to createEditorSdk.` | A UI part edits an element version that no bundle defines. |

## Change the data format

Documents keep the version that wrote each element. When you change the schema in a way that old data does not fit, follow these steps:

1. Increase `version` in the definition, the renderer, `customElement.version`, and the `dataVersion` that your commands write.
2. Add `migrate(data, from)` to the definition. It receives the old data, which has no known type, and returns data of the new schema. The KPI card's `migrate` in [its definition](../packages/example-kpi/src/index.ts) renames a field.

An editor migrates the older elements of a document when it opens the document, and it fails to open the document when `migrate` throws. `findCustomElement` returns `undefined` for an element of another version, so a command never edits data that it does not understand.

## Install Ptica before it is published

Pack the Ptica packages from a checkout and point your project at the tarballs. The commands below expect your project and the Ptica checkout in the same parent folder.

1. In the Ptica checkout, build and pack the packages.

	```sh
	pnpm install --frozen-lockfile
	pnpm build
	pnpm --filter "./packages/**" --recursive pack --pack-destination ../ptica-packages
	```

2. In your project, map every Ptica package to its tarball in the `overrides` of `pnpm-workspace.yaml`. The Ptica packages depend on each other, so map all of them, not only the ones that you import. The loop appends an `overrides` key. If the file already had one, move the new lines under it.

	```sh
	{
	  echo "overrides:"
	  for file in ../ptica-packages/ptica-*-0.0.0.tgz; do
	    name=$(basename "$file" -0.0.0.tgz)
	    echo "  \"@ptica/${name#ptica-}\": file:$file"
	  done
	} >> pnpm-workspace.yaml
	```

3. Add the packages that you import to `package.json` with the version `0.0.0`, and run `pnpm install`.

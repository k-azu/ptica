---
name: ptica
description: Use the Ptica MCP tools in VS Code to read slide documents and edit their text, images, tables, charts, and layouts.
---

1. Call `list_documents` and use the returned document URI. Use `open_document` for a closed file. To create a presentation, call `create_document` with a new workspace path ending in `.ptica`, such as `slides/report.ptica`. The default template includes a master, six layouts, and one blank slide. Use `template: "empty"` to build custom masters. In multi-root workspaces, specify the workspace URI.
2. Start with `read_deck`. Scope subsequent reads by `slideId` or `elementIds` to retrieve full table cells and custom data. Use `includeModel` when a low-level operation needs native units. Keep the document URI, version, and change ID together. Edit, inspection, rendering, and document-list responses also report versions.
3. Call `get_edit_schema` to discover operations, examples, and extension commands. Pass `query` for a task-specific search or `type` for a specific edit. Use `get_extensions` for the host's creatable elements and argument schemas.
4. Pass the version you read as `baseVersion` to `edit_deck`. The edits apply at once, all or none, and the result has the new version, which you can use for the next edit of what you have read. Use `replaceAllText` for targeted replacements, `setTextStyle` and `setParagraphStyle` for formatting, and `addTable` for tabular data. Insert rows or columns and values together with `insertTableRow` or `insertTableColumn`. Use `pasteTableTsv` to populate a range. Use `addContent` with a creatable chart extension for an editable native chart. To change its data, read the element, edit the full `custom.data`, and submit `setCustomData`.
5. Use point units for high-level layout edits. `composeSlide` can target an existing blank slide by `slideId` or create a new slide by `id`. Set root `padding: 0` for absolute coordinates from the slide origin. Use native text and shapes for editable slide content.
6. Place a registered image by `assetId`. To import a workspace PNG, JPEG, GIF, or SVG, call `insert_image` with `document`, `baseVersion`, `slideId`, `path`, and a `title` as in step 8. The limit is 20 MiB. The optional frame is a box in points that the image fits in proportionally (`mode: "cover"` crops it to fill the box), and crop uses original image pixels. For an annotation, pass the image element ID to `annotateImage`.
7. Check what you changed with `inspect_slide` and `render_slide`. Supply `slideIds` for a batch. Inspect overflow, lines that overlap, and image distortion. An issue's `suggestions[].edit` can be passed directly to `edit_deck`. A `withinInsets` issue means text occupies the internal padding.
8. Give `edit_deck` a short `title`, the user's words as `request`, and a `summary` of what you did. For further edits of the same message from the user, pass the returned `changeId`, so that they share one Undo step. Another edit or a save in between starts a new step and returns a new ID. Leave `changeId` out for what the user asks next, even a correction of that change, so that they can undo it alone.
9. When the user asks for alternatives, leave the original slide as it is and make one copy for each alternative, such as two copies for two wordings. `duplicateSlide` places each copy right after the original. Edit only the copies, and tell the user which slides they are. The user deletes those they do not want.
10. Keep what the user does. They edit the same document meanwhile. When the same content changed after you read it, by the user or by an earlier edit of yours, `edit_deck` applies nothing and fails with `edit-conflict`: make the calls that `read` lists, keep the user's edit in the `conflicts` it names, and retry. A newer version from an edit or an inspection does not count as reading: the content itself has to be read again, or rendered. `changes` in `read_deck` lists the recent edits and marks those that the user reversed with Undo as `undone`. Do not make them again unless the user asks. Read current content before editing. If the user asks to reverse an edit, change only the requested content and preserve later edits. Ask for clarification if the original value is unknown.

Use the workspace MCP connection for an open presentation so that you work on its unsaved edits. The VS Code extension provides commands to configure AI integration and export PPTX.

## Working examples

Each example is one item in `edit_deck.edits`. Substitute the document's slide ID and choose unused IDs for new elements.

Create a chart whose data, axes, and labels remain editable in PowerPoint.

```json
{
  "type": "addContent",
  "slideId": "slide-1",
  "content": {
    "type": "custom", "extension": "ptica.chart", "id": "shipment-chart",
    "x": 80, "y": 110, "width": 440, "height": 280,
    "input": {
      "kind": "bar", "title": "Shipments by region", "categories": ["East", "West"],
      "series": [{"name": "Shipments", "values": [24, 32], "color": {"kind": "theme", "value": "accent1"}}]
    }
  }
}
```

Create a native table with one header row. Column widths sum to the frame width.

```json
{"type":"addTable","slideId":"s1","id":"results","rect":{"x":48,"y":120,"width":624,"height":160},"values":[["Task","Responses","Average","Reduction"],["Triage",69,"52.5 to 37.5 min","28.6%"]],"columnWidths":[160,64,280,120],"preset":"header","fontSize":17,"verticalAlign":"middle","insets":{"top":4,"right":8,"bottom":4,"left":8}}
```

Render the slide to check visual alignment between an icon and its heading. For a vertically centered heading with no top or bottom padding, change only those fields.

```json
{"type":"updateContent","elementId":"title","verticalAlign":"middle","insets":{"top":0,"bottom":0}}
```

## Units, themes, and recovery

High-level commands use points for position, size, insets, stroke width, and font size, percentages for ratios, degrees for rotation, and original pixels for image regions. Use field names exactly as shown by the schema. Low-level operations, master and layout model definitions, and `includeModel` use EMU (12700 per point) and hundredths of a point for font size. Text ranges use half-open UTF-16 offsets. Include merged cells in full.

Create masters and layouts with `upsertSlideMaster` and `upsertMasterLayout` using empty elements, then place elements with `addDesignContent`. Read their point coordinates from `pt.designs` with `includePt` and `includeDesigns`. Use `slides[].theme` to find the active palette and `includePalette` to retrieve its variants. Theme colors such as `accent1` and theme fonts such as `major` and `minor` follow master changes. Six-digit RGB values stay fixed. Vega charts use a static fallback in PPTX.

An error includes an `error` message and a `code`. For `edit-conflict`, read the content that `read` lists again and retry, as step 10 says. For `base-unavailable`, read the deck again and retry with its version. A version or a change ID from before the document was closed is not valid any more. For `change-unknown`, use a change ID that `read_deck` lists. For `stale-version`, inspect or render the returned version. For `document-not-open` or `editor-not-open`, open the document by its listed URI. Correct arguments for `invalid-input`, check the workspace path and file type for `invalid-image`, and use IDs from the deck for `not-found`. For `unknown-edit`, call `get_edit_schema` with no arguments to list the edits. For `editor-busy` or `editor-timeout`, wait briefly and retry. `internal-error` means the host could not complete the call. Report it rather than repeating the same call.

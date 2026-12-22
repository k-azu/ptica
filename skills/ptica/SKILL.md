---
name: ptica
description: Use the Ptica MCP tools in VS Code to read slide documents and propose changes to text, images, tables, charts, and layouts.
---

1. Call `list_documents` and use the returned document URI. Use `open_document` for a closed file. To create a presentation, call `create_document` with a new workspace path ending in `.ptica`, such as `slides/report.ptica`. The default template includes a master, six layouts, and one blank slide. Use `template: "empty"` to build custom masters. In multi-root workspaces, specify the workspace URI.
2. Start with `read_deck`. Scope subsequent reads by `slideId` or `elementIds` to retrieve full table cells and custom data. Use `includeModel` when a low-level operation needs native units. Keep the document URI, version, and proposal ID together. Proposal, inspection, rendering, and document-list responses also report versions.
3. Call `get_edit_schema` to discover operations, examples, and extension commands. Pass `query` for a task-specific search or `type` for a specific edit. Use `get_extensions` for the host's creatable elements and argument schemas.
4. Pass the version you read as `baseVersion` to `propose_edits`. Use `replaceAllText` for targeted replacements, `setTextStyle` and `setParagraphStyle` for formatting, and `addTable` for tabular data. Insert rows or columns and values together with `insertTableRow` or `insertTableColumn`. Use `pasteTableTsv` to populate a range. Use `addContent` with a creatable chart extension for an editable native chart. To change its data, read the element, edit the full `custom.data`, and submit `setCustomData`.
5. Use point units for high-level layout edits. `composeSlide` can target an existing blank slide by `slideId` or create a new slide by `id`. Set root `padding: 0` for absolute coordinates from the slide origin. Use native text and shapes for editable slide content.
6. Place a registered image by `assetId`. To import a workspace PNG, JPEG, GIF, or SVG, call `propose_image` with `document`, `baseVersion`, `slideId`, and `path`. The limit is 20 MiB. The optional frame is a box in points that the image fits in proportionally (`mode: "cover"` crops it to fill the box), and crop uses original image pixels. For an annotation, pass the image element ID to `annotateImage`.
7. Inspect the proposed deck with `inspect_slide` and `render_slide`, passing the proposal ID and version. Supply `slideIds` for a batch. Inspect overflow, lines that overlap, and image distortion. An issue's `suggestions[].edit` can be passed directly to `propose_edits`. A `withinInsets` issue means text occupies the internal padding.
8. Leave one proposal per request. Revise the pending proposal of the request you are working on: pass its `proposalId` and the current `baseVersion` with just the additional edits, and follow the replacement ID. Start a separate proposal for a separate request. Offer alternatives the user chooses between as `variants` of one proposal, never as competing proposals. A revision leaves out the alternatives that no longer apply and lists them in `droppedVariants`. Use `after` only to build on a pending proposal of an earlier request. Its edits apply first, so accepting the new proposal accepts both, while the user can still accept the earlier one alone. Pass `request` with the user's own words and a short `summary` of why the edits answer it. Call `withdraw_proposal` for a proposal of yours that the user asks you to take back or that no longer fits.
9. Read the user's decisions before you propose again. `read_deck` reports the pending proposals with their `status`, the labels of their `variants` when they offer several, and `after`, and reports the decided ones in `outcomes`. After a partial accept, propose only what the `comment` asks and never the parts listed in `declinedUnits` again. After a rejection, follow the comment instead of repeating the proposal. A proposal with `status: "needs-rebuild"` no longer applies. Its `conflicts`, when listed, name the content to rebuild, and its `cause` says what to do. `acceptedProposal`: the user chose that proposal, so do not redo this one; withdraw it, or ask the user. `humanEdit`: keep the user's edit; withdraw the proposal and, if the request still needs it, propose again on the current version. `base`: the proposal it continues changed as `change` says. After a revision, withdraw this one and build on the revision with `after` while the revision is pending; once the user decided on it, propose again on the current version. After an accept of the base, whole or in part, withdraw this one and propose what still fits on the current version. When the base no longer applies itself, wait for the user's decision on the base. Results about a proposal give its state in `status`. For `status: "accepted"`, start a new proposal with `nextBaseVersion` as its `baseVersion`. The user accepts, discards, or undoes accepted changes in VS Code.

Use the workspace MCP connection for an open presentation so unsaved edits participate in review. The VS Code extension provides commands to configure AI integration and export PPTX.

## Working examples

Each example is one item in `propose_edits.edits`. Substitute the document's slide ID and choose unused IDs for new elements.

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

An error includes an `error` message and a `code`. For `proposal-replaced`, follow `replacedBy`. For `proposal-busy`, the user is applying that proposal: read the deck with its `proposalId` to see the outcome. For `proposal-accepted`, `proposal-partially-accepted`, `proposal-rejected`, `proposal-withdrawn`, `proposal-base-rejected`, `proposal-base-withdrawn`, `stale-base`, `base-unavailable`, or `edit-conflict`, reread the current deck, including the user's decisions, before starting a new proposal. For `proposal-needs-rebuild`, act on the cause as step 9 says. For `proposal-continued`, another proposal already builds on that base: revise it if it answers the same request, or build on the last step that the error names. For `stale-version`, inspect or render the returned version. Use the returned document for `proposal-other-document`. For `document-not-open` or `editor-not-open`, open the document by its listed URI. Correct arguments for `invalid-input`, check the workspace path and file type for `invalid-image`, and use IDs from the deck for `not-found`. For `unknown-edit`, call `get_edit_schema` with no arguments to list the edits. Retry a busy or timed-out editor after it becomes available. `internal-error` means the host could not complete the call. Report it rather than repeating the same call.

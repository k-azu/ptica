# Proposals

A proposal is a list of operations written for an earlier version of a document, usually by an agent. `Editor.propose` rebases it onto the latest version and returns a preview. `Editor.accept` commits it. This page states what rebasing promises. It is the specification for `packages/core/src/rebase.ts`. Change the two together, and record any difference that remains under [Known differences](#known-differences).

## Terms

- **Base version**: `ProposalInput.baseVersion`, the version the proposal was written for.
- **Latest version**: the version when the proposal is proposed or accepted.
- **Concurrent changes**: every operation committed after the base version. They may come from people, from other accepted proposals or from automatic fixes. Rebasing does not look at their origin.
- **Target**: one thing that a change writes:
  - a property of the deck, of a slide, of an element, of a text body, or of a paragraph by its index;
  - the metadata of the deck, a slide, a section, an element, or a table row, column or cell;
  - the existence of a slide, an element or an asset;
  - the position of a slide or an element among its siblings;
  - a range of characters in a text: the text of a shape, of a table cell or of a named text slot;
  - a table row or column.
- **Effect**: every target that applying an operation changes, including targets the operation does not name. Two examples:
  - Changing the frame or crop of an element in a flow layout removes the element from that layout, so it also changes the slide's `layout`.
  - Changing the geometry or routing of a line clears its connector path.

  The inverse of an applied operation lists its effect.
- **Changed concurrently**: a target whose value at the latest version differs from its value at the base version. Values are compared, not writes. A change that was undone, or that later writes put back to the original value, does not count.

## Promises

1. **All or nothing.** A proposal is accepted as a whole or not at all. A conflict or an error leaves the document unchanged. An accepted proposal is one history entry, and undo restores the document as it was before the accept.
2. **Concurrent changes survive.** Accepting never changes a target that was changed concurrently. A proposal that would do so conflicts instead.
3. **The proposal's changes survive.** The accepted document has the effect that the proposal has at its base version, with the values the proposal wrote. Rebasing adjusts only where an operation applies (see [Adjustments](#adjustments)).
4. **No needless conflicts.** A proposal merges unless one of the rules under [Conflicts](#conflicts) applies. Each conservative rule is listed there with its reason.
5. **Accepting commits the preview.** When the document has not changed since `propose`, `accept` commits the operations of the preview. Otherwise it rebases the proposal again, which may now conflict.

## Conflicts

A conflict names the index of a proposal operation and one of three codes.

| Rule | Code |
| --- | --- |
| **Same target.** The effect of a proposal operation at the latest version changes a target that was changed concurrently. Deleting a slide, group or element changes everything inside it, including elements added inside it concurrently. | `concurrent-edit` |
| **Missing target.** The operation refers to a slide, element or asset that a concurrent change deleted, or inserts a table row or column before one that was deleted. | `target-deleted` |
| **Asset in use.** The operation deletes an asset that a concurrent change started to use. | `concurrent-edit` |
| **Same text.** A text replacement overlaps characters that the other side replaced or formatted, or inserts inside their range. | `text-overlap` |
| **Same formatting.** Both sides format overlapping characters with the same style property. | `concurrent-edit` |

Text edits at different places in the same text merge. Formatting that sets different style properties on the same characters merges. An operation that writes the value a target already has at the latest version does not change it, so it does not conflict.

### Conservative rules

These rules conflict even when no target is changed on both sides. Most of these operations name their target through a list or a position that a concurrent change can reshape, so applying them could write to the wrong place.

| Rule | Reason |
| --- | --- |
| Replacing the cells of a table (merging cells, changing their format) conflicts with any concurrent edit to the same table. Editing the text of a cell by its ID does not. | The cell list has changed shape. |
| Inserting or deleting a table row or column conflicts with another insertion or deletion in the same table and with edits to the text of its cells. Any change to a row or column, including a resize, conflicts with replacing the table's cells, rows, columns or frame. | Cells and sizes are positional. |
| Replacing the child list of a group conflicts with any concurrent change to the group or to an element that is or was inside it. | A stale list would restore deleted children and revert edits. |
| Replacing the whole text of a shape conflicts with any concurrent edit to its text, paragraphs or text box. | The whole text is one value. |
| Setting a paragraph property by its index conflicts with a concurrent text replacement in the same text. | The index can shift. |
| Metadata on a table row, column or cell, or on a section, conflicts with a concurrent replacement of the table structure or the section list. | The metadata names an entry in that structure. |
| Putting an element into a group conflicts with moving the group, or a group that contains it, to another slide. | The operation names the group's slide. |

## Adjustments

Rebasing changes where an operation applies, never the values it writes.

- **Sibling positions.** An insertion or move keeps its place before the sibling that followed it at the base version. If that sibling is gone, it goes before the next remaining one. If no later sibling remains, it goes after the nearest earlier one, and otherwise at the end. An item that a concurrent change inserted at the same place stays first.
- **Text offsets.** Offsets shift by the length of concurrent replacements before them. At the same offset, the concurrent insertion comes first. Formatting does not shift offsets.

## Derived changes

When the editor applies a rebased proposal, it derives further changes from the latest document:

- attached shapes follow their images and connectors follow the shapes they connect;
- sections, master layouts, page numbers, headers and footers are updated;
- the host's `deriveOperations` adds its own changes.

These follow the merged document as if the proposal had been written for the latest version. They are not checked against concurrent changes.

## Errors

An error is not a conflict. Both stop the accept.

- An invalid operation is reported before rebasing.
- A base version older than the editor's log (`logLimit`, 1,000 versions by default) gives `base-too-old`.
- An operation that cannot be applied after rebasing, or a result with error diagnostics, is reported as an error.

Hosts show conflicts and errors to the author of the proposal, who reads the latest version and proposes again.

## What rebasing does not judge

- **Meaning.** Edits to different targets can still clash on the slide, for example by overlapping shapes or overflowing text. Inspection and diagnostics report these. The reviewer judges them in the preview.
- **Order between proposals.** The editor commits one history in order, so two proposals need not give the same result when accepted in either order.

## Tests

- `packages/core/src/proposal-property.integration.test.ts` checks promises 1 to 3 on random proposals and concurrent edits.
- The `rebase*.test.ts` files hold examples of the rules.
- Promise 4 has only examples. A random edit can be rejected without breaking any check, so the random tests do not catch a needless conflict.

## Known differences

`rebase.ts` does not yet follow this page in these respects:

- **Writes instead of values.** Most targets count as changed concurrently when a concurrent operation wrote them. A shape resized and then restored by undo still makes a stale resize conflict.
- **Effects of the proposal.** The effect of a proposal operation is derived from the properties it names and from a list of implied properties (`impliedProps`), not by applying it.
  - Writing a property counts as changing it, even when the latest version already has the value written.
  - Removing an element from a flow layout is not checked. A stale crop can remove an image from a layout added or changed concurrently.

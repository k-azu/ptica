import type { Changes } from "./apply.ts";
import { connectionOperations } from "./connectors.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck } from "./drawing-view.ts";
import { headerFooterOperations } from "./header-footer.ts";
import { attachmentOperations } from "./image-attachments.ts";
import { masterLayoutOperations } from "./masters.ts";
import { pageNumberOperations } from "./page-numbering.ts";
import { sectionOperations } from "./sections.ts";

/**
 * What a built-in rule sees besides the documents: the operations it follows, and what they and the rules before it
 * changed.
 */
interface RuleContext {
  readonly operations: readonly Operation[];
  readonly changes: Changes;
}

/**
 * A built-in rule of the editor. From the document before an edit and the document after its operations and the rules
 * before this one, it derives the operations that keep the document consistent, such as moving the connectors whose
 * ends moved.
 */
interface Rule {
  derive(before: Deck, after: Deck, context: RuleContext): Operation[];
  /**
   * Set on the rules whose changes the derive hooks do not see: a page number that changed does not reflow the text of
   * every other slide. The history and the notification include these changes. These rules come last, since the hooks
   * see the changes up to the last rule without the flag.
   */
  hiddenFromHooks?: true;
}

/**
 * The built-in rules in the order they apply. An edit applies the operations of each rule before the next one runs, and
 * runs the derive hooks after the last. Undo and redo run none: the history already holds what the rules added.
 */
export const RULES: readonly Rule[] = [
  { derive: (before, after, { operations }) => sectionOperations(before, after, operations) },
  { derive: masterLayoutOperations },
  // Move the shapes attached to an image first, so that the lines connected to them follow in the same edit.
  { derive: (before, after, { changes }) => attachmentOperations(before, after, changes.slides) },
  { derive: (before, after, { changes }) => connectionOperations(before, after, changes.slides) },
  // Both add their placeholders at the end of a new slide. Deriving them from one document keeps the order they had.
  {
    derive: (before, after) => [...pageNumberOperations(before, after), ...headerFooterOperations(before, after)],
    hiddenFromHooks: true,
  },
];

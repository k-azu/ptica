import type { Editor } from "@ptica/core";
import { type Deck, type Operation, OperationError, type Proposal, type Slide, sameJson, validateDeck } from "@ptica/core/app-api";
import { replaceParagraphs } from "@ptica/core/engine";
import type { SettableElementProps } from "@ptica/core/operations";
import { type ChangeLog, createDeckTools, DeckToolError, type DeckTools, type DeckToolsHost, type ToolOutcome } from "@ptica/llm-tools";
import type { SlideSdk } from "@ptica/sdk";
import { ToolError, toolError } from "./tool-error.ts";

const REVERT_ATTEMPTS = 20;

/** The version and operations that {@link DocumentSession.apply} committed. */
export interface AppliedEdit {
  version: number;
  operations: readonly Operation[];
}

/**
 * A document that a host keeps, such as the file of an editor, with an Editor and the AI tools of it. The host's
 * document is the original: the session writes each change through the host and takes in each change made outside it. The
 * edits of the person and of agents take the same path, one at a time in the order they came. The Editor holds the stored
 * form of the document, without an undo history, since the host keeps that.
 */
export class DocumentSession {
  readonly sdk: SlideSdk;
  readonly editor: Editor;
  /**
   * What agents changed, for the views to follow. {@link revert} of the session takes a change back. `compare` only tells
   * what that would do, for a view that shows it before.
   */
  readonly changes: Pick<ChangeLog, "list" | "get" | "compare" | "subscribe">;
  #writing: Deck | null = null;
  /**
   * Decks that the Editor checked, with the Editor's own version of each: the deck the session was created with and
   * the versions the session wrote. The host's undo of a document passes them back to ingest, which takes in the
   * Editor's version without checking the whole document again. The Editor's version of the deck it was created with
   * is its own copy, which shares the unchanged slides with later versions. The host does not change these decks.
   */
  readonly #checked = new WeakMap<Deck, Deck>();
  /**
   * The version of the Editor that has each deck: those of #checked, those that came in and the Editor's own. It tells
   * the Editor which version the host's undo brings back.
   */
  readonly #versions = new WeakMap<Deck, number>();
  readonly #tools: DeckTools;
  readonly #changes: ChangeLog;
  readonly #reload: (() => void | Promise<void>) | undefined;
  /** The writes, each of which waits for the one before it. */
  #queue: Promise<unknown> = Promise.resolve();
  /** The Editor could not commit what the host wrote. It refuses every write until the host's document comes in. */
  #recovery: ToolError | undefined;
  /**
   * Write a change through the host. `change.mergeKey` is the key that `apply` was given: the host, which keeps
   * the undo history, merges consecutive changes with the same key into one step, as the Editor's history does.
   * After any wait, check isCurrent immediately before writing. Use a conditional write for external storage.
   * Return false if nothing was written. After resync-required, ingest the authoritative document before retrying.
   */
  readonly write: (deck: Deck, change: { mergeKey?: string }, isCurrent: () => boolean) => Promise<boolean>;
  /**
   * `sdk` gives the extensions of the document, and `deck` may be in either of its forms. A host with several documents
   * passes `changeId` to give changes IDs of its own, which must be unique across the documents. `initialVersion` is the
   * version that the document starts at, 0 unless given. A host whose agents can keep a version longer than the session
   * lives passes one that an earlier session of the document did not reach, so that an edit written for that session is
   * refused. `reload` passes the host's document to ingest again. The session calls it when the Editor could not commit
   * what the host wrote.
   */
  constructor(
    sdk: SlideSdk,
    deck: Deck,
    write: DocumentSession["write"],
    options: { changeId?: () => string; initialVersion?: number; reload?: () => void | Promise<void> } = {},
  ) {
    this.write = write;
    this.sdk = sdk;
    // The Editor checks the document and its drawing view, so storing does not check them again.
    this.editor = sdk.createEditor(sdk.storeDocument(deck, { validate: false }), {
      historyLimit: 0,
      ...(options.initialVersion !== undefined ? { initialVersion: options.initialVersion } : {}),
    });
    this.#checked.set(deck, this.editor.deck);
    this.#remember(deck);
    this.#tools = createDeckTools(this.editor, options.changeId ? { changeId: options.changeId } : {});
    this.changes = this.#changes = this.#tools.changes;
    this.#reload = options.reload;
  }
  /**
   * Bring the Editor to a document changed outside it, such as by the host's undo or a read of the file. The
   * document is checked once here, unless the session was created with it or wrote it. The Editor checks the
   * operations that change it, with their extension data and drawing view, and keeps its checked slides where the
   * document did not change them. Unchanged parts of a restored version are the same objects as in the Editor, so
   * comparing them takes no time.
   */
  ingest(input: Deck): readonly Operation[] {
    const checked = this.#checked.get(input);
    const restores = this.#versions.get(input);
    let deck = checked ?? this.sdk.storeDocument(input, { validate: false });
    if (!checked) {
      const errors = validateDeck(deck).filter((d) => d.severity === "error");
      if (errors.length) throw new OperationError("invalid-document", errors.map((d) => d.message).join(" / "));
    }
    deck = this.editor.extensions.prepare(deck);
    if (this.#writing && sameJson(deck, this.#writing)) return [];
    if (sameJson(deck, this.editor.deck)) {
      this.#recovery = undefined;
      this.#remember(input);
      return [];
    }
    let operations: readonly Operation[] = [];
    const off = this.editor.subscribe((event) => {
      operations = event.operations;
    });
    let result: ReturnType<Editor["transact"]>;
    try {
      result = this.editor.transact({
        operations: replaceContents(this.editor.deck, deck),
        origin: "external",
        ...(restores !== undefined ? { restores } : {}),
      });
    } finally {
      off();
    }
    if (!result.ok) throw new OperationError(result.errors[0]!.code, result.errors.map((d) => d.message).join(" / "));
    this.#recovery = undefined;
    this.#remember(input);
    return operations;
  }
  /**
   * Apply a user's edit, such as from a view of the document. `mergeKey` is the key of the transaction that made the
   * edit, as `ChangeEvent.mergeKey` reports it, and goes to the host with the write. The Editor tells its listeners the
   * `origin`, "user" unless given. An edit that changes nothing is not written. Failures are ToolErrors:
   * stale-write when the document changed, invalid-document for edits the Editor refuses, write-failed when the host
   * wrote nothing and resync-required as `write` describes.
   */
  apply(operations: Operation[], baseVersion: number, options: { mergeKey?: string; origin?: string } = {}): Promise<AppliedEdit> {
    return this.#exclusive(async () => {
      const stale = () => toolError("stale-write", "The document changed. Retry with the current view.", { version: this.editor.version });
      if (baseVersion !== this.editor.version) throw stale();
      const change = options.mergeKey ? { mergeKey: options.mergeKey } : {};
      const proposal = this.editor.propose({ baseVersion, operations, origin: options.origin ?? "user" });
      // The host would make a step of undo that does nothing, such as of a character typed and deleted at once.
      if (proposal.preview && sameJson(proposal.preview, this.editor.deck)) return { version: baseVersion, operations: [] };
      const committed = await this.#commit(proposal, change);
      if (!committed) throw stale();
      return { version: committed.version, operations: proposal.operations! };
    });
  }
  /** Run a tool for an agent, with what the host's view does for it. A write goes through the host like any other. */
  run(name: string, input: unknown, view: Omit<DeckToolsHost, "commit"> = {}): Promise<ToolOutcome> {
    return this.#tools.runAsync(name, input, {
      ...view,
      commit: (proposal) => this.#exclusive(async () => Boolean(await this.#commit(proposal, {}))),
    });
  }
  /** Tells the tools which slides a tool of the host showed to an agent, as DeckTools.shown does. */
  shown(version: { version: number; deck: Deck }, slideIds: readonly string[]): void {
    this.#tools.shown(version, slideIds);
  }
  /**
   * Take a change of an agent back for the person, whole or only the parts with the given keys, as one ordinary edit.
   * Returns false when none of it is in the document any more. Failures are ToolErrors: change-unknown for an ID that no
   * change has, and those of {@link apply} except stale-write.
   */
  revert(id: string, keys?: readonly string[]): Promise<boolean> {
    const takeBack = () => {
      try {
        return this.#changes.takeBack(id, keys);
      } catch (error) {
        throw error instanceof DeckToolError ? new ToolError(error.body) : error;
      }
    };
    return this.#exclusive(async () => {
      for (let attempt = 0; attempt < REVERT_ATTEMPTS; attempt++) {
        const proposal = takeBack();
        if (!proposal) return false;
        // Only a change that came from outside meanwhile makes this start over.
        if (await this.#commit(proposal, {})) return true;
      }
      throw toolError("editor-busy", "The document kept changing while the change was taken back.", { version: this.editor.version });
    });
  }
  #exclusive<T>(run: () => Promise<T>): Promise<T> {
    const result = this.#queue.then(() => {
      if (this.#recovery) throw this.#recovery;
      return run();
    });
    this.#queue = result.catch(() => {});
    return result;
  }
  #remember(input: Deck): void {
    for (const deck of [input, this.editor.deck]) if (!this.#versions.has(deck)) this.#versions.set(deck, this.editor.version);
  }
  /** Writes a change through the host and commits it. Returns undefined when the document changed before the host wrote it. */
  async #commit(proposal: Proposal, change: { mergeKey?: string }): Promise<{ version: number } | undefined> {
    const isCurrent = () => this.editor.version === proposal.version;
    if (!isCurrent()) return undefined;
    if (!proposal.preview)
      throw toolError(
        "invalid-document",
        [...proposal.errors, ...proposal.conflicts].map((d) => d.message).join(" / ") || "Invalid operation.",
      );
    this.#writing = proposal.preview;
    this.#checked.set(proposal.preview, proposal.preview);
    let reason: string | undefined;
    let version: number | undefined;
    try {
      if (!(await this.write(proposal.preview, change, isCurrent))) {
        if (!isCurrent()) return undefined;
        throw toolError("write-failed", "Could not write the document.");
      }
      // The host's write cannot be taken back here, so a commit that fails now leaves the Editor behind the host.
      if (!isCurrent()) reason = "Another change occurred during the write.";
      else
        try {
          const result = this.editor.accept(proposal);
          if (result.ok) {
            version = this.editor.version;
            this.#remember(proposal.preview);
          } else reason = result.errors.map((d) => d.message).join(" / ");
        } catch (cause) {
          reason = cause instanceof Error ? cause.message : String(cause);
        }
    } finally {
      this.#writing = null;
    }
    if (reason === undefined) return { version: version! };
    const error = toolError(
      "resync-required",
      "The host wrote the document but the Editor could not commit it. Reload the host document.",
      { reason },
    );
    this.#recovery = error;
    try {
      await this.#reload?.();
    } catch {
      // Keep the resync-required contract even if the host reload itself fails.
    }
    // The document that came in can be the one that was written, and then the change is in both.
    if (!this.#recovery && sameJson(this.editor.deck, proposal.preview)) {
      this.#changes.takenBack(proposal);
      return { version: this.editor.version };
    }
    throw error;
  }
}
/**
 * Turn a document changed outside the Editor, such as by the host's undo and redo, into operations.
 * Slides with a changed structure are replaced, which conflicts with other edits to them. The caller checks the
 * document, and the Editor checks the operations.
 */
function replaceContents(before: Deck, after: Deck): Operation[] {
  // setDeckProps does not set the metadata of the document, so both ways of taking in a change set it on their own.
  const metadata: Operation[] = sameJson(before.metadata, after.metadata)
    ? []
    : [{ type: "setMetadata", target: { kind: "deck" }, metadata: after.metadata ?? null }];
  if (sameJson(before.assets, after.assets) && sameJson(before.theme, after.theme) && sameJson(before.slideSize, after.slideSize)) {
    const previous = new Map(before.slides.map((slide) => [slide.id, slide]));
    const patches: Operation[] = [];
    const retained = new Set(
      after.slides
        .filter((slide) => {
          const old = previous.get(slide.id);
          if (!old) return false;
          if (sameJson(old, slide)) return true;
          const patch = slideChanges(old, slide);
          if (!patch) return false;
          patches.push(...patch);
          return true;
        })
        .map((slide) => slide.id),
    );
    const operations: Operation[] = before.slides
      .filter((slide) => !retained.has(slide.id))
      .map((slide) => ({ type: "deleteSlide", slideId: slide.id }));
    const order = before.slides.filter((slide) => retained.has(slide.id)).map((slide) => slide.id);
    for (const [index, slide] of after.slides.entries()) {
      const current = order.indexOf(slide.id);
      if (current < 0) operations.push({ type: "insertSlide", index, slide });
      else if (current !== index) {
        operations.push({ type: "moveSlide", slideId: slide.id, index });
        order.splice(current, 1);
      } else continue;
      order.splice(index, 0, slide.id);
    }
    const props: Extract<Operation, { type: "setDeckProps" }>["props"] = {};
    for (const key of [
      "pageNumbering",
      "headerFooter",
      "masters",
      "masterLayouts",
      "sections",
      "defaultMasterLayoutId",
      "strictFirstAndLastChars",
    ] as const)
      if (!sameJson(before[key], after[key])) Object.assign(props, { [key]: after[key] ?? null });
    // Where slides come and go, the editor would write the sections again, and an empty one would lose its place.
    if (operations.length && after.sections) props.sections = after.sections;
    const deckProps: Operation[] = Object.keys(props).length ? [{ type: "setDeckProps", props }] : [];
    return [...deckProps, ...metadata, ...operations, ...patches];
  }
  return [
    ...before.slides.map((s) => ({ type: "deleteSlide" as const, slideId: s.id })),
    ...before.assets.map((a) => ({ type: "deleteAsset" as const, assetId: a.id })),
    {
      type: "setDeckProps",
      props: {
        theme: after.theme,
        slideSize: after.slideSize,
        strictFirstAndLastChars: after.strictFirstAndLastChars ?? null,
        pageNumbering: after.pageNumbering ?? null,
        headerFooter: after.headerFooter ?? null,
        masters: after.masters ?? null,
        masterLayouts: after.masterLayouts ?? null,
        defaultMasterLayoutId: after.defaultMasterLayoutId ?? null,
        sections: after.sections ?? null,
      },
    },
    ...after.assets.map((asset, index) => ({ type: "insertAsset" as const, index, asset })),
    ...after.slides.map((slide, index) => ({ type: "insertSlide" as const, index, slide })),
    ...metadata,
  ];
}

/** Updates only the properties of a slide whose structure is unchanged, so that undo and redo do not rebuild tables or text
 * wholesale. A change of structure falls back to replacing the slide. */
function slideChanges(before: Slide, after: Slide): Operation[] | undefined {
  const { elements: a, metadata: am, ...ap } = before,
    { elements: b, metadata: bm, ...bp } = after;
  if (!sameJson(ap, bp) || a.length !== b.length || a.some((el, i) => el.id !== b[i]!.id || el.type !== b[i]!.type)) return;
  const operations: Operation[] = [];
  // Metadata is set on its own, so that a change to it does not replace the slide and conflict with other edits.
  if (!sameJson(am, bm)) operations.push({ type: "setMetadata", target: { kind: "slide", slideId: after.id }, metadata: bm ?? null });
  for (const [i, el] of b.entries()) {
    if (sameJson(a[i], el)) continue;
    if (el.type === "group") return;
    if (el.type === "custom") {
      const old = a[i];
      if (old?.type !== "custom" || old.extension !== el.extension || !sameJson(old.references, el.references)) return;
      if (!sameJson(Object.keys(old.textSlots ?? {}).sort(), Object.keys(el.textSlots ?? {}).sort())) return;
      for (const [textSlot, body] of Object.entries(el.textSlots ?? {})) {
        const previous = old.textSlots![textSlot]!;
        if (sameJson(previous, body)) continue;
        const target = { elementId: el.id, textSlot };
        if (!sameJson(previous.paragraphs, body.paragraphs)) operations.push(...replaceParagraphs(target, previous, body.paragraphs));
        // Send only changed properties. setTextBodyProps keeps omitted properties, so send null for removals.
        // A change to any text slot conflicts with pending edits to the same element.
        const { paragraphs: _, ...props } = body as unknown as Record<string, unknown>;
        const { paragraphs: __, ...oldProps } = previous as unknown as Record<string, unknown>;
        const changed: Record<string, unknown> = {};
        for (const key of new Set([...Object.keys(oldProps), ...Object.keys(props)]))
          if (!sameJson(oldProps[key], props[key])) changed[key] = props[key] ?? null;
        if (Object.keys(changed).length)
          operations.push({
            type: "setTextBodyProps",
            ...target,
            props: changed as Extract<Operation, { type: "setTextBodyProps" }>["props"],
          });
      }
      if (old.dataVersion !== el.dataVersion || !sameJson(old.data, el.data))
        operations.push({ type: "setCustomData", elementId: el.id, dataVersion: el.dataVersion, data: el.data });
    }
    const props: Record<string, unknown> = {};
    for (const key of new Set([...Object.keys(a[i]!), ...Object.keys(el)])) {
      if (el.type === "custom" && ["data", "dataVersion", "textSlots"].includes(key)) continue;
      const old = (a[i] as unknown as Record<string, unknown>)[key],
        next = (el as unknown as Record<string, unknown>)[key];
      if (sameJson(old, next)) continue;
      // setElementProps does not set metadata, nor the frame constraint of a custom element. A changed frame constraint
      // replaces the slide.
      if (key === "metadata") {
        const metadata = (next ?? null) as Extract<Operation, { type: "setMetadata" }>["metadata"];
        operations.push({ type: "setMetadata", target: { kind: "element", elementId: el.id }, metadata });
        continue;
      }
      if (key === "frameConstraint") return;
      if (
        next === undefined &&
        !["connections", "routing", "pageNumber", "dateField", "placeholder", "vectorAssetId", "geometry", "adjustments"].includes(key)
      )
        return;
      props[key] = next ?? null;
    }
    if (Object.keys(props).length)
      operations.push({ type: "setElementProps", elementId: el.id, props: props as SettableElementProps, preserveLayout: true });
  }
  return operations;
}

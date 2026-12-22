import type { Editor } from "@ptica/core";
import {
  type Deck,
  type ImageAsset,
  type Operation,
  OperationError,
  type Proposal,
  type Slide,
  sameJson,
  textLength,
  validateDeck,
} from "@ptica/core/app-api";
import type { SettableElementProps } from "@ptica/core/operations";
import type { AcceptSelection, ClosedProposalStatus, DeckTools, HostDeckTools, ProposalAcceptance } from "@ptica/llm-tools";
import { createHostDeckTools } from "@ptica/llm-tools";
import type { SlideSdk } from "@ptica/sdk";
import { ToolError, toolError } from "./tool-error.ts";

/** A write whose commit failed: the error that refuses changes until the host reloads, and the accept that it wrote. */
type Recovery = { error: ToolError; proposal: Proposal; acceptance?: ProposalAcceptance };

/**
 * A document that a host keeps, such as the file of an editor, with an Editor and the AI tools of it. The host's
 * document is the original: the session writes each accepted change through the host and takes in each change made
 * outside it. The Editor holds the stored form of the document, without an undo history, since the host keeps that.
 */
export class DocumentSession {
  readonly sdk: SlideSdk;
  readonly editor: Editor;
  readonly tools: DeckTools;
  #writing: Deck | null = null;
  /**
   * Decks that the Editor checked, with the Editor's own version of each: the deck the session was created with and
   * the versions the session wrote. The host's undo of a document passes them back to ingest, which takes in the
   * Editor's version without checking the whole document again. The Editor's version of the deck it was created with
   * is its own copy, which shares the unchanged slides with later versions. The host does not change these decks.
   */
  readonly #checked = new WeakMap<Deck, Deck>();
  readonly #host: HostDeckTools;
  #locked = false;
  #recovery: Recovery | undefined;
  readonly #prepared = new WeakMap<
    Proposal,
    { version: number; prepare: (proposal: Proposal) => Promise<Operation[]>; selection?: AcceptSelection; result: Promise<Proposal> }
  >();
  /**
   * Write an accepted change through the host. `change.mergeKey` is the key that `apply` was given: the host, which keeps
   * the undo history, merges consecutive changes with the same key into one step, as the Editor's history does.
   * After any wait, check isCurrent immediately before writing. Use a conditional write for external storage.
   * Return false if nothing was written. After resync-required, ingest the authoritative document before retrying.
   */
  readonly write: (deck: Deck, change: { mergeKey?: string }, isCurrent: () => boolean) => Promise<boolean>;
  /**
   * `sdk` gives the extensions of the document, and `deck` may be in either of its forms. `acceptAsset` tells which
   * images a proposal may add, those that the host has read; without it, a proposal adds none. A host with several
   * documents passes `proposalId` to give proposals IDs that are unique across the documents. `onProposalClosed`
   * hears every proposal that ends, including one the agent withdrew, so that a host can tell its views.
   */
  constructor(
    sdk: SlideSdk,
    deck: Deck,
    write: DocumentSession["write"],
    options: {
      acceptAsset?: (asset: ImageAsset) => boolean;
      proposalId?: () => string;
      onProposalClosed?: (id: string, status: ClosedProposalStatus) => void;
    } = {},
  ) {
    this.write = write;
    this.sdk = sdk;
    // The Editor checks the document and its drawing view, so storing does not check them again.
    this.editor = sdk.createEditor(sdk.storeDocument(deck, { validate: false }), { historyLimit: 0 });
    this.#checked.set(deck, this.editor.deck);
    // Accepting goes through accept, which writes through the host first. The tools refuse an accept of their own.
    this.#host = createHostDeckTools(this.editor, {
      ...(options.acceptAsset ? { acceptAsset: options.acceptAsset } : {}),
      ...(options.proposalId ? { proposalId: options.proposalId } : {}),
      ...(options.onProposalClosed ? { onProposalClosed: options.onProposalClosed } : {}),
    });
    this.tools = this.#host.tools;
  }
  /**
   * Bring the Editor to a document changed outside it, such as by the host's undo or a read of the file. The
   * document is checked once here, unless the session was created with it or wrote it. The Editor checks the
   * operations that change it, with their extension data and drawing view, and keeps its checked slides where the
   * document did not change them. Unchanged parts of a restored version are the same objects as in the Editor, so
   * comparing them takes no time.
   */
  ingest(deck: Deck): readonly Operation[] {
    const recovery = this.#recovery;
    const operations = this.restore(deck, recovery);
    if (recovery) {
      this.#recovery = undefined;
      recovery.acceptance?.release();
    }
    return operations;
  }
  /**
   * After a failed accept, the change that brings in the host's document goes through the acceptance, which records
   * the accept in the same commit when the host's document is the written preview.
   */
  private restore(input: Deck, recovery?: Recovery): readonly Operation[] {
    const checked = this.#checked.get(input);
    let deck = checked ?? this.sdk.storeDocument(input, { validate: false });
    if (!checked) {
      const errors = validateDeck(deck).filter((d) => d.severity === "error");
      if (errors.length) throw new OperationError("invalid-document", errors.map((d) => d.message).join(" / "));
    }
    deck = this.editor.extensions.prepare(deck);
    const acceptance = recovery?.acceptance;
    if (sameJson(deck, this.editor.deck) || (this.#writing && sameJson(deck, this.#writing))) {
      acceptance?.reconcile(recovery!.proposal, []);
      return [];
    }
    let operations: readonly Operation[] = [];
    const off = this.editor.subscribe((event) => {
      operations = event.operations;
    });
    let result: ReturnType<Editor["transact"]>;
    try {
      const change = replaceContents(this.editor.deck, deck);
      result = acceptance
        ? acceptance.reconcile(recovery!.proposal, change)
        : this.editor.transact({ operations: change, origin: "external" });
    } finally {
      off();
    }
    if (!result.ok) throw new OperationError(result.errors[0]!.code, result.errors.map((d) => d.message).join(" / "));
    return operations;
  }
  /**
   * Apply a user's edit, such as from a view of the document. `mergeKey` is the key of the transaction that made the
   * edit, as `ChangeEvent.mergeKey` reports it, and goes to the host with the write. Failures are ToolErrors:
   * stale-write when the document changed, invalid-proposal for edits the Editor refuses, write-failed when the host
   * wrote nothing and resync-required as `write` describes.
   */
  async apply(operations: Operation[], baseVersion: number, options: { mergeKey?: string } = {}): Promise<void> {
    if (baseVersion !== this.editor.version)
      throw toolError("stale-write", "The document changed. Retry with the current view.", { version: this.editor.version });
    const change = options.mergeKey ? { mergeKey: options.mergeKey } : {};
    await this.exclusive(() => this.commit(this.editor.propose({ baseVersion, operations, origin: "user" }), change));
  }
  proposal(id: string): Proposal {
    const pending = this.tools.pending().find((p) => p.id === id);
    if (!pending) throw this.proposalError(id);
    return this.tools.proposal(id);
  }
  async prepareProposal(
    id: string,
    prepare?: (proposal: Proposal) => Promise<Operation[]>,
    selection?: AcceptSelection,
  ): Promise<Proposal> {
    const source = this.tools.pending().find((p) => p.id === id)?.proposal;
    if (!source) throw this.proposalError(id);
    if (!prepare) return this.prepare(id, undefined, selection);
    const cached = this.#prepared.get(source);
    // A measurement belongs to the selection it was made for: another alternative or another set of parts is another document.
    if (cached?.version === this.editor.version && cached.prepare === prepare && sameJson(cached.selection ?? null, selection ?? null))
      return cached.result;
    const result = this.prepare(id, prepare, selection);
    this.#prepared.set(source, { version: this.editor.version, prepare, ...(selection ? { selection } : {}), result });
    try {
      return await result;
    } catch (error) {
      if (this.#prepared.get(source)?.result === result) this.#prepared.delete(source);
      throw error;
    }
  }
  private async prepare(
    id: string,
    prepare?: (proposal: Proposal) => Promise<Operation[]>,
    selection?: AcceptSelection,
  ): Promise<Proposal> {
    // The proposal a selection measures and commits is the chosen alternative, or the parts of it that were chosen.
    const whole = this.proposal(id);
    const proposal = selection ? this.#host.prepare(id, [], selection) : whole;
    if (!proposal.operations || !proposal.preview) throw this.proposalError(id);
    const version = this.editor.version;
    if (prepare) {
      const extra = await prepare(proposal);
      if (version !== this.editor.version)
        throw toolError("stale-measurement", "The document changed during measurement. Review the proposal again.");
      if (!this.tools.pending().some((p) => p.id === id)) throw this.proposalError(id);
      return this.#host.prepare(id, extra, selection);
    }
    return proposal;
  }
  /**
   * Reserve the document from measurement through the host write and Editor commit. External updates still enter via
   * ingest. `selection` is the user's decision when the proposal offers alternatives or is accepted in parts.
   */
  async accept(id: string, prepare?: (proposal: Proposal) => Promise<Operation[]>, selection?: AcceptSelection): Promise<void> {
    // Only a proposal that applies can be accepted, whatever the selection.
    if (this.tools.proposalStatus(id).status !== "pending") throw this.proposalError(id);
    await this.exclusive(async () => {
      const acceptance = this.#host.beginAccept(id, selection);
      try {
        await this.commit(await this.prepareProposal(id, prepare, selection), {}, acceptance);
      } finally {
        if (this.#recovery?.acceptance !== acceptance) acceptance.release();
      }
    });
  }
  private async exclusive(run: () => Promise<void>): Promise<void> {
    if (this.#recovery) throw this.#recovery.error;
    if (this.#locked) throw toolError("document-busy", "A document change is already being applied.");
    this.#locked = true;
    try {
      await run();
    } finally {
      this.#locked = false;
    }
  }
  /** The reason a proposal cannot be used (approved, discarded, replaced or outdated), in words that a language model can tell apart. */
  proposalError(id: string): ToolError {
    const { body } = this.tools.proposalError(id);
    return new ToolError(body, `${body.error} (${body.code})`);
  }
  private async commit(proposal: Proposal, change: { mergeKey?: string }, acceptance?: ProposalAcceptance): Promise<void> {
    const isCurrent = () => this.editor.version === proposal.version;
    if (!isCurrent()) throw toolError("stale-write", "The document changed. Review the proposal again.");
    if (!proposal.preview || !proposal.operations)
      throw toolError("invalid-proposal", [...proposal.errors, ...proposal.conflicts].map((d) => d.message).join(" / "));
    this.#writing = proposal.preview;
    this.#checked.set(proposal.preview, proposal.preview);
    try {
      if (!(await this.write(proposal.preview, change, isCurrent))) {
        if (!isCurrent()) throw toolError("stale-write", "The document changed before the host could write it.");
        throw toolError("write-failed", "Could not write the document.");
      }
      // A confirmed write cannot be rolled back here. Keep its proposal reserved until the host reloads its document.
      let reason: string | undefined;
      if (!isCurrent()) reason = "Another change occurred during the write.";
      else
        try {
          const result = acceptance ? acceptance.commit(proposal) : this.editor.accept(proposal);
          if (!result.ok) reason = result.errors.map((d) => d.message).join(" / ");
        } catch (cause) {
          reason = cause instanceof Error ? cause.message : String(cause);
        }
      if (reason !== undefined) {
        const error = toolError(
          "resync-required",
          "The host wrote the document but the Editor could not commit it. Reload the host document.",
          { reason },
        );
        this.#recovery = { error, proposal, ...(acceptance ? { acceptance } : {}) };
        throw error;
      }
    } finally {
      this.#writing = null;
    }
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
        if (!sameJson(previous.paragraphs, body.paragraphs)) {
          operations.push({ type: "replaceText", ...target, from: 0, to: textLength(previous), paragraphs: body.paragraphs });
          // replaceText keeps the properties of the first paragraph, so a separate operation restores the stored ones.
          const { inlines: _, ...paragraph } = body.paragraphs[0]!;
          operations.push({
            type: "setParagraphProps",
            ...target,
            index: 0,
            props: {
              ...paragraph,
              tabs: paragraph.tabs ?? null,
              defaultTabSize: paragraph.defaultTabSize ?? null,
              latinLineBreak: paragraph.latinLineBreak ?? null,
            },
          });
        }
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

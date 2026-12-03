import {
  type Deck,
  type Editor,
  type ImageAsset,
  type Operation,
  type Proposal,
  type SettableElementProps,
  type Slide,
  sameJson,
  textLength,
  validateDeck,
} from "@ptica/extension-office/model";
import { createDeckTools, type DeckTools, type ToolResult } from "@ptica/llm-tools";
import type { SlideSdk } from "@ptica/sdk";
import { createSdkEditor, documentSdk, storeDocument } from "./extensions.ts";
import { ToolError, toolError, toolResultError } from "./tool-error.ts";

/** VSCodeの文書を正本とし、Coreの版と提案を同じセッションで維持する。Editor は保存用の文書を正本にする。 */
export class DocumentSession {
  readonly sdk: SlideSdk;
  readonly editor: Editor;
  readonly tools: DeckTools;
  #writing: Deck | null = null;
  #locked = false;
  readonly #prepared = new WeakMap<
    Proposal,
    { version: number; prepare: (proposal: Proposal) => Promise<Operation[]>; result: Promise<Proposal> }
  >();
  readonly write: (deck: Deck) => Promise<boolean>;
  prepareCommit?: (deck: Deck) => Promise<Operation[]>;
  /**
   * acceptAsset は、提案に含めてよい画像（ホストが読み込み済みのもの）を判定する。省略時は画像を登録できない。
   * proposalId は、複数の文書を開くホストが文書をまたいで一意な提案IDを振るときに渡す。
   */
  constructor(
    deck: Deck,
    write: (deck: Deck) => Promise<boolean>,
    options: { acceptAsset?: (asset: ImageAsset) => boolean; proposalId?: () => string } = {},
  ) {
    this.write = write;
    this.sdk = documentSdk();
    this.editor = createSdkEditor(this.sdk, deck, { historyLimit: 0 });
    this.tools = createDeckTools(this.editor, {
      ...(options.acceptAsset ? { acceptAsset: options.acceptAsset } : {}),
      ...(options.proposalId ? { proposalId: options.proposalId } : {}),
    });
  }
  /**
   * Bring the Editor to a document changed outside it, such as by VS Code's undo or an edit of the JSON text. The
   * document is checked once here. The Editor checks the operations that change it, with their extension data and
   * drawing view, and keeps its checked slides where the document did not change them. Unchanged parts of a restored
   * version are the same objects as in the Editor, so comparing them takes no time.
   */
  ingest(deck: Deck): readonly Operation[] {
    const errors = validateDeck(deck).filter((d) => d.severity === "error");
    if (errors.length) throw new Error(errors.map((d) => d.message).join(" / "));
    deck = this.editor.extensions.prepare(storeDocument(this.sdk, deck, { validate: false }));
    if (sameJson(deck, this.editor.deck) || (this.#writing && sameJson(deck, this.#writing))) return [];
    let operations: readonly Operation[] = [];
    const off = this.editor.subscribe((event) => {
      operations = event.operations;
    });
    let result: ReturnType<Editor["transact"]>;
    try {
      result = this.editor.transact({ operations: replaceContents(this.editor.deck, deck), origin: "external" });
    } finally {
      off();
    }
    if (!result.ok) throw new Error(result.errors.map((d) => d.message).join(" / "));
    return operations;
  }
  /**
   * Commit operations made in the editor view. Returns the operations added while committing, such as new fallback
   * images of the changed charts, which the view does not have yet.
   */
  async apply(operations: Operation[], baseVersion: number): Promise<readonly Operation[]> {
    if (baseVersion !== this.editor.version) throw new Error("The document changed. Retry with the current view.");
    return this.commit(this.editor.propose({ baseVersion, operations, origin: "user" }));
  }
  execute(name: string, args: unknown): ToolResult {
    return this.tools.execute(name, args);
  }
  proposal(id: string): Proposal {
    const pending = this.tools.pending().find((p) => p.id === id);
    if (!pending) throw this.proposalError(id);
    return pending.proposal.version === this.editor.version ? pending.proposal : this.editor.propose(pending.proposal.input);
  }
  async prepareProposal(id: string, prepare?: (proposal: Proposal) => Promise<Operation[]>): Promise<Proposal> {
    const source = this.tools.pending().find((p) => p.id === id)?.proposal;
    if (!source) throw this.proposalError(id);
    if (!prepare) return this.prepare(id);
    const cached = this.#prepared.get(source);
    if (cached?.version === this.editor.version && cached.prepare === prepare) return cached.result;
    const result = this.prepare(id, prepare);
    this.#prepared.set(source, { version: this.editor.version, prepare, result });
    try {
      return await result;
    } catch (error) {
      if (this.#prepared.get(source)?.result === result) this.#prepared.delete(source);
      throw error;
    }
  }
  private async prepare(id: string, prepare?: (proposal: Proposal) => Promise<Operation[]>): Promise<Proposal> {
    let proposal = this.proposal(id);
    if (!proposal.operations || !proposal.preview) throw this.proposalError(id);
    const version = this.editor.version;
    if (prepare) {
      const extra = await prepare(proposal);
      if (version !== this.editor.version)
        throw toolError("stale-measurement", "The document changed during measurement. Review the proposal again.");
      if (extra.length)
        proposal = this.editor.propose({
          baseVersion: version,
          operations: [...proposal.operations, ...extra],
          origin: "llm",
          label: proposal.input.label ?? "AI proposal",
        });
    }
    return proposal;
  }
  async accept(id: string, prepare?: (proposal: Proposal) => Promise<Operation[]>): Promise<void> {
    await this.commit(await this.prepareProposal(id, prepare));
    this.tools.settle(id, "accepted");
  }
  /** 提案が使えない理由（承認済み・破棄・置換・更新で失効）を、LLM が判別できる文面で返す。 */
  proposalError(id: string): ToolError {
    const error = toolResultError(this.tools.proposalError(id).content);
    return new ToolError(error.body, `${error.body.error}（${error.body.code}）`);
  }
  private async commit(proposal: Proposal): Promise<readonly Operation[]> {
    if (this.#locked) throw new Error("Applying document changes.");
    if (proposal.version !== this.editor.version) throw new Error("The document changed. Review the proposal again.");
    if (!proposal.preview || !proposal.operations)
      throw new Error([...proposal.errors, ...proposal.conflicts].map((d) => d.message).join(" / "));
    this.#locked = true;
    const version = this.editor.version;
    let added: readonly Operation[] = [];
    try {
      if (this.prepareCommit) {
        const extra = await this.prepareCommit(proposal.preview);
        if (version !== this.editor.version) throw new Error("The document changed while preparing the fallback image.");
        if (extra.length)
          proposal = this.editor.propose({ ...proposal.input, baseVersion: version, operations: [...proposal.operations, ...extra] });
        added = extra;
        if (!proposal.preview || !proposal.operations || proposal.errors.length || proposal.conflicts.length)
          throw new Error("Cannot apply the changes containing a fallback image.");
      }
      this.#writing = proposal.preview;
      if (!(await this.write(proposal.preview))) throw new Error("Could not write the document.");
      if (this.editor.version !== version) throw new Error("Another change occurred during the write.");
      const result = this.editor.accept(proposal);
      if (!result.ok) throw new Error(result.errors.map((d) => d.message).join(" / "));
    } finally {
      this.#writing = null;
      this.#locked = false;
    }
    return added;
  }
}
/**
 * Turn a document changed outside the Editor, by an edit of the JSON text or by VS Code's undo and redo, into operations.
 * Slides with a changed structure are replaced, which conflicts with other edits to them. The caller checks the
 * document, and the Editor checks the operations.
 */
function replaceContents(before: Deck, after: Deck): Operation[] {
  const assets =
    sameJson(before.theme, after.theme) && sameJson(before.slideSize, after.slideSize)
      ? assetChanges(before.assets, after.assets)
      : undefined;
  if (assets) {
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
    const metadata: Operation[] = Object.keys(props).length ? [{ type: "setDeckProps", props }] : [];
    // Add the new assets before the slides that use them, and remove the old ones after the slides stop using them.
    return [...assets.insert, ...metadata, ...operations, ...patches, ...assets.remove];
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
  ];
}

/**
 * Operations that turn the assets of one version into those of another, or undefined when a kept asset changed or the
 * kept assets are in another order. Committing an edit of a chart adds a new fallback image, so undoing the edit
 * removes an asset. That replaced the whole document and drew every chart again.
 */
function assetChanges(before: Deck["assets"], after: Deck["assets"]): { insert: Operation[]; remove: Operation[] } | undefined {
  const next = new Set(after.map((asset) => asset.id));
  const prior = new Set(before.map((asset) => asset.id));
  const kept = before.filter((asset) => next.has(asset.id));
  const keptAfter = after.filter((asset) => prior.has(asset.id));
  if (kept.some((asset, index) => !sameJson(asset, keptAfter[index]))) return;
  return {
    // After the removals only the kept assets remain, in the same order, so inserting in order rebuilds the list.
    insert: after.flatMap((asset, index) => (prior.has(asset.id) ? [] : [{ type: "insertAsset" as const, index, asset }])),
    remove: before.filter((asset) => !next.has(asset.id)).map((asset) => ({ type: "deleteAsset" as const, assetId: asset.id })),
  };
}

/** The asset references of a custom element other than its fallback image. */
function ownAssets(element: Extract<Slide["elements"][number], { type: "custom" }>): Record<string, string> {
  const assets = { ...element.references.assets };
  if (element.fallback) delete assets[element.fallback.assetKey];
  return assets;
}

/** 同じ構造のページは属性だけを更新し、Undo/Redoで表や本文を丸ごと作り直さない。構造変更は従来の置換へ戻す。 */
function slideChanges(before: Slide, after: Slide): Operation[] | undefined {
  const { elements: a, ...ap } = before,
    { elements: b, ...bp } = after;
  if (!sameJson(ap, bp) || a.length !== b.length || a.some((el, i) => el.id !== b[i]!.id || el.type !== b[i]!.type)) return;
  const operations: Operation[] = [];
  for (const [i, el] of b.entries()) {
    if (sameJson(a[i], el)) continue;
    if (el.type === "group") return;
    if (el.type === "custom") {
      const old = a[i];
      if (
        old?.type !== "custom" ||
        old.extension !== el.extension ||
        !sameJson(old.references.elements, el.references.elements) ||
        !sameJson(ownAssets(old), ownAssets(el))
      )
        return;
      // A new or removed fallback image changes only the image reference, and the chart is not drawn again.
      const fallbackAsset = (element: typeof el) => (element.fallback ? element.references.assets[element.fallback.assetKey]! : null);
      if (!sameJson(old.fallback, el.fallback) || fallbackAsset(old) !== fallbackAsset(el))
        operations.push({ type: "setCustomFallback", elementId: el.id, fallback: el.fallback ?? null, assetId: fallbackAsset(el) });
      if (!sameJson(Object.keys(old.textSlots ?? {}).sort(), Object.keys(el.textSlots ?? {}).sort())) return;
      for (const [textSlot, body] of Object.entries(el.textSlots ?? {})) {
        const previous = old.textSlots![textSlot]!;
        if (sameJson(previous, body)) continue;
        const target = { elementId: el.id, textSlot };
        if (!sameJson(previous.paragraphs, body.paragraphs)) {
          operations.push({ type: "replaceText", ...target, from: 0, to: textLength(previous), paragraphs: body.paragraphs });
          // replaceTextは先頭段落の属性を保持するため、保存された値を別操作で復元する。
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
        const { paragraphs: _, ...props } = body;
        const { paragraphs: __, ...oldProps } = previous;
        if (!sameJson(oldProps, props))
          operations.push({
            type: "setTextBodyProps",
            ...target,
            props: {
              ...props,
              paragraphSpacingAtEdges: props.paragraphSpacingAtEdges ?? null,
            },
          });
      }
      if (old.dataVersion !== el.dataVersion || !sameJson(old.data, el.data))
        operations.push({ type: "setCustomData", elementId: el.id, dataVersion: el.dataVersion, data: el.data });
    }
    const props: Record<string, unknown> = {};
    for (const key of new Set([...Object.keys(a[i]!), ...Object.keys(el)])) {
      if (el.type === "custom" && ["data", "dataVersion", "textSlots", "references", "fallback"].includes(key)) continue;
      const old = (a[i] as unknown as Record<string, unknown>)[key],
        next = (el as unknown as Record<string, unknown>)[key];
      if (sameJson(old, next)) continue;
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

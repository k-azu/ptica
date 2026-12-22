// ドキュメントの編集の窓口。人間のUIもLLMも、Editor を通してドキュメントを変更する。
import { applyOperation, type Changes, emptyChanges, mergeChanges, OperationError } from "./apply.ts";
import { coreValidation, type ModelValidation } from "./check-schemas.ts";
import { connectionOperations } from "./connectors.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck } from "./drawing-view.ts";
import { HookGuard } from "./editor-hook-guard.ts";
import { ExtensionRegistry } from "./extensions.ts";
import { headerFooterOperations } from "./header-footer.ts";
import { attachmentOperations } from "./image-attachments.ts";
import { prepareEditorDeck, requireValid } from "./initialize.ts";
import { masterLayoutOperations } from "./masters.ts";
import { pageNumberOperations, resolvePageNumbers } from "./page-numbering.ts";
import { type CommittedOperation, type Conflict, type RebaseResult, rebase } from "./rebase.ts";
import { sectionOperations } from "./sections.ts";
import { copyJson, freezeSnapshot, isSnapshot, sameJson } from "./snapshot.ts";
import { normalizeDeck } from "./text.ts";
import {
  changedSlideIds,
  type DeckDiagnostics,
  type Diagnostic,
  deckDiagnostics,
  flattenDiagnostics,
  updateDeckDiagnostics,
  validateDeck,
  validateOperations,
  validateSlideChanges,
} from "./validate.ts";

export interface TransactionInput {
  operations: Operation[];
  /** 変更の出どころ。例: "user"、"llm"。履歴と通知に記録する。 */
  origin?: string;
  /** Undo の表示などに使う説明。 */
  label?: string;
  /**
   * 直前の履歴と同じキーなら、Undo の単位を1つにまとめる。
   * 例: 同じ図形への連続した文字入力に "typing:<要素ID>" を指定する。
   */
  mergeKey?: string;
}

export type TransactionResult =
  | { ok: true; version: number; changes: Changes; diagnostics: Diagnostic[] }
  | { ok: false; errors: Diagnostic[] };

export interface ChangeEvent {
  /** 導出した操作を含む確定済みの操作列。外部ホストへの同期に使う。 */
  operations: readonly Operation[];
  version: number;
  kind: "transact" | "undo" | "redo";
  origin: string;
  changes: Changes;
  /**
   * The mergeKey of the transaction, when it had one. A host that keeps its own undo history, such as an editor that
   * mirrors the document in another process, merges consecutive changes with the same key into one step, as the
   * Editor's own history does.
   */
  mergeKey?: string;
}

/** Receives the version and the document that a commit made (see Editor.accept). */
type CommitCallback = (commit: { version: number; deck: Deck }) => void;

export interface ProposalInput {
  /** 提案を作るときに見ていた版。 */
  baseVersion: number;
  operations: Operation[];
  origin?: string;
  label?: string;
}

/** 提案を最新版に載せ直した結果。承認すると accept で確定する。 */
export interface Proposal {
  input: ProposalInput;
  /** 載せ直した版。 */
  version: number;
  /** 載せ直した操作。競合やエラーがあれば null。 */
  operations: Operation[] | null;
  /**
   * How many of the operations come from the input, rebased. The editor's rules and hooks derived the rest from them,
   * and derive them again from any part of the input that is accepted on its own. 0 when there are no operations.
   */
  inputCount: number;
  /** 適用後のドキュメント（差分の表示用）。 */
  preview: Deck | null;
  changes: Changes;
  conflicts: Conflict[];
  errors: Diagnostic[];
}

/** The result of applying operations with their rules and hooks, checked and ready to commit. */
type Applied = { ok: true; deck: Deck; committed: CommittedOperation[]; changes: Changes; warnings: Diagnostic[] };

interface HistoryEntry {
  forward: Operation[];
  inverse: Operation[];
  origin: string;
  label?: string;
  mergeKey?: string;
  /** この履歴を最後に更新した版。 */
  version: number;
}

interface LogEntry {
  version: number;
  operations: CommittedOperation[];
}

/** 確定前の変更の検査（checkTransaction）に渡す内容。値はすべて凍結済み。 */
export interface TransactionCheck {
  /** 変更前の文書。 */
  before: Deck;
  /** 導出した操作まで適用した後の文書。 */
  after: Deck;
  /** 導出した操作を含む、適用する操作列。 */
  operations: readonly Operation[];
  changes: Changes;
  /** 変更の出どころ（TransactionInput.origin・ProposalInput.origin）。 */
  origin: string;
  /** transact は確定の直前、proposal は提案のプレビューの作成時。 */
  kind: "transact" | "proposal";
}

type DrawingStep = Pick<TransactionCheck, "before" | "operations" | "changes">;

/** The drawing's diagnostics of one version, and the parts they came from when the validation reuses each slide's. */
interface DrawingDiagnostics {
  reuse: DrawingDiagnosticReuse;
  diagnostics: Diagnostic[];
  parts?: DeckDiagnostics | undefined;
}

interface DrawingDiagnosticReuse {
  readonly resolve: EditorDrawing["resolve"];
  readonly validate: NonNullable<EditorDrawing["validate"]>;
  /** 保存用の検証を通った操作列（導出操作を含む）が、診断とそのパスを一切変えないときだけ true。 */
  preservesDiagnostics(operations: readonly Operation[]): boolean;
  /**
   * Set when validate(view) equals validateDeck(view, model) and resolve maps each stored slide on its own: a view slide
   * depends only on its stored slide, and resolving a deck with some of its slides gives the same view slides and the
   * same other fields. The editor then checks only the changed slides of an edit and resolves only new slides.
   */
  readonly model?: ModelValidation;
}

/**
 * The DrawingML values that the drawing form holds beyond the basic elements. "basic" is what the stored form holds. The
 * standard UI offers a value only when the drawing form can hold it.
 */
export interface DrawingCapabilities {
  /** "full": gradients along a rectangle or the shape, with a fill range and a flip. "basic": linear and circular gradients. */
  readonly gradients: "basic" | "full";
  /** "full": every preset geometry, for shapes and image crops, and custom geometry. "basic": BASIC_GEOMETRIES. */
  readonly geometries: "basic" | "full";
}

/** 保存文書と描画用文書を対応付ける。ID・要素順・枠は両方で共通。
 * store/resolve で表現を変えてよい値は、SDKの drawingPropertyChecks が描画属性として扱う操作が運ぶものに限る。 */
export interface EditorDrawing {
  /** What the drawing form holds beyond the basic elements. An omitted capability is "basic". */
  capabilities?: Partial<DrawingCapabilities>;
  validate?(view: Deck): Diagnostic[];
  /** 指定した描画変換と検証器の組み合わせでのみ、前の版の診断を再利用できる。 */
  diagnosticReuse?: DrawingDiagnosticReuse | undefined;
  /**
   * The editor freezes the drawing form that resolve returns in place, and keeps it for each version of the document.
   * Return new values or values of the input, and do not change them afterwards.
   */
  resolve(deck: Deck): Deck;
  store(deck: Deck): Deck;
  storeOperations(document: Deck, view: Deck, operations: Operation[]): Operation[];
}

export interface EditorOptions {
  drawing?: EditorDrawing;
  extensions?: ExtensionRegistry;
  /** 検証済みの変更結果から追加操作を導出する。1回だけ実行し、同じUndo単位に含める。
   * 再適用時に追加変更を生まない純粋な関数にする。Undo/Redoでは呼ばない。
   * deckは採番済み。changesにはCoreが導出した番号更新の範囲を含めず、本文の再配置を元の操作範囲に限定する。
   * previousは変更前の文書。変わっていない部分の計算を省くのに使う。 */
  deriveOperations?: (deck: Deck, changes: Changes, previous: Deck) => Operation[];
  /**
   * 購読者が例外を投げたときに呼ぶ。購読者の失敗でドキュメントや履歴が食い違わないよう、
   * 例外は編集の処理から切り離す。既定では console.error に報告する。
   * このコールバック自体が例外を投げた場合もログに報告し、残りの購読者への通知を続ける。
   */
  onListenerError?: (error: unknown, event: ChangeEvent) => void;
  /**
   * 変更を確定する前に検査する（権限の確認、利用側の規則の強制など）。severity が error の診断を返すと、
   * 変更は何も適用されずに失敗し、その診断が結果のエラーになる。warning は結果の diagnostics に加わる。
   * 文書の検証と deriveOperations の後に1回呼ぶ。提案（propose）でも呼び、承認時の transact でも改めて呼ぶ。
   * Undo/Redo では呼ばない（検査を通った状態へ戻すだけのため）。例外は error の診断として扱う。
   */
  checkTransaction?: (check: TransactionCheck) => Diagnostic[];
  /** 保持する Undo の数。 */
  historyLimit?: number;
  /** 提案の載せ直しのために保持する版の数。これより古い版をもとにした提案は受け付けない。 */
  logLimit?: number;
}

export interface EditorCreateOptions extends EditorOptions {
  /** ホストへ制御を返す。キャンセル時はrejectする。Promise.resolveだけではブラウザの描画を挟めない。 */
  yieldControl: () => Promise<void>;
}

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
const RULES: readonly Rule[] = [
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

export class Editor {
  static readonly validation: ModelValidation = coreValidation;
  get validation(): ModelValidation {
    return (this.constructor as typeof Editor).validation;
  }
  readonly extensions: ExtensionRegistry;
  readonly drawing: EditorDrawing | undefined;
  readonly #drawingViews = new WeakMap<Deck, Deck>();
  /** View slides by frozen stored slide, for drawings that resolve each slide on its own. */
  readonly #drawingSlides = new WeakMap<Deck["slides"][number], Deck["slides"][number]>();
  static readonly #prepared = new WeakSet<Deck>();
  /** What this editor prepared for each successful proposal it issued, and the version it prepared it at. */
  readonly #issued = new WeakMap<Proposal, { version: number; applied: Applied }>();
  /**
   * The drawing's diagnostics of each version. A proposal does not advance the document, so an edit from the same
   * version, a proposal or a transaction, starts from the diagnostics of that version and returns its warnings too.
   */
  readonly #drawingDiagnostics = new WeakMap<Deck, DrawingDiagnostics>();
  readonly #hookGuard = new HookGuard();
  #deck: Deck;
  #version = 0;
  #undo: HistoryEntry[] = [];
  #redo: HistoryEntry[] = [];
  #log: LogEntry[] = [];
  #listeners = new Set<(e: ChangeEvent) => void>();
  #pendingEvents: ChangeEvent[] = [];
  #notifying = false;
  readonly #hostDeriveOperations: EditorOptions["deriveOperations"];
  readonly #hostCheckTransaction: EditorOptions["checkTransaction"];
  readonly #historyLimit: number;
  readonly #logLimit: number;
  readonly #onListenerError: (error: unknown, event: ChangeEvent) => void;

  constructor(deck: Deck, options: EditorOptions = {}) {
    this.drawing = options.drawing;
    this.extensions = options.extensions ?? new ExtensionRegistry();
    // Editor.create で検証済みの文書は、拡張データの移行で変わらなければ検証し直さない。
    let prepared = Editor.#prepared.delete(deck);
    // Validating a large document takes hundreds of milliseconds, so validate it again only after a migration changed it.
    let valid = prepared;
    if (options.extensions) {
      if (!valid) requireValid(validateDeck(deck, this.validation));
      const migrated = this.extensions.prepare(deck);
      valid = migrated === deck;
      if (!valid) prepared = false;
      deck = migrated;
    }
    if (prepared) this.#deck = deck;
    else {
      if (!valid) requireValid(validateDeck(deck, this.validation));
      // 隣り合う同じ書式のテキストをまとめておく。Undo で元と同じ形に戻すための前提。
      this.#deck = freezeSnapshot(resolvePageNumbers(normalizeDeck(copyJson(deck))));
    }
    // Validate after freezing so cached results can be reused on subsequent edits. Normalization leaves custom data intact.
    if (options.extensions) requireValid(this.#hookGuard.run(() => this.extensions.diagnostics(this.#deck)));
    requireValid(this.#validateDrawing(this.#deck));
    this.#hostDeriveOperations = options.deriveOperations;
    this.#hostCheckTransaction = options.checkTransaction;
    this.#historyLimit = options.historyLimit ?? 500;
    this.#logLimit = options.logLimit ?? 1000;
    this.#onListenerError = options.onListenerError ?? reportListenerError;
  }

  /** Validates a version for the drawing. An edit from a version with diagnostics reuses them where it can. */
  #validateDrawing(document: Deck, check?: DrawingStep): Diagnostic[] {
    const drawing = this.drawing;
    if (!drawing?.validate) return [];
    const reuse = drawing.diagnosticReuse;
    if (!reuse || reuse.resolve !== drawing.resolve || reuse.validate !== drawing.validate)
      return drawing.validate(this.drawingDeck(document));
    const stored = check && this.#drawingDiagnostics.get(check.before);
    const previous = stored?.reuse === reuse ? stored : undefined;
    if (check && previous && reuse.preservesDiagnostics(check.operations)) {
      this.#drawingDiagnostics.set(document, previous);
      return previous.diagnostics;
    }
    let entry: DrawingDiagnostics;
    if (reuse.model) {
      const view = this.drawingDeck(document);
      // Validating the whole view on every edit grows with the document, for example on each move of a drag. Check
      // only the changed slides when the rest of the document is unchanged, and reuse the other parts. A slide that
      // changed without being named fails unchangedOutside, which checks the whole view instead.
      const parts =
        (check && previous?.parts && check.changes.scope === "slides"
          ? updateDeckDiagnostics(previous.parts, view, check.before, document, check.changes.slides, reuse.model)
          : undefined) ?? deckDiagnostics(view, reuse.model);
      entry = { reuse, parts, diagnostics: copyJson(flattenDiagnostics(parts)) };
    } else entry = { reuse, diagnostics: copyJson(drawing.validate(this.drawingDeck(document))) };
    this.#drawingDiagnostics.set(document, entry);
    return entry.diagnostics;
  }

  /**
   * Undo and redo skip the transaction check, so their version would have no diagnostics to start from, and every move
   * of a drag after undo would validate the whole view. Derive them from the previous version, which takes only the
   * changed slides unless the step reorders slides or changes the whole document, as the edit it reverts did.
   */
  #followDrawing(after: Deck, step: DrawingStep): void {
    if (!this.drawing?.diagnosticReuse?.model || !this.#drawingDiagnostics.get(step.before)?.parts) return;
    try {
      this.#hookGuard.run(() => this.#validateDrawing(after, step));
    } catch {
      // The next edit from this version validates it again and reports the failure.
    }
  }

  /**
   * The operations that the extensions and then the host derive from a checked change. The registry checks and copies
   * those of the extensions, and the host sees the document after them.
   */
  #deriveOperations(next: Deck, changes: Changes, previous: Deck): { extensions: Operation[]; host: Operation[] } {
    const derived = this.extensions.derive(next, changes, previous, this.validation);
    return {
      extensions: derived.operations,
      host: [...(this.#hostDeriveOperations?.(freezeSnapshot(derived.deck), changes, previous) ?? [])],
    };
  }

  /** The drawing's diagnostics, then the checks of the extensions and of the host. */
  #checkTransaction(check: TransactionCheck): Diagnostic[] {
    return [
      ...this.#validateDrawing(check.after, check),
      ...this.extensions.checkHooks(check),
      ...(this.#hostCheckTransaction?.(check) ?? []),
    ];
  }

  /**
   * Prepares the document in steps that yield to the host, then creates the editor. The input is not changed until the
   * end, so the host switches from its current editor only after this succeeds. The options take their type from the
   * constructor: a subclass that accepts fewer options, such as the Editor of @ptica/core, accepts the same ones here.
   */
  static async create<D extends Deck, T extends Editor, O extends EditorOptions = EditorOptions>(
    this: { new (deck: D, options?: O): T; validation: ModelValidation },
    deck: D,
    options: NoInfer<O> & Pick<EditorCreateOptions, "yieldControl">,
  ): Promise<T> {
    const { yieldControl, ...editorOptions } = options;
    // A subclass, such as the Office model's editor, replaces the validation, so read it from the class called.
    // biome-ignore lint/complexity/noThisInStatic: the subclass's static validation must apply.
    const prepared = (await prepareEditorDeck(deck, yieldControl, this.validation)) as D;
    // 内部で検証・コピー・正規化・凍結を終えた値だけを、一度限り採用する。
    Editor.#prepared.add(prepared);
    return new this(prepared, editorOptions as unknown as O);
  }

  /** 登録Commandの実行もフックと同じ再入禁止・不変入力の境界で行う。 */
  command(name: string, input: unknown, deck = this.#deck): Operation[] {
    this.#hookGuard.assertOutside();
    return this.#hookGuard.run(() => this.extensions.command(name, deck, input, this.validation));
  }

  get drawingCapabilities(): DrawingCapabilities {
    return { gradients: "basic", geometries: "basic", ...this.drawing?.capabilities };
  }
  get deck(): Deck {
    return this.#deck;
  }

  /** Canvasの描画・操作・提案に同じ解決結果を使う。変更可能な外部入力はキャッシュしない。 */
  drawingDeck(deck = this.deck): Deck {
    if (!this.drawing) return deck;
    if (!isSnapshot(deck)) return this.drawing.resolve(deck);
    const cached = this.#drawingViews.get(deck);
    if (cached) return cached;
    const resolved = freezeSnapshot(this.#resolveDrawing(deck));
    this.#drawingViews.set(deck, resolved);
    return resolved;
  }

  /**
   * Resolving the whole document on every edit grows with the document, for example on each move of a drag. When the
   * drawing resolves each slide on its own, reuse the view of every frozen slide resolved before.
   */
  #resolveDrawing(deck: Deck): Deck {
    const drawing = this.drawing!;
    const reuse = drawing.diagnosticReuse;
    if (!reuse?.model || reuse.resolve !== drawing.resolve) return drawing.resolve(deck);
    const fresh = deck.slides.filter((slide) => !this.#drawingSlides.has(slide));
    const view = drawing.resolve(fresh.length === deck.slides.length ? deck : { ...deck, slides: fresh });
    for (const [i, slide] of fresh.entries()) this.#drawingSlides.set(slide, view.slides[i]!);
    return fresh.length === deck.slides.length ? view : { ...view, slides: deck.slides.map((slide) => this.#drawingSlides.get(slide)!) };
  }

  /** 解決済みの描画から作った操作を、transactやproposeに渡す保存形式へ戻す。 */
  storeDrawingOperations(operations: Operation[]): Operation[] {
    return this.drawing ? this.drawing.storeOperations(this.deck, this.drawingDeck(), operations) : operations;
  }

  get version(): number {
    return this.#version;
  }

  get canUndo(): boolean {
    return this.#undo.length > 0;
  }

  get canRedo(): boolean {
    return this.#redo.length > 0;
  }

  subscribe(listener: (e: ChangeEvent) => void): () => void {
    this.#listeners.add(listener);
    return () => this.#listeners.delete(listener);
  }

  /** 操作をまとめて適用する。1つでも失敗するか、結果が検証を通らなければ何も変えない。 */
  transact(input: TransactionInput): TransactionResult {
    this.#hookGuard.assertOutside();
    return this.#transact(input);
  }

  /** transact, and onCommit between the commit and the notification of the listeners (see acceptWithCommit). */
  #transact(input: TransactionInput, onCommit?: CommitCallback, prepared?: Applied): TransactionResult {
    let applied: Applied | { ok: false; errors: Diagnostic[] };
    if (prepared) applied = prepared;
    else {
      const invalid = validateOperations(input.operations, this.validation);
      if (invalid.length) return { ok: false, errors: invalid };
      input = { ...input, operations: freezeSnapshot(copyJson(input.operations)) };
      applied = this.#applyAll(this.#deck, input.operations, "edit");
    }
    if (!applied.ok) return applied;
    // 文書が変わらない変更は版と履歴に残さない。Undoが空振りせず、Redoも消えない。
    if (sameJson(applied.deck, this.#deck)) {
      if (onCommit) this.#hookGuard.run(() => onCommit({ version: this.#version, deck: this.#deck }));
      return { ok: true, version: this.#version, changes: emptyChanges(), diagnostics: applied.warnings };
    }
    const result = this.#commit(applied, "transact", input.origin ?? "user", input.mergeKey);
    if (!result.ok) return result;
    const entry: HistoryEntry = {
      forward: result.forward,
      inverse: result.inverse,
      origin: input.origin ?? "user",
      version: this.#version,
      ...(input.label !== undefined ? { label: input.label } : {}),
      ...(input.mergeKey !== undefined ? { mergeKey: input.mergeKey } : {}),
    };
    const last = this.#undo.at(-1);
    if (input.mergeKey && last?.mergeKey === input.mergeKey && last.version === this.#version - 1) {
      last.forward = [...last.forward, ...entry.forward];
      last.inverse = [...entry.inverse, ...last.inverse];
      last.version = this.#version;
    } else {
      this.#undo.push(entry);
      if (this.#undo.length > this.#historyLimit) this.#undo.shift();
    }
    this.#redo = [];
    try {
      if (onCommit) this.#hookGuard.run(() => onCommit({ version: this.#version, deck: this.#deck }));
    } finally {
      // The document has changed, so the listeners hear of it even when onCommit fails.
      this.#notify(result.event);
    }
    return result.public;
  }

  undo(): TransactionResult | null {
    this.#hookGuard.assertOutside();
    const entry = this.#undo.pop();
    if (!entry) return null;
    const applied = this.#applyAll(this.#deck, entry.inverse, "replay");
    const result = applied.ok ? this.#commit(applied, "undo", entry.origin) : applied;
    if (!result.ok) {
      this.#undo.push(entry);
      return result;
    }
    this.#redo.push({ ...entry, version: this.#version });
    this.#notify(result.event);
    return result.public;
  }

  redo(): TransactionResult | null {
    this.#hookGuard.assertOutside();
    const entry = this.#redo.pop();
    if (!entry) return null;
    const applied = this.#applyAll(this.#deck, entry.forward, "replay");
    const result = applied.ok ? this.#commit(applied, "redo", entry.origin) : applied;
    if (!result.ok) {
      this.#redo.push(entry);
      return result;
    }
    this.#undo.push({ ...entry, version: this.#version });
    this.#notify(result.event);
    return result.public;
  }

  /**
   * 古い版をもとにした操作列（LLMの提案など）を、最新版に載せ直して試しに適用する。
   * ドキュメントは変えない。承認するときは accept に渡す。
   */
  propose(input: ProposalInput): Proposal {
    this.#hookGuard.assertOutside();
    const invalid = validateOperations(input.operations, this.validation);
    if (!invalid.length) input = freezeSnapshot(copyJson(input));
    const base: Proposal = {
      input,
      version: this.#version,
      operations: null,
      inputCount: 0,
      preview: null,
      changes: emptyChanges(),
      conflicts: [],
      errors: [],
    };
    if (invalid.length) return { ...base, errors: invalid };
    const concurrent = this.#operationsSince(input.baseVersion);
    if (!concurrent) {
      return {
        ...base,
        errors: [{ severity: "error", code: "base-too-old", message: `Version ${input.baseVersion} is too old or unavailable.`, path: [] }],
      };
    }
    let rebased: RebaseResult;
    try {
      rebased = rebase(input.operations, concurrent, this.#deck);
    } catch (error) {
      // The log is not the history of the document, which is a fault in the editor, not a conflict.
      if (!(error instanceof OperationError)) throw error;
      return { ...base, errors: [{ severity: "error", code: error.code, message: error.message, path: [] }] };
    }
    if (!rebased.ok) return { ...base, conflicts: rebased.conflicts, errors: rebased.errors };
    const applied = this.#applyAll(this.#deck, rebased.operations, "edit");
    if (!applied.ok) return { ...base, errors: applied.errors };
    const checked = this.#check(applied, "proposal", input.origin ?? "llm");
    if (checked.some((d) => d.severity === "error")) return { ...base, errors: checked.filter((d) => d.severity === "error") };
    const proposal = freezeSnapshot({
      ...base,
      operations: applied.committed.map((c) => c.op),
      inputCount: rebased.operations.length,
      preview: applied.deck,
      changes: applied.changes,
    });
    this.#issued.set(proposal, { version: this.#version, applied });
    return proposal;
  }

  #accepting: { proposal: Proposal; onCommit: CommitCallback } | undefined;

  /**
   * Accept through the editor's usual override, recording this commit before notifying listeners.
   * Overrides must delegate to super.accept with the same proposal. A no-op reports the current version.
   */
  acceptWithCommit(proposal: Proposal, onCommit: CommitCallback): TransactionResult {
    const previous = this.#accepting;
    this.#accepting = { proposal, onCommit };
    try {
      const result = this.accept(proposal);
      if (result.ok && this.#accepting)
        throw new OperationError("invalid-override", "Editor.accept did not delegate to super.accept with the same proposal.");
      return result;
    } finally {
      this.#accepting = previous;
    }
  }

  /**
   * Commit a proposal. One that this editor issued at the current version commits its preview as it was prepared, so
   * that derive hooks do not run again, and the transaction policy checks it once more. Any other proposal, including
   * one from another editor, is prepared again from its input, rebasing it if the document changed.
   */
  accept(proposal: Proposal): TransactionResult {
    this.#hookGuard.assertOutside();
    // Consume the callback before a listener can accept the same proposal again.
    const onCommit = this.#accepting?.proposal === proposal ? this.#accepting.onCommit : undefined;
    if (onCommit) this.#accepting = undefined;
    const current = this.#issued.get(proposal)?.version === this.#version ? proposal : this.propose(proposal.input);
    const prepared = this.#issued.get(current);
    if (!current.operations) {
      const errors: Diagnostic[] = [
        ...current.errors,
        ...current.conflicts.map((c) => ({
          severity: "error" as const,
          code: c.code,
          message: c.message,
          path: ["operations", c.index],
        })),
      ];
      return { ok: false, errors };
    }
    return this.#transact(
      {
        operations: current.operations,
        origin: proposal.input.origin ?? "llm",
        ...(proposal.input.label !== undefined ? { label: proposal.input.label } : {}),
      },
      onCommit,
      prepared?.version === this.#version ? prepared.applied : undefined,
    );
  }

  /**
   * 履歴まで確定した後に通知する。購読者の例外は編集の結果に影響させない。
   * 通知の中で編集されたときは、今の通知を全購読者へ届けてから次を届け、どの購読者にも版の順に見せる。
   */
  #notify(event: ChangeEvent): void {
    this.#pendingEvents.push(event);
    if (this.#notifying) return;
    this.#notifying = true;
    try {
      for (let next = this.#pendingEvents.shift(); next; next = this.#pendingEvents.shift()) this.#deliver(next);
    } finally {
      this.#notifying = false;
    }
  }

  #deliver(event: ChangeEvent): void {
    for (const listener of this.#listeners) {
      try {
        listener(event);
      } catch (error) {
        try {
          this.#onListenerError(error, event);
        } catch (reportError) {
          reportListenerError(reportError, event);
        }
      }
    }
  }

  /** Calls checkTransaction. A throw, or a result that is not a list of diagnostics, becomes an error that stops the commit. */
  #check(
    applied: { deck: Deck; committed: CommittedOperation[]; changes: Changes },
    kind: TransactionCheck["kind"],
    origin: string,
  ): Diagnostic[] {
    const failed = (reason: string): Diagnostic[] => [
      { severity: "error", code: "transaction-check", message: `Change validation failed: ${reason}`, path: [] },
    ];
    try {
      const result = this.#hookGuard.run(() =>
        this.#checkTransaction(
          freezeSnapshot({
            before: this.#deck,
            after: freezeSnapshot(applied.deck),
            operations: applied.committed.map((c) => c.op),
            changes: applied.changes,
            origin,
            kind,
          }),
        ),
      );
      if (!Array.isArray(result) || !result.every((d) => d?.severity === "error" || d?.severity === "warning"))
        return failed("Return an array of diagnostics.");
      return copyJson(result);
    } catch (error) {
      return failed(error instanceof OperationError ? error.message : String(error));
    }
  }

  #operationsSince(version: number): CommittedOperation[] | null {
    if (version === this.#version) return [];
    if (version > this.#version) return null;
    const first = this.#log[0];
    if (!first || first.version > version + 1) return null;
    return this.#log.filter((e) => e.version > version).flatMap((e) => e.operations);
  }

  /**
   * Apply operations and what they imply. "edit" runs the built-in rules (RULES) and then the derive hooks. "derived"
   * runs only the built-in rules, for the operations the hooks returned. "replay" applies the operations alone: undo
   * and redo replay a history entry, which already holds what the rules and hooks added, so that the document returns
   * to exactly its earlier state.
   * Replay skips the checks of extensions too: they passed each step on the way to that state, and a merged entry
   * replays several steps as one, which a check of extension transitions would judge as a single change.
   */
  #applyAll(deck: Deck, operations: Operation[], mode: "edit" | "derived" | "replay"): Applied | { ok: false; errors: Diagnostic[] } {
    let next = deck;
    let changes = emptyChanges();
    const committed: CommittedOperation[] = [];
    const applyEach = (each: readonly Operation[]) => {
      for (const op of each) {
        const result = applyOperation(next, op);
        next = result.deck;
        changes = mergeChanges(changes, result.changes);
        committed.push({ op, inverse: result.inverse });
      }
    };
    for (const [i, op] of operations.entries()) {
      try {
        applyEach([op]);
      } catch (e) {
        if (!(e instanceof OperationError)) throw e;
        return { ok: false, errors: [{ severity: "error", code: e.code, message: e.message, path: ["operations", i] }] };
      }
    }
    let hookChanges = changes;
    if (mode !== "replay")
      try {
        for (const rule of RULES) {
          applyEach(rule.derive(deck, next, { operations, changes }));
          if (!rule.hiddenFromHooks) hookChanges = changes;
        }
      } catch (error) {
        // 利用者の操作で起きる失敗だけを診断にする。実装の不具合は隠さない。
        if (!(error instanceof OperationError)) throw error;
        return { ok: false, errors: [{ severity: "error", code: error.code, message: error.message, path: [] }] };
      }
    // The previous version is valid, so a change that does not reach every slide needs only the changed slides checked,
    // and a change of the order alone keeps every slide and setting as they were checked. The slides to check are those
    // whose objects changed, whatever the changes name.
    const diagnostics =
      changes.scope === "order"
        ? []
        : changes.scope === "all"
          ? validateDeck(next, this.validation)
          : validateSlideChanges(next, changedSlideIds(deck, next), deck, this.validation);
    // Freeze the result first, so the registry remembers the checks of new data, such as that of setCustomData, for
    // later edits that keep it. The result is frozen when it is committed anyway.
    next = freezeSnapshot(next);
    try {
      if (mode !== "replay") diagnostics.push(...this.#hookGuard.run(() => this.extensions.check(deck, next, operations)));
    } catch (error) {
      return {
        ok: false,
        errors: [
          {
            severity: "error",
            code: error instanceof OperationError ? error.code : "extension-check",
            message: error instanceof OperationError ? error.message : `Extension validation failed: ${String(error)}`,
            path: [],
          },
        ],
      };
    }
    const errors = diagnostics.filter((d) => d.severity === "error");
    if (errors.length) return { ok: false, errors };
    if (mode === "edit") {
      let extra: Operation[];
      try {
        const derived = this.#hookGuard.run(() => this.#deriveOperations(freezeSnapshot(next), freezeSnapshot(hookChanges), deck));
        // The registry checked the operations of the extensions. Check the host's, and point each error at its place
        // after them in the derived operations.
        const offset = derived.extensions.length;
        const invalid = validateOperations(derived.host, this.validation);
        if (invalid.length)
          return {
            ok: false,
            errors: invalid.map(({ path: [, index, ...rest], ...d }) => ({ ...d, path: ["operations", offset + Number(index), ...rest] })),
          };
        extra = freezeSnapshot([...derived.extensions, ...copyJson(derived.host)]);
      } catch (error) {
        return {
          ok: false,
          errors: [
            {
              severity: "error",
              code: "derived-operation",
              message: `Could not generate additional operations: ${error instanceof OperationError ? error.message : String(error)}`,
              path: [],
            },
          ],
        };
      }
      if (extra.length) {
        const result = this.#applyAll(next, extra, "derived");
        if (!result.ok) return result;
        return {
          ...result,
          committed: [...committed, ...result.committed],
          changes: mergeChanges(changes, result.changes),
          warnings: [...diagnostics, ...result.warnings],
        };
      }
    }
    return { ok: true, deck: next, committed, changes, warnings: diagnostics };
  }

  #commit(
    applied: Applied,
    kind: ChangeEvent["kind"],
    origin: string,
    mergeKey?: string,
  ):
    | { ok: true; forward: Operation[]; inverse: Operation[]; event: ChangeEvent; public: TransactionResult }
    | { ok: false; errors: Diagnostic[] } {
    const checked = kind === "transact" ? this.#check(applied, "transact", origin) : [];
    const rejected = checked.filter((d) => d.severity === "error");
    if (rejected.length) return { ok: false, errors: rejected };
    const warnings = [...applied.warnings, ...checked];
    const before = this.#deck;
    this.#deck = freezeSnapshot(applied.deck);
    if (kind !== "transact")
      this.#followDrawing(this.#deck, { before, operations: applied.committed.map((c) => c.op), changes: applied.changes });
    this.#version++;
    this.#log.push({ version: this.#version, operations: applied.committed });
    if (this.#log.length > this.#logLimit) this.#log.shift();
    // 逆操作は、後ろの操作から順に取り消す。
    const inverse = applied.committed.toReversed().flatMap((c) => c.inverse);
    const event: ChangeEvent = freezeSnapshot({
      version: this.#version,
      kind,
      origin,
      changes: applied.changes,
      operations: applied.committed.map((c) => c.op),
      ...(mergeKey ? { mergeKey } : {}),
    });
    return {
      ok: true,
      inverse,
      forward: applied.committed.map((c) => c.op),
      event,
      public: { ok: true, version: this.#version, changes: applied.changes, diagnostics: warnings },
    };
  }
}

function reportListenerError(error: unknown, event: ChangeEvent): void {
  try {
    // Core の型を DOM / Node.js に依存させず、ホストにコンソールがあれば使う。
    const host = globalThis as { console?: { error(...args: unknown[]): void } };
    host.console?.error("Ptica: a change listener threw an error.", error, event);
  } catch {
    // ホスト側がログ出力を差し替えていても、確定済みの編集や残りの通知を妨げない。
  }
}

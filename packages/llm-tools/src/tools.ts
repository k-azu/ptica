import { checkValue, type ModelValidation } from "@ptica/core/validation";
// tool の実行。LLM の編集は Editor の提案（propose）として作り、ユーザーが承認するまで文書を変えない。

import {
  addConnector,
  addImage,
  addSection,
  addShape,
  addSlide,
  addStandardMaster,
  addTextBox,
  align,
  applyMasterLayout,
  applyOperation,
  applyTablePreset,
  type Conflict,
  changeTableAxis,
  checkFonts,
  createFrame,
  createMasterLayout,
  createShape,
  type Deck,
  type Diagnostic,
  degrees,
  deleteMasterLayout,
  deleteSection,
  deleteSlideMaster,
  distribute,
  distributeTableAxis,
  duplicateSlide,
  type Editor,
  type ExtensionRegistry,
  type FontCheckOptions,
  type Frame,
  findText,
  fitImage,
  groupElements,
  type ImageAsset,
  locateElement,
  mergeTableCells,
  moveBy,
  moveSection,
  type Operation,
  OperationError,
  type Proposal,
  type ProposalUnit,
  pasteTableTsv,
  points,
  removeSection,
  renameSection,
  reorderElements,
  replaceMatches,
  resetMasterLayout,
  resizeTableAxis,
  schemaErrors,
  setDefaultMasterLayout,
  setHeaderFooter,
  setPageNumbering,
  setParagraphStyle,
  setPlainText,
  setSlideHeaderFooter,
  setSlideNumberVisibility,
  setTableCellProps,
  setTextStyle,
  setTheme,
  slideTheme,
  splitTableCell,
  standardFontCatalog,
  type TextBody,
  type TextExtent,
  ungroupElements,
  upsertMasterLayout,
  upsertSlideMaster,
  validateOperations,
} from "@ptica/core/app-api";
import { attachedFrame, deriveTextBoxLayout, emptyChanges, imageSource, mergeChanges, tableCellsInRange } from "@ptica/core/engine";
import { OPERATIONS } from "@ptica/core/operations";
import type { Static, TSchema } from "typebox";
import { colorShorthand, contentColor } from "./content-format.ts";
import {
  ADVERTISED_EDITS,
  COMMANDS,
  type Command,
  GetEditSchemaInput,
  GetExtensionsInput,
  ProposeEditsInput,
  ProposeExtensionInput,
  ReadDeckInput,
  type Rect,
  toolDefinitions,
  WithdrawProposalInput,
} from "./definitions.ts";
import { type DesignCommand, designCommandSteps, expandDesignCommand } from "./design-content.ts";
import { editHelp, editLookup, searchEditHelp } from "./edit-help.ts";
import { expandLayout, type LayoutCommand, type SvgPreparer } from "./layout.ts";
import {
  type AcceptResult,
  type AcceptSelection,
  type ClosedProposalStatus,
  type PendingProposal,
  type ProposalAcceptance,
  type ProposalOutcome,
  type ProposalStatus,
  ProposalStore,
  type ProposalTarget,
  proposalMetadata,
} from "./proposal-store.ts";
import { pt, readPoints } from "./read-points.ts";
import { outline, overview, slideThemeSummary } from "./read-view.ts";
import { addTableContent, insertTableColumn, insertTableRow } from "./table-content.ts";
import { DECK_TOOL_ERRORS, DeckToolError, editError, fail } from "./tool-error.ts";
import { axisSize, paragraphStyleInput, tableCellInput, tableCellText, textStyleInput } from "./unit-format.ts";
import { updateContent } from "./update-content.ts";

type ExpandableCommand = Exclude<Command, DesignCommand>;

export interface ToolResult {
  /** The JSON text of the result or of the error, for a language model. */
  content: string;
  isError: boolean;
}

/** The result of a call for a host: its value, or the error that tells the agent why the call failed. */
export type ToolOutcome = { ok: true; value: unknown } | { ok: false; error: DeckToolError };

export type LayoutResolver = (deck: Deck, command: LayoutCommand) => Promise<Operation[]>;

export interface DeckToolsOptions {
  /** ブラウザの実測。作成・編集後の再配置に使う（単位はEMU）。 */
  measureText?: (deck: Deck, body: TextBody, width: number) => TextExtent;
  /** 提案ができたときに呼ぶ（差分の表示など）。 */
  onProposal?: (pending: PendingProposal) => void;
  /**
   * Called once when a proposal leaves the pending ones, with the reason: accepted, rejected or replaced by a revision.
   * A view closes its preview here, whichever way the proposal was decided. For an accepted proposal it comes after the
   * Editor has told its listeners about the change. The store has finished the change when it calls this: a revision is
   * already pending when the proposal it replaces is reported, before onProposal reports the revision, and every step
   * of a chain that closes with its base has closed when the first of them is reported.
   */
  onProposalClosed?: (id: string, status: ClosedProposalStatus) => void;
  /** 保持する読み取り時の文書の数。これより古い版をもとにした提案は、読み直しを求める。 */
  snapshotLimit?: number;
  /** 対応フォントの一覧と、文書を開くと想定するPowerPointの環境。省略時は標準の一覧。 */
  fonts?: FontCheckOptions;
  /** SVGの内容（content type: svg）を受け付けるホストが、原本と代替画像を登録する。省略時はSVGを作れない。 */
  prepareSvg?: SvgPreparer;
  /**
   * propose_editsのinsertAssetを通してよい画像か。ホストが実際に読み込んで中身を持っている画像だけを認める。
   * LLMが書いたuri・寸法だけの登録やdata URLは、中身がない・安全化されていないため拒否する。省略時はすべて拒否する。
   */
  acceptAsset?: (asset: ImageAsset) => boolean;
  /**
   * 新しい提案のID。複数の文書を開くホストが、文書をまたいで一意なIDを振るときに渡す（AIが別の文書の提案を
   * 取り違えて指さないようにする）。省略時は p1, p2, … をこの道具の中で振る。
   */
  proposalId?: () => string;
  /**
   * The clock that times a proposal's arrival, in milliseconds since the epoch, as a review screen shows it. The
   * default is Date.now; a test passes its own so that what it checks does not depend on when it runs.
   */
  now?: () => number;
}

export interface DeckTools {
  readonly definitions: ReturnType<typeof toolDefinitions>;
  /** Call a tool and return its result or its error as JSON for a language model. */
  execute(name: string, input: unknown): ToolResult;
  /**
   * For a host that measures text in another process. A change of the document during the measurement makes no
   * proposal.
   */
  executeAsync(
    name: string,
    input: unknown,
    resolveLayout: LayoutResolver,
    resolveProposal?: (id: string) => Promise<Proposal>,
  ): Promise<ToolResult>;
  /** Call a tool for a host, which passes the result on without reading it back from JSON. */
  run(name: string, input: unknown): ToolOutcome;
  /** run, measuring as executeAsync does. An exception from resolveLayout or resolveProposal is thrown as it is. */
  runAsync(
    name: string,
    input: unknown,
    resolveLayout: LayoutResolver,
    resolveProposal?: (id: string) => Promise<Proposal>,
  ): Promise<ToolOutcome>;
  /** 承認を待っている提案。 */
  pending(): PendingProposal[];
  /**
   * A pending proposal rebased on the current version of the document, as it would be accepted now. When the document
   * changed since the proposal was made, its preview shows those changes too. A proposal that no longer applies has no
   * preview and lists its conflicts. The variant names the alternative to read; the default is the first one that applies.
   * Throws when the proposal is not pending.
   */
  proposal(id: string, variant?: number): Proposal;
  /**
   * Accept a pending proposal and commit it to the Editor. When the document changed since the proposal was made, it is
   * rebased first. The selection names the variant and the units the user chose, and goes into the recorded outcome.
   * Tools from createHostDeckTools refuse direct acceptance with accept-through-host.
   */
  accept(id: string, selection?: AcceptSelection): AcceptResult;
  /** Discard a pending proposal, with the user's comment. Throws while the host is accepting it. A proposal that was already decided stays as it is. */
  reject(id: string, options?: { comment?: string }): void;
  /** The units of a pending proposal's variant, which the user can accept one by one. Throws when it is not pending. */
  proposalUnits(id: string, variant?: number): ProposalUnit[];
  /** The other pending proposals, outside this one's own chain, that change content this one also changes. */
  proposalOverlaps(id: string): string[];
  /** What the user decided about the proposals the store remembers, newest first, except those a revision replaced. */
  proposalOutcomes(limit?: number): ProposalOutcome[];
  /** 提案の状態。終わった提案は直近の一定数だけ理由を覚える。 */
  proposalStatus(id: string): ProposalStatus;
  /** The error that tells an agent the state of the proposal, with its code and the proposal. */
  proposalError(id: string): DeckToolError;
  /**
   * 部分修正で置き換わった提案を、最新の置き換え先までたどったID。置き換わっていなければそのまま返す。
   * 読み取り・検査・描画だけに使い、承認や部分修正には使わない（古いIDでの確定を防ぐ）。
   */
  latestProposal(id: string): string;
  /**
   * 読み取り・検査・描画の対象にする文書。置き換え先をたどり、未承認なら現在の版へ載せ直した案、
   * 承認済みなら承認した直後の文書を返す。ユーザーの承認とAIの確認が前後しても同じ内容を確かめられる。
   */
  proposalTarget(id: string): ProposalTarget | DeckToolError;
}

/** Keep the host controls private and expose only tools to clients. */
export interface HostDeckTools {
  readonly tools: DeckTools;
  /** Append measurement operations to this proposal on its current version, for the same selection it will commit. */
  prepare(id: string, extra: Operation[], selection?: AcceptSelection): Proposal;
  /** Prevent rejection and revision until the host finishes writing. Always release in a finally block. */
  beginAccept(id: string, selection?: AcceptSelection): ProposalAcceptance;
}

export function createDeckTools(editor: Editor, options: DeckToolsOptions = {}): DeckTools {
  return buildDeckTools(editor, options, false).tools;
}

/**
 * Create tools for a host that writes the prepared preview before committing the proposal.
 *
 * Such a host takes time to accept a proposal. It measures the proposal, writes the preview, and then commits it. Each
 * layer of the host marks the accept for the scope that it guards. No mark is a `ProposalStatus`, and the proposal stays
 * pending until the commit records it as accepted. The reference hosts keep these marks:
 *
 * | Layer               | Mark                       | Scope                    | Set when                       | Cleared when           |
 * | ------------------- | -------------------------- | ------------------------ | ------------------------------ | ---------------------- |
 * | `@ptica/llm-tools`  | `beginAccept`              | One proposal             | `beginAccept(id)` is called    | `release()` is called  |
 * | `@ptica/host-tools` | `DocumentSession` lock     | One document             | `accept` or `apply` starts     | It ends                |
 * | `@ptica/host-tools` | `DocumentSession` recovery | One document             | The commit after a write fails | The next `ingest`      |
 * | VS Code extension   | `ProposalDecisions`        | One document, all views  | An accept request arrives      | The accept ends        |
 * | VS Code webview     | `lock.localAccept`         | One view                 | The person clicks accept       | The extension replies  |
 * | VS Code webview     | `lock.hostAccept`          | One view                 | An `accepting` message arrives | `accepting` is null    |
 *
 * What each mark refuses, and why no other mark can take its place:
 *
 * - `beginAccept`: `tools.reject` throws, a revision fails with proposal-busy, and another `beginAccept` throws. The
 *   agent reaches the proposal through the tools, which cannot see the host's locks.
 * - The lock: another `accept` or `apply` fails with document-busy. It also guards `apply`, which has no proposal.
 * - The recovery: each `accept` and `apply` fails with resync-required. After a failed accept, its proposal stays
 *   reserved. The host wrote the preview and cannot take it back, so the recovery outlives the lock. `ingest` records
 *   the proposal as accepted when the host's document matches the preview. Otherwise the proposal is pending again.
 * - `ProposalDecisions`: a repeated accept of the proposal shares the result. Other decisions and the view's edits fail,
 *   including the view's undo, redo, and rename, which do not take the lock. The views learn of it from `accepting`.
 * - `lock.localAccept`: the view becomes inert, ignores Escape and the undo and redo keys, and shows the accept as
 *   running before the extension's first message arrives. Without it, the extension refuses an edit made in that
 *   time, and the view drops the edit.
 * - `lock.hostAccept`: the same for an accept that starts outside this view, such as from a command or another view.
 *
 * No mark refuses `ingest`. A change that reaches the host's document from outside, such as VS Code's undo or a reload
 * of the file, wins. The accept then fails with stale-measurement, stale-write, or resync-required.
 */
export function createHostDeckTools(editor: Editor, options: DeckToolsOptions = {}): HostDeckTools {
  return buildDeckTools(editor, options, true);
}

function buildDeckTools(editor: Editor, options: DeckToolsOptions, hostWrites: boolean): HostDeckTools {
  // Building the JSON Schemas of the tools takes tens of milliseconds, and hosts that only execute tools never need
  // them. Build them on first use and keep returning the same array.
  let built: ReturnType<typeof toolDefinitions> | undefined;
  const definitions = () => (built ??= toolDefinitions(editor.extensions));
  const store = new ProposalStore(editor, { ...options, hostWrites });

  const fontIssues = (deck: Deck) =>
    checkFonts(deck, options.fonts).map(({ code, font, message, targets }) => ({ code, font, message, ...(targets ? { targets } : {}) }));
  // 選べるフォントを用途別に示し、LLMが一覧から選べるようにする。
  const fontCatalog = () => {
    const catalog = options.fonts?.catalog ?? standardFontCatalog;
    return {
      latin: catalog.filter((font) => font.script === "latin").map((font) => font.family),
      eastAsian: catalog.filter((font) => font.script === "eastAsian").map((font) => font.family),
    };
  };
  function readDeck(input: Static<typeof ReadDeckInput>, prepared?: Proposal): unknown {
    store.remember();
    const {
      slideId,
      elementId,
      elementIds,
      includeElements,
      proposalId: requested,
      includePt,
      includeDesigns,
      includePalette,
      includeModel,
      includeFonts,
    } = input;
    // 同時に送られた部分修正の後でも置き換え先を、承認の後でも承認した内容を読めるようにする。
    const target = requested === undefined ? undefined : store.target(requested, prepared);
    if (target instanceof DeckToolError) return target;
    const deck = target?.deck ?? editor.deck;
    // Each result starts with the current version and, when it shows a proposal, the state of the proposal.
    const head = { version: editor.version, ...(target === undefined ? {} : proposalMetadata(target, editor.version)) };
    const designs = includeDesigns ? { masters: deck.masters ?? [], masterLayouts: deck.masterLayouts ?? [] } : {};
    if (elementId !== undefined && elementIds !== undefined) return fail("invalid-input", "Specify either elementId or elementIds.");
    if (elementIds !== undefined) {
      // 指定した要素だけを、スライドごとにまとめて返す。表のセル・独自要素の値は省略しない。
      const found = elementIds.map((id) => ({ id, at: locateElement(deck, id) }));
      const missing = found.filter(({ at }) => !at).map(({ id }) => id);
      if (missing.length) return fail("not-found", `Elements not found: ${missing.join(", ")}`, { elementIds: missing });
      const bySlide = new Map<number, NonNullable<ReturnType<typeof locateElement>>[]>();
      for (const { at } of found) bySlide.set(at!.slideIndex, [...(bySlide.get(at!.slideIndex) ?? []), at!]);
      const surfaces = [...bySlide].map(([index, items]) => {
        const { layout: _layout, ...surface } = deck.slides[index]!;
        return { ...surface, elements: items.map((item) => item.element) };
      });
      if (slideId !== undefined && surfaces.some((surface) => surface.id !== slideId))
        return fail("invalid-input", "Some elements belong to a different slide than slideId.", { slideId });
      // テーマはスライドごとに繰り返さず、使われているものを一度ずつ返す（pt.slides[].themeで参照）。
      const themes = new Map<string, ReturnType<typeof slideThemeSummary>>();
      const slideTheme = new Map<string, string>();
      for (const surface of surfaces) {
        const summary = slideThemeSummary(deck, deck.slides.find((s) => s.id === surface.id)!, !!includePalette);
        themes.set(summary.id, summary);
        slideTheme.set(surface.id, summary.id);
      }
      const view = readPoints(deck, surfaces, includeDesigns, { fullData: true });
      const parents = found.filter(({ at }) => at!.parentId).map(({ id, at }) => ({ elementId: id, parentId: at!.parentId }));
      return {
        ...head,
        themes: [...themes.values()],
        ...designs,
        ...(parents.length ? { parents } : {}),
        ...(includeModel ? { elements: found.map(({ at }) => at!.element) } : {}),
        ...(includeModel && !includePt
          ? {}
          : { pt: { ...view, slides: view.slides.map((slide) => ({ ...slide, theme: slideTheme.get(slide.id) })) } }),
      };
    }
    if (elementId !== undefined) {
      const found = locateElement(deck, elementId),
        slide = found && deck.slides[found.slideIndex];
      if (!found || !slide || (slideId !== undefined && slideId !== slide.id)) return fail("not-found", `Element not found: ${elementId}`);
      const { layout: _layout, ...surface } = slide;
      const view = readPoints(deck, [{ ...surface, elements: [found.element] }], includeDesigns, { fullData: true });
      return {
        ...head,
        slideId: slide.id,
        ...(includeModel ? { element: found.element } : {}),
        parentId: found.parentId,
        theme: slideThemeSummary(deck, slide, !!includePalette),
        ...designs,
        ...(includeModel && !includePt ? {} : { pt: view }),
      };
    }
    if (slideId === undefined) {
      // 確定文書の概要では、未承認の提案がまだ使えるか（更新で失効していないか）も返す。
      const waiting = store.pending();
      // Every decision the store remembers while the document is open: an agent that missed one cannot ask for it again.
      // The time the user's history shows is left out: an agent acts on what was decided, not on when.
      const outcomes = requested === undefined ? store.outcomes().map(({ at: _at, ...outcome }) => outcome) : [];
      const pending = {
        ...(requested === undefined && waiting.length
          ? {
              proposals: waiting.map((p) => {
                const state = store.status(p.id) as ProposalStatus & { version: number };
                const overlaps = store.overlapsWith(p.id);
                return {
                  id: p.id,
                  label: p.label,
                  status: state.status,
                  version: state.version,
                  ...(p.request !== undefined ? { request: p.request } : {}),
                  ...(p.summary !== undefined ? { summary: p.summary } : {}),
                  ...(p.variants.length > 1 ? { variants: p.variants.map((variant) => variant.label) } : {}),
                  ...(p.after !== undefined ? { after: p.after } : {}),
                  ...(overlaps.length ? { overlapsWith: overlaps } : {}),
                  ...(state.status === "needs-rebuild"
                    ? { cause: state.cause, ...(state.conflicts.length ? { conflicts: state.conflicts } : {}) }
                    : {}),
                };
              }),
            }
          : {}),
        ...(outcomes.length ? { outcomes } : {}),
      };
      const issues = fontIssues(deck);
      // 要素の一覧とptを両方求められたら、要素はptだけに返し、slidesは目次にする（同じ要素を2回返さない）。
      const { version: _, ...summary } =
        includeElements && !includePt
          ? outline(deck, editor.version, { palette: !!includePalette, extensions: editor.extensions })
          : overview(deck, editor.version, !!includePalette);
      return {
        ...head,
        ...summary,
        ...(includeFonts ? { fontCatalog: fontCatalog() } : {}),
        ...(issues.length ? { fontIssues: issues } : {}),
        ...designs,
        ...pending,
        ...(includePt ? { pt: readPoints(deck, deck.slides, includeDesigns, { cells: false }) } : {}),
      };
    }
    const slide = deck.slides.find((s) => s.id === slideId);
    if (!slide) return fail("not-found", `Slide not found: ${slideId}`, { slideIds: deck.slides.map((s) => s.id) });
    // 正本の全内容は大きく（全文字列の書式を既定値まで含む）、会話の毎ターンに残るので、求められたときだけ返す。
    // 既定は作成・編集と同じptの要約（表のセル・独自要素の値を含む）。
    return {
      ...head,
      ...(includeModel ? { slide } : { slideId: slide.id }),
      // 要素の色はテーマの参照のまま返すので、解決に使う配色（とincludePaletteなら濃淡の一覧）を添える。
      theme: slideThemeSummary(deck, slide, !!includePalette),
      ...designs,
      ...(includeModel && !includePt ? {} : { pt: readPoints(deck, [slide], includeDesigns) }),
    };
  }

  function* proposeEdits(input: unknown): Generator<ExpansionStep, unknown, Operation[]> {
    const parsed = parse(ProposeEditsInput, input);
    if (parsed instanceof DeckToolError) return parsed;
    const { baseVersion, label, edits, proposalId, request, summary, after, variants } = parsed;
    if (!edits?.length && !variants?.length)
      return fail("invalid-input", "Supply edits, or variants with the alternatives the user chooses between, or both.");
    if (after !== undefined && proposalId !== undefined)
      return fail("invalid-input", "A revision keeps the proposal it builds on. Send proposalId without after.");
    const revised = proposalId === undefined ? undefined : store.revision(proposalId, baseVersion);
    if (revised instanceof DeckToolError) return revised;
    const base = after === undefined ? undefined : store.continuation(after, baseVersion);
    if (base instanceof DeckToolError) return base;
    const source = revised ?? base;
    const dropped = revised?.dropped ?? [];
    const start = source ? undefined : store.base(baseVersion);
    if (!source && !start)
      return fail("base-unavailable", `Version ${baseVersion} is unavailable. Read the deck again with read_deck before proposing edits.`, {
        version: editor.version,
      });
    // Each branch becomes one variant of the proposal: the revision's variants, or one per alternative sent here. A
    // continuation keeps its own operations apart, with the document they apply to (see ProposalStore.continuation).
    type Branch = {
      label: string;
      deck: Deck;
      operations: Operation[];
      priorChanges: ReturnType<typeof emptyChanges>;
      own?: { start: Deck; operations: Operation[] };
    };
    const branches: Branch[] = source
      ? source.variants.map((variant, i) => ({
          label: variants?.[i]?.label ?? variant.label,
          deck: variant.deck,
          operations: variant.operations,
          priorChanges: variant.changes,
          ...(base
            ? { own: { start: variant.deck, operations: [] } }
            : variant.continuation
              ? { own: { start: variant.continuation.start, operations: [...variant.continuation.own] } }
              : {}),
        }))
      : (variants ?? [{ label: "", edits: [] }]).map((variant) => ({
          label: variant.label,
          deck: start!,
          operations: [],
          priorChanges: emptyChanges(),
        }));
    // A continuation with alternatives starts each of them from the same base proposal.
    if (base && variants && variants.length > 1)
      while (branches.length < variants.length)
        branches.push({ ...branches[0]!, label: variants[branches.length]!.label, own: { start: branches[0]!.deck, operations: [] } });
    if (variants && variants.length !== branches.length) {
      const count = (n: number) => `${n} ${n === 1 ? "alternative" : "alternatives"}`;
      const left = dropped.length
        ? ` ${dropped.map((name) => JSON.stringify(name)).join(", ")} no longer ${dropped.length === 1 ? "applies" : "apply"} and ${dropped.length === 1 ? "is" : "are"} left out.`
        : "";
      return fail(
        "invalid-input",
        `Proposal ${proposalId} has ${count(branches.length)} to extend.${left} Send ${branches.length} in variants, one for each of them in order.`,
      );
    }

    const results: { label: string; proposal: Proposal; changes: ReturnType<typeof emptyChanges>; own?: Branch["own"] }[] = [];
    for (const [branch, { label: variantLabel, deck: from, operations: prior, priorChanges, own: priorOwn }] of branches.entries()) {
      const list = [...(edits ?? []), ...(variants?.[branch]?.edits ?? [])];
      // Where an edit of this branch sits in the call, so that a refusal names the argument the agent sent.
      const inVariant = (index: number) => index - (edits?.length ?? 0);
      const at = (index: number): (string | number)[] =>
        inVariant(index) < 0 ? ["edits", index] : ["variants", branch, "edits", inVariant(index)];
      const where = (index: number) => (inVariant(index) < 0 ? `edits[${index}]` : `variants[${branch}].edits[${inVariant(index)}]`);
      let deck = from;
      // Each command expands into operations on the document that the edits before it made.
      const operations: Operation[] = [...prior];
      const own = priorOwn ? { start: priorOwn.start, operations: [...priorOwn.operations] } : undefined;
      let changes = emptyChanges();
      for (const [index, input] of list.entries()) {
        const asset =
          (input as { type?: unknown; asset?: ImageAsset } | null)?.type === "insertAsset"
            ? (input as { asset: ImageAsset }).asset
            : undefined;
        if (asset && !options.acceptAsset?.(asset))
          return fail(
            "asset-not-imported",
            `${where(index)}: direct image registration is unavailable. Use addContent with an image path on supported hosts, svg for diagrams or icons, or assetId for a registered image.`,
            { index },
          );
      }
      for (const [index, input] of list.entries()) {
        const edit = shorthand(input);
        const misplaced = misplacedSlide(deck, input, at(index));
        if (misplaced) return fail("invalid-input", "Invalid edit.", { diagnostics: [misplaced] });
        const diagnostics = validateEdit(edit, at(index), editor.validation);
        if (diagnostics.length) {
          const type = edit && typeof edit === "object" && "type" in edit ? edit.type : undefined;
          const recovery = editLookup(type, editor.extensions);
          return fail(
            "invalid-input",
            recovery.alternatives ? "Invalid edit. See alternatives for supported operations and examples." : "Invalid edit.",
            { diagnostics, ...recovery },
          );
        }
        try {
          const command = edit as Command | Operation;
          const ops =
            command.type === "addDesignContent" || command.type === "updateDesignContent" || command.type === "removeDesignElement"
              ? yield* designCommandSteps(deck, command)
              : yield { deck, edit: command };
          for (const op of ops) {
            const applied = applyOperation(deck, op);
            deck = applied.deck;
            changes = mergeChanges(changes, applied.changes);
          }
          operations.push(...ops);
          own?.operations.push(...ops);
        } catch (error) {
          // A missing target or a value out of range goes back to the agent to correct. Anything else is a fault here.
          if (!(error instanceof OperationError)) throw error;
          // A revision applies after the edits of the proposal. Say so when the agent sends an operation it already made.
          const resent =
            source !== undefined && error.code === "duplicate-id"
              ? ". Revisions append to the pending proposal. Send only new changes and omit operations already included."
              : "";
          // A proposal on an old version lacks the changes accepted since, such as added elements. Name the latest version.
          const stale =
            source === undefined && baseVersion !== editor.version
              ? `. baseVersion ${baseVersion} predates accepted changes. The current version is ${editor.version}. To continue from an accepted proposal, call read_deck and propose with baseVersion ${editor.version}.`
              : "";
          return refusedEdit(error, `Cannot apply ${where(index)}: ${error.message}${resent}${stale}`, {
            index,
            ...(stale ? { latestVersion: editor.version } : {}),
          });
        }
      }

      // The proposal may have changed while this revision was measured.
      const refusal = source?.refusal();
      if (refusal) return refusal;
      if (options.measureText) {
        try {
          const measured = deriveTextBoxLayout(deck, mergeChanges(priorChanges, changes), (body, width, slideId) => {
            const slide = deck.slides.find((s) => s.id === slideId);
            return options.measureText!(slide ? { ...deck, theme: slideTheme(deck, slide) } : deck, body, width);
          });
          operations.push(...measured);
          own?.operations.push(...measured);
        } catch (error) {
          if (error instanceof OperationError) return refusedEdit(error, error.message);
          throw error;
        }
      }
      const proposal = editor.propose({ baseVersion, operations, origin: "llm", label });
      if (proposal.conflicts.length) {
        return fail("edit-conflict", DECK_TOOL_ERRORS["edit-conflict"], {
          conflicts: proposal.conflicts.map((c) => describeConflict(c, operations)),
          version: editor.version,
        });
      }
      if (proposal.errors.length) return fail("invalid-document", "Cannot apply the proposal.", { diagnostics: proposal.errors });
      results.push({
        label: variantLabel,
        proposal,
        changes,
        ...(own ? { own } : {}),
      });
    }
    const first = results[0]!;
    const pending = store.add({
      label,
      variants: results.map(({ label: variantLabel, proposal, own }) => ({
        label: variantLabel,
        proposal,
        ...(own ? { continuation: { start: own.start, own: own.operations } } : {}),
      })),
      ...(request !== undefined ? { request } : {}),
      ...(summary !== undefined ? { summary } : {}),
      ...(after !== undefined ? { after } : {}),
      ...(proposalId !== undefined ? { replaces: proposalId } : {}),
    });
    const { proposal, changes } = first;
    // 提案で新たに置き換わりうるフォントを使ったときだけ知らせる。元からある問題は read_deck の fontIssues で返す。
    const known = new Set(fontIssues(editor.deck).map((issue) => `${issue.code}\n${issue.font}`));
    const added = proposal.preview ? fontIssues(proposal.preview).filter((issue) => !known.has(`${issue.code}\n${issue.font}`)) : [];
    const operations = proposal.input.operations;
    const inserted = new Set(
      operations.slice(branches[0]!.operations.length).flatMap((op) => (op.type === "insertSlide" ? [op.slide.id] : [])),
    );
    const addedSlides =
      inserted.size && proposal.preview
        ? proposal.preview.slides
            .filter((s) => inserted.has(s.id))
            .map((s) => ({ slideId: s.id, masterLayoutId: s.masterLayoutId ?? null }))
        : [];
    return {
      version: proposal.version,
      proposalId: pending.id,
      status: "pending",
      note: "The document changes when the user accepts the proposal.",
      ...(after !== undefined ? { after } : {}),
      ...(addedSlides.length ? { addedSlides } : {}),
      changes: { slides: proposal.changes.slides, elements: proposal.changes.elements },
      ...(results.length > 1
        ? {
            variants: results.map(({ label: variantLabel, proposal: variant }) => ({
              label: variantLabel,
              changes: { slides: variant.changes.slides, elements: variant.changes.elements },
            })),
          }
        : {}),
      ...(proposalId !== undefined ? { revisionChanges: { slides: changes.slides, elements: changes.elements } } : {}),
      ...(dropped.length ? { droppedVariants: dropped } : {}),
      ...(added.length ? { fontIssues: added } : {}),
    };
  }

  const expandEdit = (deck: Deck, edit: ExpandableCommand | Operation): Operation[] =>
    isCommand(edit) ? expand(deck, edit, options, editor.extensions, editor.validation) : [edit];
  /** The tools by name. Each returns its result, or the DeckToolError of a call that failed. */
  const handlers: Record<string, (input: unknown) => unknown> = {
    read_deck(input) {
      const parsed = parse(ReadDeckInput, input ?? {});
      return parsed instanceof DeckToolError ? parsed : readDeck(parsed);
    },
    propose_edits(input) {
      return runSteps(proposeEdits(input), ({ deck, edit }) => expandEdit(deck, edit));
    },
    withdraw_proposal(input) {
      const parsed = parse(WithdrawProposalInput, input);
      if (parsed instanceof DeckToolError) return parsed;
      const refusal = store.withdraw(parsed.proposalId, parsed.reason);
      if (refusal) return refusal;
      return { proposalId: parsed.proposalId, status: "withdrawn", version: editor.version };
    },
    get_edit_schema(input) {
      const parsed = parse(GetEditSchemaInput, input ?? {});
      if (parsed instanceof DeckToolError) return parsed;
      const { type, extension, command, query } = parsed;
      if (query !== undefined) {
        if (type !== undefined || extension !== undefined || command !== undefined || !query.trim())
          return fail("invalid-input", "Supply query alone and describe one task.");
        return {
          query,
          ...searchEditHelp(query, editor.extensions),
          note: "Pass example as an item in propose_edits.edits. Use existing IDs from read_deck and choose unused IDs for new elements.",
        };
      }
      if (command !== undefined && (type !== undefined || extension !== undefined))
        return fail("invalid-input", "Supply command separately from type or extension.");
      if (extension !== undefined && type !== undefined && type !== "addContent")
        return fail("invalid-input", "With extension, omit type or set it to addContent.");
      const help = editHelp({ type, extension, command }, editor.extensions, editor.validation);
      if (help) return help;
      if (extension !== undefined || command !== undefined)
        return fail(
          "unknown-edit",
          "This host has no matching creation extension or extension command.",
          editLookup(undefined, editor.extensions),
        );
      const recovery = editLookup(type, editor.extensions);
      return fail(
        "unknown-edit",
        recovery.alternatives ? "Unknown operation. See alternatives for examples." : "Unknown operation. Omit type to list operations.",
        recovery,
      );
    },
    get_extensions(input) {
      const parsed = parse(GetExtensionsInput, input ?? {});
      if (parsed instanceof DeckToolError) return parsed;
      return {
        elements: editor.extensions.capabilities(),
        creatable: editor.extensions.creatable(),
        commands: editor.extensions.commands(),
        diagnostics: editor.extensions.diagnostics(editor.deck),
      };
    },
    propose_extension(input) {
      const value = parse(ProposeExtensionInput, input, "Invalid extension proposal input.");
      if (value instanceof DeckToolError) return value;
      // A revision runs the command on each variant of the pending proposal, rebased on the current version, and
      // appends to each variant the edits the command made on it.
      const revised = value.proposalId === undefined ? undefined : store.revision(value.proposalId, value.baseVersion);
      if (revised instanceof DeckToolError) return revised;
      const start = revised ? undefined : store.base(value.baseVersion);
      const decks = revised ? revised.variants.map((variant) => variant.deck) : start ? [start] : [];
      if (!decks.length)
        return fail("base-unavailable", "Version unavailable. Read the deck again with read_deck.", { version: editor.version });
      const commands = editor.extensions.commands().map(({ name }) => name);
      if (!commands.includes(value.command)) {
        const message = `No extension command is named ${value.command}. Add custom elements with addContent in propose_edits.`;
        return fail("unknown-edit", message, { commands });
      }
      const edits: Operation[][] = [];
      for (const [i, deck] of decks.entries()) {
        let made: Operation[];
        try {
          made = editor.command(value.command, value.arguments, deck);
        } catch (error) {
          const message = error instanceof Error ? error.message : String(error);
          return fail("extension-command-failed", `Cannot execute the extension command: ${message}`);
        }
        if (!made.length) {
          const on = decks.length > 1 ? ` on alternative ${JSON.stringify(revised!.variants[i]!.label)}` : "";
          return fail("no-changes", `The extension command made no changes${on} with these arguments.`);
        }
        edits.push(made);
      }
      return call("propose_edits", {
        baseVersion: value.baseVersion,
        ...(value.proposalId !== undefined ? { proposalId: value.proposalId } : {}),
        label: value.label,
        ...(revised && revised.variants.length > 1
          ? { variants: revised.variants.map((variant, i) => ({ label: variant.label, edits: edits[i] })) }
          : { edits: edits[0] }),
      });
    },
  };
  const call = (name: string, input: unknown): unknown =>
    Object.hasOwn(handlers, name)
      ? handlers[name]!(input)
      : fail("unknown-tool", `Unknown tool: ${name}`, { tools: definitions().map((t) => t.name) });
  /** call, measuring layouts with resolveLayout and reading proposals that resolveProposal prepares. */
  async function callAsync(
    name: string,
    input: unknown,
    resolveLayout: LayoutResolver,
    resolveProposal?: (id: string) => Promise<Proposal>,
  ): Promise<unknown> {
    if (name === "read_deck" && resolveProposal) {
      const parsed = parse(ReadDeckInput, input ?? {});
      if (parsed instanceof DeckToolError) return parsed;
      const id = parsed.proposalId === undefined ? undefined : store.latest(parsed.proposalId);
      if (id !== undefined) {
        if (!store.isPending(id)) return readDeck(parsed);
        return readDeck(parsed, await resolveProposal(id));
      }
    }
    if (name !== "propose_edits") return call(name, input);
    const version = editor.version;
    return runSteps(proposeEdits(input), ({ deck, edit }) => {
      if (!isLayoutCommand(edit)) return expandEdit(deck, edit);
      return resolveLayout(deck, edit).then((operations) => {
        if (editor.version !== version)
          throw editError("stale-measurement", "The document changed during measurement. Read it again and resubmit.");
        return operations;
      });
    });
  }
  const tools: DeckTools = {
    get definitions() {
      return definitions();
    },
    execute: (name, input) => toolResult(call(name, input)),
    executeAsync: async (...args) => toolResult(await callAsync(...args)),
    run: (name, input) => outcome(call(name, input)),
    runAsync: async (...args) => outcome(await callAsync(...args)),
    pending: () => store.pending(),
    proposal: (id, variant) => store.proposal(id, variant),
    accept: (id, selection) => store.accept(id, selection),
    reject: (id, options) => store.reject(id, options),
    proposalUnits: (id, variant) => store.units(id, variant),
    proposalOverlaps: (id) => store.overlapsWith(id),
    proposalOutcomes: (limit) => store.outcomes(limit),
    proposalStatus: (id) => store.status(id),
    proposalError: (id) => store.error(id),
    latestProposal: (id) => store.latest(id),
    proposalTarget: (id) => store.target(id),
  };
  return {
    tools,
    prepare: (id, extra, selection) => store.prepare(id, extra, selection),
    beginAccept: (id, selection) => store.beginAccept(id, selection),
  };
}

/** One edit of propose_edits, with the document as the edits before it left it, to expand into operations. */
type ExpansionStep = { deck: Deck; edit: ExpandableCommand | Operation };

/**
 * Runs propose_edits to its result. Each step gets the operations that expand returns for its edit, and an error that
 * expand throws goes back into the step, which reports the refused edit. The run stays synchronous until expand returns a
 * promise, so a host that measures nothing gets its result at once.
 */
function runSteps<T>(task: Generator<ExpansionStep, T, Operation[]>, expand: (step: ExpansionStep) => Operation[]): T;
function runSteps<T>(
  task: Generator<ExpansionStep, T, Operation[]>,
  expand: (step: ExpansionStep) => Operation[] | Promise<Operation[]>,
): T | Promise<T>;
function runSteps<T>(
  task: Generator<ExpansionStep, T, Operation[]>,
  expand: (step: ExpansionStep) => Operation[] | Promise<Operation[]>,
): T | Promise<T> {
  const resume = (next: () => IteratorResult<ExpansionStep, T>): T | Promise<T> => {
    let step = next();
    while (!step.done) {
      let operations: Operation[] | Promise<Operation[]>;
      try {
        operations = expand(step.value);
      } catch (error) {
        step = task.throw(error);
        continue;
      }
      if (operations instanceof Promise)
        return operations.then(
          (value) => resume(() => task.next(value)),
          (error: unknown) => resume(() => task.throw(error)),
        );
      step = task.next(operations);
    }
    return step.value;
  };
  return resume(() => task.next());
}

/** An edit that core, an extension or the expansion of a command refused, with the code of its error. */
function refusedEdit(error: OperationError, message: string, details: Record<string, unknown> = {}): DeckToolError {
  return new DeckToolError({ error: message, ...details, code: error.code });
}

/** The JSON of a result for a language model. The only place where a tool error becomes text. */
function toolResult(result: unknown): ToolResult {
  return result instanceof DeckToolError
    ? { content: JSON.stringify(result.body), isError: true }
    : { content: JSON.stringify(result), isError: false };
}

function outcome(result: unknown): ToolOutcome {
  return result instanceof DeckToolError ? { ok: false, error: result } : { ok: true, value: result };
}

/** The diagnostics of input that does not match the schema, or undefined when it matches. */
function check(schema: TSchema, input: unknown, prefix: (string | number)[] = []): Diagnostic[] | undefined {
  return checkValue(schema, input) ? undefined : schemaErrors(schema, input, "invalid-input", prefix);
}

/** The input as the type of its schema, or an invalid-input error with the diagnostics that show what to fix. */
function parse<T extends TSchema>(schema: T, input: unknown, message = "Invalid input."): Static<T> | DeckToolError {
  const diagnostics = check(schema, input);
  return diagnostics ? fail("invalid-input", message, { diagnostics }) : (input as Static<T>);
}

/** The commands whose text a host measures in executeAsync. The type makes every LayoutCommand one of them. */
const LAYOUT_COMMANDS: Record<LayoutCommand["type"], true> = {
  composeSlide: true,
  addContent: true,
  reflowSlide: true,
  updateLayout: true,
  fitText: true,
};

function isLayoutCommand(edit: ExpandableCommand | Operation): edit is LayoutCommand {
  return Object.hasOwn(LAYOUT_COMMANDS, edit.type);
}

function isCommand(edit: unknown): edit is Command {
  return typeof edit === "object" && edit !== null && Object.hasOwn(COMMANDS, (edit as { type?: unknown }).type as string);
}

/** slideIdを持たず、要素からスライドが決まる操作と、その要素を指す項目。 */
const SLIDE_FROM_ELEMENT: Record<string, string> = { updateContent: "elementId", addConnector: "startId" };

/**
 * LLMが高水準の操作と同じ書き方で低水準の操作を書いたときの略記を受け付ける。
 * - setTextStyle・formatTextのstyle.colorの文字列（"FF0000"・"accent1"）を色の値にする。
 * - 要素からスライドが決まる操作に付いたslideIdは、位置の確認に使ってから外す。
 */
function shorthand(edit: unknown): unknown {
  if (!edit || typeof edit !== "object") return edit;
  const e = edit as Record<string, unknown>;
  if ((e.type === "setTextStyle" || e.type === "formatText") && e.style && typeof e.style === "object") {
    const style = e.style as Record<string, unknown>;
    if (typeof style.color === "string") return { ...e, style: { ...style, color: colorShorthand(style.color) } };
  }
  if (typeof e.type === "string" && SLIDE_FROM_ELEMENT[e.type] && "slideId" in e) {
    const { slideId: _, ...rest } = e;
    return rest;
  }
  return edit;
}

/** 付いていたslideIdが、要素のあるスライドと違うときは取り違えとして返す。 */
function misplacedSlide(deck: Deck, edit: unknown, at: (string | number)[]): Diagnostic | undefined {
  const original = edit && typeof edit === "object" ? (edit as Record<string, unknown>) : undefined;
  const key = typeof original?.type === "string" ? SLIDE_FROM_ELEMENT[original.type] : undefined;
  if (!original || !key || typeof original.slideId !== "string" || typeof original[key] !== "string") return;
  const elementId = original[key] as string;
  const loc = locateElement(deck, elementId);
  const actual = loc ? deck.slides[loc.slideIndex]!.id : undefined;
  if (!actual || actual === original.slideId) return;
  return {
    severity: "error",
    code: "invalid-input",
    message: `Element ${elementId} belongs to slide ${actual}, rather than ${original.slideId}. Omit slideId to let ${original.type} target the slide containing ${key}.`,
    path: [...at, "slideId"],
  };
}

function validateEdit(edit: unknown, at: (string | number)[], model: ModelValidation): Diagnostic[] {
  if (isCommand(edit)) {
    return check(model.commandSchema?.(COMMANDS[edit.type]) ?? COMMANDS[edit.type], edit, at) ?? [];
  }
  // Core lists only the low-level operations for an unknown type. An agent usually wants a command.
  const type = typeof edit === "object" && edit !== null ? (edit as { type?: unknown }).type : undefined;
  if (typeof type !== "string" || !Object.hasOwn(OPERATIONS, type))
    return [
      {
        severity: "error",
        code: "invalid-input",
        message: `${type === undefined ? "Each edit needs a type." : `Unknown edit type ${JSON.stringify(type)}.`} Supported types: ${ADVERTISED_EDITS.join(", ")}. Call get_edit_schema with no arguments for what each one does.`,
        path: [...at, "type"],
      },
    ];
  // Operation errors come back at ["operations", 0, ...]. Move them to the position in edits.
  return validateOperations([edit], model).map((d) => ({ ...d, path: [...at, ...d.path.slice(2)] }));
}

/** 画像の一部を囲み、説明文へつなぐ。囲みは画像に結び付け（attachedTo）、線は囲みと説明文に接続する。 */
function annotateImage(deck: Deck, edit: Extract<Command, { type: "annotateImage" }>, options: DeckToolsOptions): Operation[] {
  const found = locateElement(deck, edit.imageId);
  if (found?.element.type !== "image" || found.parentId !== null) {
    // 登録画像のID（assetId）との取り違えが多いので、スライド上の画像要素のIDを示す。
    const candidates = deck.slides.flatMap((slide) =>
      slide.elements.filter((e) => e.type === "image" && (e.assetId === edit.imageId || !found)).map((e) => `${e.id} (${slide.id})`),
    );
    const asset = deck.assets.some((a) => a.id === edit.imageId) ? `${edit.imageId} identifies a registered image asset. ` : "";
    throw editError(
      "invalid-target",
      `Set imageId to a top-level slide image element ID. ${asset}${candidates.length ? `Image elements: ${candidates.slice(0, 10).join(", ")}` : ""}`,
    );
  }
  const image = found.element;
  // cropと同じく、SVG原本があれば原本のpxで範囲を受け取る。
  const asset = imageSource(deck, image);
  if (!asset) throw editError("not-found", "Image is not registered.");
  const { x, y, width, height } = edit.region;
  if (x + width > asset.pixelWidth + 0.5 || y + height > asset.pixelHeight + 0.5)
    throw editError("invalid-region", `The outlined region exceeds the original image (${asset.pixelWidth}×${asset.pixelHeight}px).`);
  const share = (n: number, total: number) => Math.round((n / total) * 100000);
  const region = {
    x: share(x, asset.pixelWidth),
    y: share(y, asset.pixelHeight),
    width: Math.max(1, share(width, asset.pixelWidth)),
    height: Math.max(1, share(height, asset.pixelHeight)),
  };
  const slideId = deck.slides[found.slideIndex]!.id;
  const look = edit.line;
  const box = createShape(edit.id, edit.geometry ?? "rect", attachedFrame(image, region, image.frame), {
    fill: { kind: "none" },
    line: {
      kind: "solid",
      color: look?.color !== undefined ? contentColor(look.color) : { kind: "rgb", value: "E02020" },
      width: Math.round(points(look?.width ?? 2)),
      dash: look?.dash ?? "solid",
      headEnd: { type: "none", width: "med", length: "med" },
      tailEnd: { type: "none", width: "med", length: "med" },
    },
    attachedTo: { elementId: image.id, region },
  });
  const steps: ((d: Deck) => Operation[])[] = [
    () => [{ type: "insertElement", slideId, parentId: null, index: Number.MAX_SAFE_INTEGER, element: box }],
  ];
  const label = edit.label;
  if (label) {
    const labelId = label.id ?? `${edit.id}.label`;
    const labelWidth = label.width ?? 200;
    const gap = 24;
    const slideWidth = pt(deck.slideSize.cx);
    const imageRight = pt(image.frame.x + image.frame.cx),
      imageLeft = pt(image.frame.x);
    // 指定がなければ、画像の右（入らなければ左、どちらもなければ囲みの右）へ置き、囲みの中央の高さに合わせる。
    const lx =
      label.x ??
      (imageRight + gap + labelWidth <= slideWidth
        ? imageRight + gap
        : imageLeft - gap - labelWidth >= 0
          ? imageLeft - gap - labelWidth
          : Math.min(slideWidth - labelWidth, pt(box.frame.x + box.frame.cx) + gap));
    const size = label.fontSize ?? 14;
    const ly = label.y ?? Math.max(0, pt(box.frame.y + box.frame.cy / 2) - size * 0.8);
    steps.push((d) =>
      expandLayout(
        d,
        {
          type: "addContent",
          slideId,
          content: {
            type: "text",
            id: labelId,
            text: label.text,
            fontSize: size,
            x: lx,
            y: ly,
            width: labelWidth,
            // 計測のないホストでは行数から高さを見積もる。計測があれば文字に合わせる。
            ...(options.measureText ? {} : { height: size * 1.6 * label.text.split("\n").length }),
          },
        } as never,
        options.measureText ? (body, w) => options.measureText!(d, body, w) : undefined,
      ),
    );
    steps.push((d) =>
      connect(
        d,
        {
          type: "addConnector",
          id: `${edit.id}.link`,
          startId: edit.id,
          endId: labelId,
          ...(edit.routing ? { routing: edit.routing } : {}),
          ...(edit.arrow ? { arrow: edit.arrow } : { arrow: { end: "none" } }),
          line: { color: look?.color ?? "E02020", width: look?.width ?? 1.5 },
        },
        options,
      ),
    );
  }
  return chain(deck, steps);
}

/** 接続線を作る。ラベルは線の中央に別のテキスト要素として置き、線とは独立に編集できるようにする。 */
function connect(deck: Deck, edit: Extract<Command, { type: "addConnector" }>, options: DeckToolsOptions): Operation[] {
  const end = (value: NonNullable<typeof edit.arrow>["start"]) => {
    if (!value) return undefined;
    return { width: "med" as const, length: "med" as const, ...(typeof value === "string" ? { type: value } : value) };
  };
  const line = edit.line,
    head = end(edit.arrow?.start),
    tail = end(edit.arrow?.end);
  const ops = addConnector(deck, edit.id, edit.startId, edit.endId, edit.routing, {
    startSide: edit.startSide ?? "auto",
    endSide: edit.endSide ?? "auto",
    line: {
      ...(line?.color !== undefined ? { color: contentColor(line.color) } : {}),
      ...(line?.width !== undefined ? { width: Math.round(points(line.width)) } : {}),
      ...(line?.dash ? { dash: line.dash } : {}),
      ...(head ? { headEnd: head } : {}),
      ...(tail ? { tailEnd: tail } : {}),
    },
  });
  if (edit.label === undefined) return ops;
  const inserted = ops[0] as Extract<Operation, { type: "insertElement" }>;
  const frame = inserted.element.frame,
    size = edit.labelFontSize ?? 12;
  const width = Math.max(24, Math.min(240, [...edit.label].length * size * 1.1)),
    height = size * 1.6;
  const mid = { x: pt(frame.x + frame.cx / 2), y: pt(frame.y + frame.cy / 2) };
  // 線の上に重ならないよう、水平な線の上・垂直な線の右に置く。
  const vertical = frame.cy > frame.cx;
  const label = {
    type: "addContent" as const,
    slideId: inserted.slideId,
    content: {
      type: "text" as const,
      id: `${edit.id}.label`,
      text: edit.label,
      fontSize: size,
      align: "center" as const,
      x: vertical ? mid.x + 4 : mid.x - width / 2,
      y: vertical ? mid.y - height / 2 : mid.y - height - 2,
      width,
      height,
    },
  };
  let next = deck;
  for (const op of ops) next = applyOperation(next, op).deck;
  return [
    ...ops,
    ...expandLayout(next, label as never, options.measureText ? (body, w) => options.measureText!(next, body, w) : undefined),
  ];
}

type ThemeEdit = Pick<Extract<Command, { type: "setTheme" }>, "masterId" | "name" | "colors" | "fonts">;
function themeOperations(deck: Deck, edit: ThemeEdit): Operation[] {
  const master = edit.masterId === undefined ? undefined : deck.masters?.find((m) => m.id === edit.masterId);
  if (edit.masterId !== undefined && !master?.theme) throw editError("not-found", `No master with its own theme: ${edit.masterId}`);
  const base = master?.theme ?? deck.theme;
  return setTheme(
    deck,
    {
      name: edit.name ?? base.name,
      colors: { ...base.colors, ...edit.colors },
      fonts: { major: { ...base.fonts.major, ...edit.fonts?.major }, minor: { ...base.fonts.minor, ...edit.fonts?.minor } },
    },
    edit.masterId,
  );
}
/** 前の段の結果に次の段を重ねる。各段は直前の文書を見て操作を作る。 */
function chain(deck: Deck, steps: ((d: Deck) => Operation[])[]): Operation[] {
  const all: Operation[] = [];
  let current = deck;
  for (const step of steps) {
    const ops = step(current);
    for (const op of ops) current = applyOperation(current, op).deck;
    all.push(...ops);
  }
  return all;
}

function expand(
  deck: Deck,
  edit: ExpandableCommand,
  options: DeckToolsOptions,
  extensions: ExtensionRegistry,
  model: ModelValidation,
): Operation[] {
  switch (edit.type) {
    case "addSection":
      return addSection(deck, edit.id, edit.name, edit.slideId);
    case "renameSection":
      return renameSection(deck, edit.sectionId, edit.name);
    case "removeSection":
      return removeSection(deck, edit.sectionId);
    case "deleteSection":
      return deleteSection(deck, edit.sectionId);
    case "moveSection":
      return moveSection(deck, edit.sectionId, edit.index);
    case "upsertSlideMaster":
      return upsertSlideMaster(deck, edit.master);
    case "upsertMasterLayout":
      return upsertMasterLayout(deck, edit.layout);
    case "createMasterLayout":
      return createMasterLayout(deck, edit.masterId, edit.id, edit.name);
    case "applyMasterLayout":
      return applyMasterLayout(deck, edit.slideId, edit.layoutId);
    case "resetMasterLayout":
      return resetMasterLayout(deck, edit.slideId);
    case "deleteMasterLayout":
      return deleteMasterLayout(deck, edit.layoutId);
    case "deleteSlideMaster":
      return deleteSlideMaster(deck, edit.masterId);
    case "replaceAllText": {
      const { slideId, elementId, cellId } = edit;
      if (cellId !== undefined && elementId === undefined) throw editError("invalid-target", "Supply the table elementId with cellId.");
      if (edit.replacement.includes("\n")) throw editError("invalid-edit", "Replacement text must fit on one line.");
      const matches = findText(deck, edit.query, {
        ...(edit.matchCase !== undefined ? { matchCase: edit.matchCase } : {}),
        ...(edit.wholeWord !== undefined ? { wholeWord: edit.wholeWord } : {}),
      }).filter(
        (match) =>
          (slideId === undefined || match.slideId === slideId) &&
          (elementId === undefined || match.elementId === elementId) &&
          (cellId === undefined || match.cellId === cellId),
      );
      if (!matches.length && (slideId !== undefined || elementId !== undefined))
        throw editError("not-found", "No matching text in the specified scope. Check the target ID and query.");
      return replaceMatches(deck, matches, edit.replacement);
    }
    case "setHeaderFooter":
      return setHeaderFooter(deck, edit.settings);
    case "setSlideHeaderFooter":
      return setSlideHeaderFooter(deck, edit.slideId, edit.kind, edit.visible);
    case "setPageNumbering":
      return setPageNumbering(deck, edit);
    case "setSlideNumberVisibility":
      return setSlideNumberVisibility(deck, edit.slideId, edit.visible);
    case "updateContent":
      return updateContent(deck, edit);
    case "updateLayout":
    case "fitText":
    case "reflowSlide":
    case "composeSlide":
    case "addContent": {
      const slide = "slideId" in edit ? deck.slides.find((s) => s.id === edit.slideId) : undefined;
      const measured = slide ? { ...deck, theme: slideTheme(deck, slide) } : deck;
      return expandLayout(
        deck,
        edit,
        options.measureText ? (body, width) => options.measureText!(measured, body, width) : undefined,
        extensions,
        model,
        options.prepareSvg,
      );
    }
    case "setSpeakerNotes":
      return [{ type: "setSlideProps", slideId: edit.slideId, props: { notes: edit.text } }];
    case "setPlainText":
      return setPlainText(deck, edit, edit.text);
    case "moveBy":
      return moveBy(deck, edit.elementIds, points(edit.dxPt), points(edit.dyPt));
    case "align":
      return align(deck, edit.elementIds, edit.edge, edit.relativeTo === "slide" ? { x: 0, y: 0, ...deck.slideSize } : undefined);
    case "distribute":
      return distribute(deck, edit.elementIds, edit.axis);
    case "groupElements":
      return groupElements(deck, edit.elementIds, edit.id);
    case "ungroupElements":
      return ungroupElements(deck, edit.elementIds);
    case "applyTablePreset":
      return applyTablePreset(deck, edit.elementId, edit.preset);
    case "addConnector":
      return connect(deck, edit, options);
    case "annotateImage":
      return annotateImage(deck, edit, options);
    case "addSlide": {
      const ops = addSlide(deck, edit.id, edit.index, edit.masterLayoutId);
      if (!edit.placeholders) return ops;
      // 作った入力枠を種類ごとに順に埋める。種類が足りなければ、どの入力枠があるかを返す。
      let next = deck;
      for (const op of ops) next = applyOperation(next, op).deck;
      const slide = next.slides.find((s) => s.id === edit.id)!;
      const fill: Operation[] = [];
      for (const [kind, value] of Object.entries(edit.placeholders)) {
        const texts = Array.isArray(value) ? value : [value];
        const targets = slide.elements.filter((e) => e.placeholder?.kind === kind && e.type === "shape");
        if (targets.length < texts.length)
          throw editError(
            "placeholder-missing",
            `Requested ${texts.length} ${kind} slots; this layout has ${targets.length}. For multiple paragraphs in one slot, pass one string with newline separators. Available kinds: ${slide.elements.flatMap((e) => (e.placeholder ? [e.placeholder.kind] : [])).join(", ") || "none"}`,
          );
        for (const [i, text] of texts.entries()) fill.push(...setPlainText(next, { elementId: targets[i]!.id }, text));
      }
      return [...ops, ...fill];
    }
    case "addStandardMaster": {
      // マスターを作ってから、配色・背景・入力枠の書式を同じ編集で重ねる。レイアウトの入力枠はマスターを継承する。
      const steps: ((d: Deck) => Operation[])[] = [(d) => addStandardMaster(d, edit.id, edit.name)];
      if (edit.colors || edit.fonts)
        steps.push((d) =>
          themeOperations(d, {
            masterId: edit.id,
            ...(edit.colors ? { colors: edit.colors } : {}),
            ...(edit.fonts ? { fonts: edit.fonts } : {}),
          }),
        );
      if (edit.background !== undefined) {
        const background = { kind: "solid" as const, color: contentColor(edit.background) };
        steps.push((d) => upsertSlideMaster(d, { ...d.masters!.find((m) => m.id === edit.id)!, background }));
      }
      for (const kind of ["title", "body"] as const) {
        const look = edit[kind];
        if (!look) continue;
        steps.push((d) => {
          const slot = d.masters!.find((m) => m.id === edit.id)!.elements.find((e) => e.placeholder?.kind === kind)!;
          return expandDesignCommand(d, { type: "updateDesignContent", designId: edit.id, elementId: slot.id, ...look });
        });
      }
      return chain(deck, steps);
    }
    case "setDefaultMasterLayout":
      return setDefaultMasterLayout(deck, edit.layoutId);
    case "duplicateSlide": {
      const operations = duplicateSlide(deck, edit.slideId);
      const insert = operations[0];
      if (insert?.type !== "insertSlide") return operations;
      const copy = edit.id === undefined ? insert : { ...insert, slide: { ...insert.slide, id: edit.id } };
      if (!edit.title) return [copy];
      const source = locateElement(deck, edit.title.elementId);
      if (!source || deck.slides[source.slideIndex]?.id !== edit.slideId)
        throw editError("invalid-target", "Set title.elementId to the title element on the source slide.");
      let elements = copy.slide.elements;
      for (const index of source.path.slice(0, -1)) {
        const group = elements[index]!;
        if (group.type === "group") elements = group.children;
      }
      const target = elements[source.path.at(-1)!]!;
      return [copy, ...setPlainText(applyOperation(deck, copy).deck, { elementId: target.id }, edit.title.text)];
    }
    case "reorderElements":
      return reorderElements(deck, edit.elementIds, edit.order);
    case "setTheme":
      return themeOperations(deck, edit);
    case "addTextBox":
      return addTextBox(deck, edit.slideId, edit.id, frameOf(edit), edit.text, edit.autofit ?? "none");
    case "addShape":
      return addShape(deck, edit.slideId, edit.id, frameOf(edit), edit.geometry);
    case "addTable":
      return addTableContent(deck, edit, frameOf(edit));
    case "addImage":
      return addImage(deck, edit.slideId, edit.id, edit.assetId, frameOf(edit), edit.mode);
    case "fitImage":
      return fitImage(deck, edit.elementId, edit.mode);
    case "mergeTableCells":
      return mergeTableCells(deck, edit.elementId, edit.range);
    case "splitTableCell":
      return splitTableCell(deck, edit.elementId, edit.cellId);
    case "changeTableAxis":
      return changeTableAxis(
        deck,
        edit.elementId,
        edit.axis,
        edit.index,
        edit.action,
        edit.sizePt === undefined ? undefined : axisSize(edit.sizePt),
      );
    case "insertTableColumn":
      return insertTableColumn(deck, edit);
    case "insertTableRow":
      return insertTableRow(deck, edit);
    case "resizeTableAxis":
      return resizeTableAxis(deck, edit.elementId, edit.axis, edit.index, axisSize(edit.sizePt));
    case "distributeTableAxis":
      return distributeTableAxis(deck, edit.elementId, edit.axis, edit.start, edit.count);
    case "pasteTableTsv":
      return pasteTableTsv(deck, edit.elementId, edit.row, edit.column, edit.text);
    case "setTableCellProps": {
      const table = locateElement(deck, edit.elementId)?.element;
      const cell = table?.type === "table" ? table.cells.find((c) => c.id === edit.cellId) : undefined;
      if (!cell) throw editError("not-found", "Cell not found.");
      const props = tableCellInput(edit.props, cell.borders);
      const text = tableCellText(edit.props, cell.text.insets);
      if (!Object.keys(props).length && !Object.keys(text).length)
        throw editError("invalid-edit", "Supply a fill, border, vertical alignment, or inset to change.");
      return [
        ...(Object.keys(props).length ? setTableCellProps(deck, edit.elementId, edit.cellId, props) : []),
        ...(Object.keys(text).length
          ? [{ type: "setTextBodyProps" as const, elementId: edit.elementId, cellId: edit.cellId, props: text }]
          : []),
      ];
    }
    case "setTextStyle":
      return setTextStyle(deck, edit.target, textStyleInput(edit.style));
    case "setParagraphStyle": {
      const props = paragraphStyleInput(edit.props);
      const { target } = edit;
      if (!("cellRange" in target)) return setParagraphStyle(deck, target, props);
      const table = locateElement(deck, target.elementId)?.element;
      if (table?.type !== "table") throw editError("invalid-target", "Select a table for cellRange.");
      return tableCellsInRange(table, target.cellRange).flatMap((cell) =>
        setParagraphStyle(deck, { elementId: table.id, cellId: cell.id }, props),
      );
    }
  }
}

/** 追加先の位置・寸法（pt）、回転（度）を文書の枠に変換する。 */
function frameOf({ rect }: { rect: Static<typeof Rect> }): Frame {
  const { x, y, width, height, rotation } = rect;
  const frame = createFrame(points(x), points(y), Math.max(1, points(width)), Math.max(1, points(height)));
  if (rotation !== undefined) frame.rot = degrees(rotation % 360);
  return frame;
}

function describeConflict(c: Conflict, operations: Operation[]): Record<string, unknown> {
  return { code: c.code, message: c.message, target: c.target, operation: operations[c.index] };
}

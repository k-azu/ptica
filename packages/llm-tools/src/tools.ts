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
  TextRangeError,
  ungroupElements,
  upsertMasterLayout,
  upsertSlideMaster,
  validateOperations,
} from "@ptica/core/app-api";
import {
  attachedFrame,
  deriveTextBoxLayout,
  emptyChanges,
  imageSource,
  mergeChanges,
  sameJson,
  tableCellsInRange,
} from "@ptica/core/engine";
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
} from "./definitions.ts";
import { type DesignCommand, designCommandSteps, expandDesignCommand } from "./design-content.ts";
import { editHelp, editLookup, searchEditHelp } from "./edit-help.ts";
import { expandLayout, type LayoutCommand, type SvgPreparer } from "./layout.ts";
import { readPoints } from "./read-points.ts";
import { outline, overview, slideThemeSummary } from "./read-view.ts";
import { addTableContent, insertTableColumn, insertTableRow } from "./table-content.ts";
import { DeckToolError, type DeckToolErrorCode, editError } from "./tool-error.ts";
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

export interface PendingProposal {
  readonly id: string;
  readonly label: string;
  readonly proposal: Proposal;
}

/**
 * 提案の状態。終わった提案は理由を区別し、LLM が読み直し・再提案・新しいIDの利用のどれをすべきか判断できるようにする。
 * conflicted は未承認のまま、承認後の文書の更新で載せ直せなくなった状態。
 */
export type ProposalStatus =
  | { status: "pending"; version: number }
  | { status: "conflicted"; version: number; conflicts: { code: string; message: string; target?: Conflict["target"] }[] }
  | { status: "accepted"; version: number }
  | { status: "rejected" }
  | { status: "replaced"; replacedBy: string }
  | { status: "unknown" };

/** Why a proposal left the pending ones: accepted, rejected, or replaced by a revision. */
export type ClosedProposalStatus = Extract<ProposalStatus, { status: "accepted" | "rejected" | "replaced" }>;
type ClosedStatus = ClosedProposalStatus;

export type LayoutResolver = (deck: Deck, command: LayoutCommand) => Promise<Operation[]>;

export interface DeckToolsOptions {
  /** ブラウザの実測。作成・編集後の再配置に使う（単位はEMU）。 */
  measureText?: (deck: Deck, body: TextBody, width: number) => TextExtent;
  /** 提案ができたときに呼ぶ（差分の表示など）。 */
  onProposal?: (pending: PendingProposal) => void;
  /**
   * Called once when a proposal leaves the pending ones, with the reason: accepted, rejected or replaced by a revision.
   * A view closes its preview here, whichever way the proposal was decided. For an accepted proposal it comes after the
   * Editor has told its listeners about the change.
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
   * preview and lists its conflicts. Throws when the proposal is not pending.
   */
  proposal(id: string): Proposal;
  /**
   * Accept a pending proposal and commit it to the Editor. When the document changed since the proposal was made, it is
   * rebased first. Tools from createHostDeckTools refuse direct acceptance with accept-through-host.
   */
  accept(id: string): AcceptResult;
  /** Discard a pending proposal. Throws while the host is accepting it. A proposal that was already decided stays as it is. */
  reject(id: string): void;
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

export type AcceptResult = { ok: true } | { ok: false; errors: Diagnostic[] };

/** Keep the host controls private and expose only tools to clients. */
export interface HostDeckTools {
  readonly tools: DeckTools;
  /** Append measurement operations to this proposal on its current version. */
  prepare(id: string, extra: Operation[]): Proposal;
  /** Prevent rejection and revision until the host finishes writing. Always release in a finally block. */
  beginAccept(id: string): ProposalAcceptance;
}

/** Only this proposal or a preview prepared for it on the same version can be committed. */
export interface ProposalAcceptance {
  /**
   * Commit the proposal that the host prepared from the pending one, such as after measuring it, and record the
   * proposal accepted with the version and the document of this commit, even if a listener changes the document again.
   */
  commit(proposal: Proposal): AcceptResult;
  /** After a failed commit, close the proposal only if the reloaded document matches the written preview. */
  reconcile(proposal: Proposal): void;
  /** End the accept. Without a commit that succeeded, the proposal is pending again. Calling it again does nothing. */
  release(): void;
}

export interface ProposalTarget {
  deck: Deck;
  proposalId: string;
  status: "pending" | "accepted";
  /** 未承認なら載せ直した版、承認済みなら承認で確定した版。 */
  version: number;
  /** 置き換えをたどったときの元のID。 */
  followedFrom?: string;
}

export function createDeckTools(editor: Editor, options: DeckToolsOptions = {}): DeckTools {
  return buildDeckTools(editor, options, false).tools;
}

/** Create tools for a host that writes the prepared preview before committing the proposal. */
export function createHostDeckTools(editor: Editor, options: DeckToolsOptions = {}): HostDeckTools {
  return buildDeckTools(editor, options, true);
}

function buildDeckTools(editor: Editor, options: DeckToolsOptions, hostWrites: boolean): HostDeckTools {
  // Building the JSON Schemas of the tools takes tens of milliseconds, and hosts that only execute tools never need
  // them. Build them on first use and keep returning the same array.
  let built: ReturnType<typeof toolDefinitions> | undefined;
  const definitions = () => (built ??= toolDefinitions(editor.extensions));
  const snapshots = new Map<number, Deck>();
  const limit = options.snapshotLimit ?? 20;
  const proposals = new Map<string, PendingProposal>();
  const closed = new Map<string, ClosedStatus>();
  /** Proposals that are being accepted (see beginAccept). */
  const applying = new Set<string>();
  const assertNotApplying = (id: string) => {
    if (applying.has(id)) throw new Error(`Proposal ${id} is being applied. Decide again after it finishes.`);
  };
  const busy = (id: string) =>
    fail("proposal-busy", `The user is applying proposal ${id}. Check its status with read_deck before revising it.`);
  // 承認した直後の文書。承認後も提案IDで「その提案が反映された状態」を確かめられるようにする。
  const acceptedDecks = new Map<string, Deck>();
  let nextId = 1;

  /** Moves a pending proposal to the closed ones. An accepted one keeps the document of its commit. */
  const record = (id: string, status: ClosedStatus, accepted?: Deck): boolean => {
    if (!proposals.delete(id)) return false;
    closed.set(id, status);
    for (const key of closed.keys()) if (closed.size > 200) closed.delete(key);
    if (status.status === "accepted" && accepted) {
      acceptedDecks.set(id, accepted);
      for (const key of acceptedDecks.keys()) if (acceptedDecks.size > limit) acceptedDecks.delete(key);
      remember(status.version, accepted);
    }
    return true;
  };
  const close = (id: string, status: Exclude<ClosedStatus, { status: "accepted" }>) => {
    if (record(id, status)) options.onProposalClosed?.(id, status);
  };
  /** 未承認の提案を現在の版へ載せ直す。競合すれば preview が null の提案を返す。 */
  /** Each pending proposal rebased on the latest version it was read at. Versions only grow, so one rebase serves a version. */
  const rebased = new WeakMap<PendingProposal, Proposal>();
  /** A pending proposal on the current version. A view reads it often, and rebasing checks the whole document. */
  const current = (pending: PendingProposal): Proposal => {
    const p = pending.proposal;
    if (p.version === editor.version) return p;
    const cached = rebased.get(pending);
    if (cached?.version === editor.version) return cached;
    const next = editor.propose(p.input);
    rebased.set(pending, next);
    return next;
  };
  const proposalStatus = (id: string): ProposalStatus => {
    const done = closed.get(id);
    if (done) return done;
    const pending = proposals.get(id);
    if (!pending) return { status: "unknown" };
    const proposal = current(pending);
    if (proposal.preview && !proposal.errors.length && !proposal.conflicts.length) return { status: "pending", version: proposal.version };
    return {
      status: "conflicted",
      version: editor.version,
      conflicts: [
        ...proposal.conflicts.map(({ code, message, target }) => ({ code, message, target })),
        ...proposal.errors.map(({ code, message }) => ({ code, message })),
      ],
    };
  };
  const latestProposal = (id: string) => {
    let latest = id;
    // 置き換えは新しいIDへ一方向に進むので、たどった回数で打ち切れる。
    for (let i = 0; i <= closed.size; i++) {
      const state = closed.get(latest);
      if (state?.status !== "replaced") break;
      latest = state.replacedBy;
    }
    return latest;
  };
  const proposalError = (id: string): DeckToolError => {
    const state = proposalStatus(id);
    const message = {
      pending: `Proposal ${id} is pending.`,
      conflicted: `Proposal ${id} conflicts with later edits. Read the deck again with read_deck and create a new proposal.`,
      accepted: `Proposal ${id} was accepted and applied. To continue, read the latest version with read_deck and use it as baseVersion in a new proposal.`,
      rejected: `Proposal ${id} was discarded. Read the deck again with read_deck and create a new proposal.`,
      replaced: `Proposal ${id} was superseded by ${"replacedBy" in state ? state.replacedBy : ""}. Use the replacement ID.`,
      unknown: `Unknown proposal ${id}. Check the ID.`,
    }[state.status];
    return fail(PROPOSAL_ERRORS[state.status], message, { proposal: { id, ...state }, version: editor.version });
  };

  const proposalTarget = (requested: string, prepared?: Proposal): ProposalTarget | DeckToolError => {
    const proposalId = latestProposal(requested);
    const followed = proposalId !== requested ? { followedFrom: requested } : {};
    const state = closed.get(proposalId);
    if (state?.status === "accepted") {
      const deck = acceptedDecks.get(proposalId);
      if (deck) return { deck, proposalId, status: "accepted", version: state.version, ...followed };
    }
    const pending = proposals.get(proposalId);
    if (!pending) return proposalError(proposalId);
    const proposal = prepared ?? current(pending);
    if (!proposal.preview || proposal.version !== editor.version || proposal.errors.length || proposal.conflicts.length)
      return proposalError(proposalId);
    return { deck: proposal.preview, proposalId, status: "pending", version: proposal.version, ...followed };
  };

  const remember = (version = editor.version, deck = editor.deck) => {
    snapshots.set(version, deck);
    for (const key of snapshots.keys()) if (snapshots.size > limit) snapshots.delete(key);
  };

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
    remember();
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
    const target = requested === undefined ? undefined : proposalTarget(requested, prepared);
    if (target instanceof DeckToolError) return target;
    const deck = target?.deck ?? editor.deck;
    const metadata = {
      ...(target === undefined
        ? {}
        : {
            proposalId: target.proposalId,
            status: target.status,
            ...(target.followedFrom ? { followedFrom: target.followedFrom } : {}),
            // 承認済みなら、続きの提案に使う版を示す（承認で版が進んでいる）。
            ...(target.status === "accepted" ? { acceptedVersion: target.version, nextBaseVersion: editor.version } : {}),
          }),
      ...(includeDesigns ? { masters: deck.masters ?? [], masterLayouts: deck.masterLayouts ?? [] } : {}),
    };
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
        version: editor.version,
        themes: [...themes.values()],
        ...metadata,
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
        version: editor.version,
        slideId: slide.id,
        ...(includeModel ? { element: found.element } : {}),
        parentId: found.parentId,
        theme: slideThemeSummary(deck, slide, !!includePalette),
        ...metadata,
        ...(includeModel && !includePt ? {} : { pt: view }),
      };
    }
    if (slideId === undefined) {
      // 確定文書の概要では、未承認の提案がまだ使えるか（更新で失効していないか）も返す。
      const pending =
        requested === undefined && proposals.size
          ? {
              proposals: [...proposals.values()].map((p) => {
                const { status, version } = proposalStatus(p.id) as { status: string; version: number };
                return { id: p.id, label: p.label, status, version };
              }),
            }
          : {};
      const issues = fontIssues(deck);
      // 要素の一覧とptを両方求められたら、要素はptだけに返し、slidesは目次にする（同じ要素を2回返さない）。
      return {
        ...(includeElements && !includePt
          ? outline(deck, editor.version, { palette: !!includePalette, extensions: editor.extensions })
          : overview(deck, editor.version, !!includePalette)),
        ...(includeFonts ? { fontCatalog: fontCatalog() } : {}),
        ...(issues.length ? { fontIssues: issues } : {}),
        ...metadata,
        ...pending,
        ...(includePt ? { pt: readPoints(deck, deck.slides, includeDesigns, { cells: false }) } : {}),
      };
    }
    const slide = deck.slides.find((s) => s.id === slideId);
    if (!slide) return fail("not-found", `Slide not found: ${slideId}`, { slideIds: deck.slides.map((s) => s.id) });
    // 正本の全内容は大きく（全文字列の書式を既定値まで含む）、会話の毎ターンに残るので、求められたときだけ返す。
    // 既定は作成・編集と同じptの要約（表のセル・独自要素の値を含む）。
    return {
      version: editor.version,
      ...(includeModel ? { slide } : { slideId: slide.id }),
      // 要素の色はテーマの参照のまま返すので、解決に使う配色（とincludePaletteなら濃淡の一覧）を添える。
      theme: slideThemeSummary(deck, slide, !!includePalette),
      ...metadata,
      ...(includeModel && !includePt ? {} : { pt: readPoints(deck, [slide], includeDesigns) }),
    };
  }

  /** Why the proposal cannot be revised from baseVersion now, or undefined if it can. */
  function revisionError(proposalId: string, baseVersion: number): DeckToolError | undefined {
    if (!proposals.has(proposalId)) return proposalError(proposalId);
    if (applying.has(proposalId)) return busy(proposalId);
    if (baseVersion !== editor.version)
      return fail(
        "stale-base",
        `Use the latest version ${editor.version} as baseVersion for a revision. Call read_deck with proposalId to read the rebased proposal.`,
        { version: editor.version },
      );
    return undefined;
  }

  function* proposeEdits(input: unknown): Generator<{ deck: Deck; edit: ExpandableCommand | Operation }, unknown, Operation[]> {
    const parsed = parse(ProposeEditsInput, input);
    if (parsed instanceof DeckToolError) return parsed;
    const { baseVersion, label, edits, proposalId } = parsed;
    const unrevisable = proposalId === undefined ? undefined : revisionError(proposalId, baseVersion);
    if (unrevisable) return unrevisable;
    let deck = snapshots.get(baseVersion) ?? (baseVersion === editor.version ? editor.deck : undefined);
    if (!deck)
      return fail("base-unavailable", `Version ${baseVersion} is unavailable. Read the deck again with read_deck before proposing edits.`, {
        version: editor.version,
      });

    // コマンドは、それまでの編集を反映した文書の上で Operation に展開する。
    const operations: Operation[] = [];
    let changes = emptyChanges();
    let priorChanges = emptyChanges();
    let source: Proposal | undefined;
    if (proposalId !== undefined) {
      const stored = proposals.get(proposalId)!;
      // 提案の後に文書が更新されていても、競合しなければ最新の版へ載せ直して修正を続ける。
      const previous = current(stored);
      if (!previous.preview || !previous.operations || previous.errors.length || previous.conflicts.length)
        return proposalError(proposalId);
      source = stored.proposal;
      deck = previous.preview;
      operations.push(...previous.operations);
      priorChanges = previous.changes;
    }
    for (const [index, input] of edits.entries()) {
      const asset =
        (input as { type?: unknown; asset?: ImageAsset } | null)?.type === "insertAsset"
          ? (input as { asset: ImageAsset }).asset
          : undefined;
      if (asset && !options.acceptAsset?.(asset))
        return fail(
          "asset-not-imported",
          `edits[${index}]: direct image registration is unavailable. Use addContent with an image path on supported hosts, svg for diagrams or icons, or assetId for a registered image.`,
          { index },
        );
    }
    const firstNewOperation = operations.length;
    for (const [index, input] of edits.entries()) {
      const edit = shorthand(input);
      const misplaced = misplacedSlide(deck, input, index);
      if (misplaced) return fail("invalid-input", "Invalid edit.", { diagnostics: [misplaced] });
      const diagnostics = validateEdit(edit, index, editor.validation);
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
      } catch (error) {
        // 対象がない・範囲外などの誤りは、LLM が直せるように返す。それ以外は実装の誤りなので投げ直す。
        if (!(error instanceof OperationError) && !(error instanceof TextRangeError)) throw error;
        // 部分修正は元の提案の編集に続けて適用する。作成済みの操作を再送したときは、その意味を知らせる。
        const resent =
          proposalId !== undefined && error instanceof OperationError && error.code === "duplicate-id"
            ? ". Revisions append to the pending proposal. Send only new changes and omit operations already included."
            : "";
        // 古い版をもとにした提案は、その後に承認された変更（追加した要素など）を含まない。最新の版を知らせる。
        const stale =
          proposalId === undefined && baseVersion !== editor.version
            ? `. baseVersion ${baseVersion} predates accepted changes. The current version is ${editor.version}. To continue from an accepted proposal, call read_deck and propose with baseVersion ${editor.version}.`
            : "";
        return refusedEdit(error, `Cannot apply edits[${index}]: ${error.message}${resent}${stale}`, {
          index,
          ...(stale ? { latestVersion: editor.version } : {}),
        });
      }
    }

    // The user decided on the original proposal, or it was revised, while this revision was being measured.
    if (proposalId !== undefined && proposals.get(proposalId)?.proposal !== source) return proposalError(proposalId);
    // The user may have started accepting the proposal while its layout was measured.
    if (proposalId !== undefined && applying.has(proposalId)) return busy(proposalId);
    if (options.measureText) {
      try {
        operations.push(
          ...deriveTextBoxLayout(deck, mergeChanges(priorChanges, changes), (body, width, slideId) => {
            const slide = deck.slides.find((s) => s.id === slideId);
            return options.measureText!(slide ? { ...deck, theme: slideTheme(deck, slide) } : deck, body, width);
          }),
        );
      } catch (error) {
        if (error instanceof OperationError) return refusedEdit(error, error.message);
        throw error;
      }
    }
    const proposal = editor.propose({ baseVersion, operations, origin: "llm", label });
    if (proposal.conflicts.length) {
      return fail("edit-conflict", "The same content changed after your read. Call read_deck and submit a new proposal.", {
        conflicts: proposal.conflicts.map((c) => describeConflict(c, operations)),
        version: editor.version,
      });
    }
    if (proposal.errors.length) return fail("invalid-document", "Cannot apply the proposal.", { diagnostics: proposal.errors });
    const pending: PendingProposal = Object.freeze({ id: options.proposalId?.() ?? `p${nextId++}`, label, proposal });
    if (proposalId !== undefined) close(proposalId, { status: "replaced", replacedBy: pending.id });
    proposals.set(pending.id, pending);
    options.onProposal?.(pending);
    // 提案で新たに置き換わりうるフォントを使ったときだけ知らせる。元からある問題は read_deck の fontIssues で返す。
    const known = new Set(fontIssues(editor.deck).map((issue) => `${issue.code}\n${issue.font}`));
    const added = proposal.preview ? fontIssues(proposal.preview).filter((issue) => !known.has(`${issue.code}\n${issue.font}`)) : [];
    const inserted = new Set(operations.slice(firstNewOperation).flatMap((op) => (op.type === "insertSlide" ? [op.slide.id] : [])));
    const addedSlides =
      inserted.size && proposal.preview
        ? proposal.preview.slides
            .filter((s) => inserted.has(s.id))
            .map((s) => ({ slideId: s.id, masterLayoutId: s.masterLayoutId ?? null }))
        : [];
    return {
      proposalId: pending.id,
      ...(addedSlides.length ? { addedSlides } : {}),
      version: proposal.version,
      status: "Awaiting user approval. The document changes when the user accepts.",
      changes: { slides: proposal.changes.slides, elements: proposal.changes.elements },
      ...(proposalId !== undefined ? { revisionChanges: { slides: changes.slides, elements: changes.elements } } : {}),
      ...(added.length ? { fontIssues: added } : {}),
    };
  }

  const expandEdit = (deck: Deck, edit: ExpandableCommand | Operation): Operation[] =>
    isCommand(edit) ? expand(deck, edit, options, editor.extensions, editor.validation) : [edit];
  /** The result of a tool, or the DeckToolError of a call that failed. */
  function call(name: string, input: unknown): unknown {
    if (name === "get_extensions") {
      const parsed = parse(GetExtensionsInput, input ?? {});
      if (parsed instanceof DeckToolError) return parsed;
      return {
        elements: editor.extensions.capabilities(),
        creatable: editor.extensions.creatable(),
        commands: editor.extensions.commands(),
        diagnostics: editor.extensions.diagnostics(editor.deck),
      };
    }
    if (name === "propose_extension") {
      const value = parse(ProposeExtensionInput, input, "Invalid extension proposal input.");
      if (value instanceof DeckToolError) return value;
      let deck = snapshots.get(value.baseVersion) ?? (value.baseVersion === editor.version ? editor.deck : undefined);
      // A revision runs the command on the pending proposal, rebased on the current version, and appends its edits.
      if (value.proposalId !== undefined) {
        const unrevisable = revisionError(value.proposalId, value.baseVersion);
        if (unrevisable) return unrevisable;
        const previous = current(proposals.get(value.proposalId)!);
        if (!previous.preview || !previous.operations || previous.errors.length || previous.conflicts.length)
          return proposalError(value.proposalId);
        deck = previous.preview;
      }
      if (!deck) return fail("base-unavailable", "Version unavailable. Read the deck again with read_deck.", { version: editor.version });
      let edits: Operation[];
      try {
        edits = editor.command(value.command, value.arguments, deck);
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        return fail("extension-command-failed", `Cannot execute the extension command: ${message}`);
      }
      if (!edits.length) return fail("no-changes", "The extension command made no changes with these arguments.");
      return call("propose_edits", {
        baseVersion: value.baseVersion,
        ...(value.proposalId !== undefined ? { proposalId: value.proposalId } : {}),
        label: value.label,
        edits,
      });
    }
    if (name === "read_deck") {
      const parsed = parse(ReadDeckInput, input ?? {});
      return parsed instanceof DeckToolError ? parsed : readDeck(parsed);
    }
    if (name === "get_edit_schema") {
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
    }
    if (name !== "propose_edits") return fail("unknown-tool", `Unknown tool: ${name}`, { tools: definitions().map((t) => t.name) });
    const task = proposeEdits(input);
    let step = task.next();
    while (!step.done) {
      try {
        step = task.next(expandEdit(step.value.deck, step.value.edit));
      } catch (error) {
        step = task.throw(error);
      }
    }
    return step.value;
  }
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
      const id = parsed.proposalId === undefined ? undefined : latestProposal(parsed.proposalId);
      if (id !== undefined) {
        if (!proposals.has(id)) return readDeck(parsed);
        return readDeck(parsed, await resolveProposal(id));
      }
    }
    if (name !== "propose_edits") return call(name, input);
    const version = editor.version;
    const task = proposeEdits(input);
    let step = task.next();
    while (!step.done) {
      try {
        const { deck, edit } = step.value;
        const ops =
          edit.type === "composeSlide" ||
          edit.type === "addContent" ||
          edit.type === "reflowSlide" ||
          edit.type === "updateLayout" ||
          edit.type === "fitText"
            ? await resolveLayout(deck, edit)
            : expandEdit(deck, edit);
        if (editor.version !== version)
          throw editError("stale-measurement", "The document changed during measurement. Read it again and resubmit.");
        step = task.next(ops);
      } catch (error) {
        step = task.throw(error);
      }
    }
    return step.value;
  }
  /** An accept that fails before the Editor changes, for the reason of a tool error. */
  const refusedBy = ({ body }: DeckToolError): AcceptResult => ({
    ok: false,
    errors: [{ severity: "error", code: body.code, message: body.error, path: [] }],
  });
  const refused = (code: DeckToolErrorCode, message: string) => refusedBy(fail(code, message));
  const sources = new WeakMap<Proposal, Proposal>();
  function prepare(id: string, extra: Operation[]): Proposal {
    const source = tools.proposal(id);
    if (!extra.length || !source.operations) return source;
    const proposal = editor.propose({
      baseVersion: source.version,
      operations: [...source.operations, ...extra],
      origin: "llm",
      label: source.input.label ?? "AI proposal",
    });
    sources.set(proposal, source);
    return proposal;
  }
  function beginAccept(id: string): ProposalAcceptance {
    const source = tools.proposal(id);
    assertNotApplying(id);
    applying.add(id);
    let ended = false;
    const belongs = (proposal: Proposal) => proposal === source || sources.get(proposal) === source;
    return {
      reconcile(proposal) {
        if (ended || !belongs(proposal) || !proposal.preview || !sameJson(editor.deck, proposal.preview)) return;
        const status = { status: "accepted", version: editor.version } as const;
        if (record(id, status, editor.deck)) options.onProposalClosed?.(id, status);
      },
      commit(proposal) {
        if (ended) throw new Error(`The accept of proposal ${id} has ended.`);
        if (!proposals.has(id)) return refusedBy(proposalError(id));
        if (!belongs(proposal)) return refused("proposal-mismatch", "The prepared proposal does not belong to this acceptance.");
        if (editor.version !== source.version) return refused("stale-proposal", "The document changed during acceptance.");
        let status: ClosedStatus | undefined;
        // Record the proposal before the Editor's listeners hear of the change: they see it accepted, at the version of
        // this commit, even when one of them changes the document again.
        const result = editor.acceptWithCommit(proposal, ({ version, deck }) => {
          status = { status: "accepted", version };
          record(id, status, deck);
        });
        if (!result.ok) return { ok: false, errors: result.errors };
        if (status) options.onProposalClosed?.(id, status);
        return { ok: true };
      },
      release() {
        if (ended) return;
        ended = true;
        applying.delete(id);
      },
    };
  }
  const tools: DeckTools = {
    get definitions() {
      return definitions();
    },
    execute: (name, input) => toolResult(call(name, input)),
    executeAsync: async (...args) => toolResult(await callAsync(...args)),
    run: (name, input) => outcome(call(name, input)),
    runAsync: async (...args) => outcome(await callAsync(...args)),
    pending: () => [...proposals.values()],
    proposal(id) {
      const pending = proposals.get(id);
      if (!pending) throw proposalError(id);
      return current(pending);
    },
    accept(id) {
      if (hostWrites)
        return refused("accept-through-host", `Accept proposal ${id} through the host, which writes it before the editor changes.`);
      const pending = proposals.get(id);
      if (!pending) return refusedBy(proposalError(id));
      if (applying.has(id)) return refusedBy(busy(id));
      const acceptance = beginAccept(id);
      try {
        return acceptance.commit(current(pending));
      } finally {
        acceptance.release();
      }
    },
    reject(id) {
      if (!proposals.has(id)) return;
      assertNotApplying(id);
      close(id, { status: "rejected" });
    },
    proposalStatus,
    proposalError,
    latestProposal,
    proposalTarget: (id) => proposalTarget(id),
  };
  return { tools, prepare, beginAccept };
}

// Every error names a code, which agents and hosts branch on. See "An error includes" in skills/ptica/SKILL.md.
function fail(code: DeckToolErrorCode, message: string, details: Record<string, unknown> = {}): DeckToolError {
  return new DeckToolError({ error: message, ...details, code });
}

/** An edit that core, an extension or the expansion of a command refused, with the code of its error. */
function refusedEdit(error: OperationError | TextRangeError, message: string, details: Record<string, unknown> = {}): DeckToolError {
  return new DeckToolError({ error: message, ...details, code: error.code });
}

/** The code that tells an agent why a proposal it named cannot be used, by the state of the proposal. */
const PROPOSAL_ERRORS = {
  pending: "proposal-pending",
  conflicted: "proposal-conflicted",
  accepted: "proposal-accepted",
  rejected: "proposal-rejected",
  replaced: "proposal-replaced",
  unknown: "proposal-unknown",
} as const satisfies Record<ProposalStatus["status"], DeckToolErrorCode>;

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
function misplacedSlide(deck: Deck, edit: unknown, index: number): Diagnostic | undefined {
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
    path: ["edits", index, "slideId"],
  };
}

function validateEdit(edit: unknown, index: number, model: ModelValidation): Diagnostic[] {
  if (isCommand(edit)) {
    return check(model.commandSchema?.(COMMANDS[edit.type]) ?? COMMANDS[edit.type], edit, ["edits", index]) ?? [];
  }
  // Core lists only the low-level operations for an unknown type. An agent usually wants a command.
  const type = typeof edit === "object" && edit !== null ? (edit as { type?: unknown }).type : undefined;
  if (typeof type !== "string" || !Object.hasOwn(OPERATIONS, type))
    return [
      {
        severity: "error",
        code: "invalid-input",
        message: `${type === undefined ? "Each edit needs a type." : `Unknown edit type ${JSON.stringify(type)}.`} Supported types: ${ADVERTISED_EDITS.join(", ")}. Call get_edit_schema with no arguments for what each one does.`,
        path: ["edits", index, "type"],
      },
    ];
  // Operation errors come back at ["operations", 0, ...]. Move them to the position in edits.
  return validateOperations([edit], model).map((d) => ({ ...d, path: ["edits", index, ...d.path.slice(2)] }));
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
    const pt = (n: number) => n / 12700;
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
  const mid = { x: (frame.x + frame.cx / 2) / 12700, y: (frame.y + frame.cy / 2) / 12700 };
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
      return setPlainText(deck, edit.elementId, edit.text, edit.cellId, edit.textSlot);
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
        for (const [i, text] of texts.entries()) fill.push(...setPlainText(next, targets[i]!.id, text));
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
      return [copy, ...setPlainText(applyOperation(deck, copy).deck, target.id, edit.title.text)];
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

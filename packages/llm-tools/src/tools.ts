// Runs the tools. An agent's edits go into the document at once, rebased on what changed since the agent read it, and the
// change log remembers them, so that the person can look at them and take them back.
import {
  type AiChangeStep,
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
  type ChangePart,
  type Changes,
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
  sameJson,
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
import {
  attachedFrame,
  type Conflict,
  deriveTextBoxLayout,
  emptyChanges,
  imageSource,
  mergeChanges,
  tableCellsInRange,
} from "@ptica/core/engine";
import { OPERATIONS } from "@ptica/core/operations";
import { checkValue, type ModelValidation } from "@ptica/core/validation";
import type { Static, TSchema } from "typebox";
import { AgentView, elementTargets } from "./agent-view.ts";
import { type ChangeLog, unknownChange, type Write, WrittenChanges } from "./change-log.ts";
import { colorShorthand, contentColor } from "./content-format.ts";
import {
  ADVERTISED_EDITS,
  COMMANDS,
  type Command,
  EditDeckInput,
  GetEditSchemaInput,
  GetExtensionsInput,
  MAX_READ_ELEMENTS,
  ReadDeckInput,
  type Rect,
  RevertChangeInput,
  RunExtensionCommandInput,
  toolDefinitions,
} from "./definitions.ts";
import { type DesignCommand, designCommandSteps, expandDesignCommand } from "./design-content.ts";
import { editHelp, editLookup, searchEditHelp } from "./edit-help.ts";
import { expandLayout, type LayoutCommand, type SvgPreparer } from "./layout.ts";
import { leavesOut, pt, readPoints } from "./read-points.ts";
import { outline, overview, slideThemeSummary } from "./read-view.ts";
import { addTableContent, insertTableColumn, insertTableRow } from "./table-content.ts";
import { DeckToolError, editError, fail } from "./tool-error.ts";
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

export interface DeckToolsOptions {
  /** Measures text as the browser lays it out, in EMU. Used to place content again after it is created or edited. */
  measureText?: (deck: Deck, body: TextBody, width: number) => TextExtent;
  /** How many of the versions that an agent read stay as the base of a later edit. An edit on an older one has to read again. */
  snapshotLimit?: number;
  /** The fonts to choose from and the PowerPoint that is expected to open the document. The standard list by default. */
  fonts?: FontCheckOptions;
  /** Registers the original and the fallback image of SVG content (content type: svg). Without it, no SVG can be placed. */
  prepareSvg?: SvgPreparer;
  /**
   * The ID of a new change. An agent can keep an ID longer than these tools live, or mix up documents, so an ID must
   * never come again. The default is random.
   */
  changeId?: () => string;
}

/**
 * What a host does for one call, such as in another process or after a wait. Each part is optional. Without `layout` and
 * `measure` the tools measure with the measureText option, and without `commit` they commit to the Editor.
 */
export interface DeckToolsHost {
  /** Images that the host read for this call. The document gets them with the edits, which place them by asset ID. */
  assets?: readonly ImageAsset[];
  /** Lays out a command whose text the host measures. */
  layout?(deck: Deck, command: LayoutCommand): Promise<Operation[]>;
  /** The operations that fit the content to the measured text of a write that is ready to commit. */
  measure?(proposal: Proposal): Promise<Operation[]>;
  /** Waits until the person neither composes text nor drags. A rejection ends the call, such as when that takes too long. */
  settle?(): Promise<void>;
  /**
   * Commits a write, such as after storing the document. Returns false when the document changed first: the tools then
   * rebase the write and try again, and after several times report editor-busy. A host that asks the person before a
   * write can ask here, and refuses the write by throwing a DeckToolError.
   */
  commit?(proposal: Proposal): Promise<boolean>;
}

export interface DeckTools {
  readonly definitions: ReturnType<typeof toolDefinitions>;
  /** What agents changed through these tools, which the person can take back. */
  readonly changes: ChangeLog;
  /** Call a tool and return its result or its error as JSON for a language model. */
  execute(name: string, input: unknown): ToolResult;
  /**
   * execute, with what the host does for the call. A DeckToolError that the host throws is the result of the call. Any
   * other exception is thrown as it is.
   */
  executeAsync(name: string, input: unknown, host: DeckToolsHost): Promise<ToolResult>;
  /** Call a tool for a host, which passes the result on without reading it back from JSON. */
  run(name: string, input: unknown): ToolOutcome;
  /** run, with what the host does for the call, as executeAsync. */
  runAsync(name: string, input: unknown, host: DeckToolsHost): Promise<ToolOutcome>;
  /**
   * Tells the tools of a result that a tool of the host gave an agent: the version that it names, and the slides whose
   * elements it showed as that version has them, such as in a picture. The agent can then edit on that version. What the
   * user changed elsewhere stays unread, so that an edit of it is refused until the agent reads it.
   */
  shown(version: { version: number; deck: Deck }, slideIds: readonly string[]): void;
}

/** How often a write starts over because the document keeps changing before it is refused. */
const WRITE_ATTEMPTS = 20;
/** How many changes read_deck lists. */
const RECENT_CHANGES = 20;

export function createDeckTools(editor: Editor, options: DeckToolsOptions = {}): DeckTools {
  // Building the JSON Schemas of the tools takes tens of milliseconds, and hosts that only execute tools never need
  // them. Build them on first use and keep returning the same array.
  let built: ReturnType<typeof toolDefinitions> | undefined;
  const definitions = () => (built ??= toolDefinitions(editor.extensions));
  const changes = new WrittenChanges(editor, options);
  const agentView = new AgentView(editor, options.snapshotLimit ?? 20);
  const base = (version: number): Deck | DeckToolError => agentView.base(version) ?? unavailable(version, editor.version);

  const fontIssues = (deck: Deck) =>
    checkFonts(deck, options.fonts).map(({ code, font, message, targets }) => ({ code, font, message, ...(targets ? { targets } : {}) }));
  // The fonts by use, for the agent to choose from.
  const fontCatalog = () => {
    const catalog = options.fonts?.catalog ?? standardFontCatalog;
    return {
      latin: catalog.filter((font) => font.script === "latin").map((font) => font.family),
      eastAsian: catalog.filter((font) => font.script === "eastAsian").map((font) => font.family),
    };
  };
  function readDeck(input: Static<typeof ReadDeckInput>): unknown {
    const { slideId, elementId, elementIds, includeElements, includePt, includeDesigns, includePalette, includeModel, includeFonts } =
      input;
    const { deck } = editor;
    const head = { version: editor.version };
    const designs = includeDesigns ? { masters: deck.masters ?? [], masterLayouts: deck.masterLayouts ?? [] } : {};
    /** The result shows these targets. The overview also shows the settings of the deck, but it only lists the designs. */
    const show = (targets: readonly string[], settings = false) => {
      const shown = new Set(targets);
      agentView.show((target) => {
        if (target === "deck:masters" || target === "deck:masterLayouts") return !!includeDesigns;
        return shown.has(target) || (settings && !/^(?:element|slide|order):./u.test(target));
      });
    };
    if (elementId !== undefined && elementIds !== undefined) return fail("invalid-input", "Specify either elementId or elementIds.");
    if (elementIds !== undefined) {
      // Only the elements asked for, grouped by slide, with all table cells and custom data.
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
      // Each theme in use once instead of for each slide. pt.slides[].theme refers to it.
      const themes = new Map<string, ReturnType<typeof slideThemeSummary>>();
      const slideTheme = new Map<string, string>();
      for (const surface of surfaces) {
        const summary = slideThemeSummary(deck, deck.slides.find((s) => s.id === surface.id)!, !!includePalette);
        themes.set(summary.id, summary);
        slideTheme.set(surface.id, summary.id);
      }
      const view = readPoints(deck, surfaces, includeDesigns, { fullData: true });
      show(elementTargets(found.map(({ at }) => at!.element)));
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
      show(elementTargets([found.element]));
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
      const recent = recentChanges();
      const issues = fontIssues(deck);
      const listed = includePt ? deck.slides.flatMap((slide) => slide.elements) : [];
      show(
        elementTargets(listed, (element) => leavesOut(element, { cells: false })),
        true,
      );
      // Asked for both the list of elements and pt, return the elements only in pt, so that none comes twice.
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
        ...(recent.length ? { changes: recent } : {}),
        ...(includePt ? { pt: readPoints(deck, deck.slides, includeDesigns, { cells: false }) } : {}),
      };
    }
    const slide = deck.slides.find((s) => s.id === slideId);
    if (!slide) return fail("not-found", `Slide not found: ${slideId}`, { slideIds: deck.slides.map((s) => s.id) });
    show([`slide:${slideId}`, `order:${slideId}`, ...elementTargets(slide.elements, (element) => !includeModel && leavesOut(element))]);
    // The stored slide is large, since it has the format of each text with the defaults, and it stays in the conversation.
    // So it comes only on request, and otherwise the summary in pt, which has table cells and custom data too.
    return {
      ...head,
      ...(includeModel ? { slide } : { slideId: slide.id }),
      // Colors come as references to the theme, so add the colors that they resolve to, and the shades with includePalette.
      theme: slideThemeSummary(deck, slide, !!includePalette),
      ...designs,
      ...(includeModel && !includePt ? {} : { pt: readPoints(deck, [slide], includeDesigns) }),
    };
  }

  function recentChanges(): unknown[] {
    return changes
      .list()
      .slice(0, RECENT_CHANGES)
      .map(({ parts, ...about }) => {
        const [applied, takenBack] = [true, false].map((is) => parts.filter((part) => part.applied === is));
        return {
          ...about,
          ...(applied!.length ? { applied: describeParts(applied!) } : {}),
          ...(takenBack!.length ? { takenBack: describeParts(takenBack!) } : {}),
        };
      });
  }

  /** The result of a write that changes nothing names the current version. */
  const unchanged = () => {
    agentView.name();
    return { unchanged: true } as const;
  };

  /**
   * Commits a write on the current version, where `propose` rebases it. When the document changes while the host measures
   * the write or waits for the person, the write starts over, so that it merges with that change or meets it as a conflict.
   */
  function* commit(
    host: DeckToolsHost,
    propose: () => Proposal | undefined,
    { measured, expect }: { measured: boolean; expect?: (proposal: Proposal) => void },
  ): Steps<Landed | { unchanged: true } | DeckToolError> {
    for (let attempt = 0; attempt < WRITE_ATTEMPTS; attempt++) {
      const placed = propose();
      if (!placed) return unchanged();
      const refusal = refusedWrite(placed, editor.deck);
      if (refusal) return refusal;
      let proposal = placed;
      if (measured && host.measure) {
        const extra = yield* wait(() => host.measure!(placed));
        if (editor.version !== placed.version) continue;
        if (extra.length) {
          const { input, version, operations } = placed;
          const unseen = agentView
            .conflicts(placed.preview!, extra)
            .map((conflict) => ({ ...conflict, index: conflict.index + operations!.length }));
          proposal = editor.propose({ ...input, baseVersion: version, operations: [...operations!, ...extra] });
          const refused = refusedWrite(proposal, editor.deck, unseen);
          if (refused) return refused;
        }
      }
      if (host.settle) {
        yield* wait(() => host.settle!());
        if (editor.version !== proposal.version) continue;
      }
      const before = editor.deck;
      const after = proposal.preview!;
      if (sameJson(after, before)) return unchanged();
      expect?.(proposal);
      let landed: Landed | undefined;
      let current = before;
      // An edit that commits first moves the write to a later version, and the document can change again before the host
      // answers. So the event of the commit tells which version has the write.
      const stop = editor.subscribe(({ version, operations, changes, proposal: committed }) => {
        const [before, after] = [current, editor.deck];
        current = after;
        if (committed !== proposal) return;
        landed = { version, step: { before, after, operations }, changes };
        agentView.wrote(landed.step, version);
        agentView.name({ version, deck: after });
      });
      try {
        if (host.commit) {
          if (!(yield* wait(() => host.commit!(proposal)))) continue;
        } else {
          const result = editor.accept(proposal);
          if (!result.ok) return fail("invalid-document", "Cannot apply the edits.", { diagnostics: result.errors });
        }
      } finally {
        stop();
      }
      if (landed) return landed;
      // The host has the write from its own document, which the Editor read again.
      changes.takenBack(proposal);
      const step = { before, after, operations: proposal.operations! };
      agentView.wrote(step, editor.version);
      agentView.name();
      return { version: editor.version, step, changes: proposal.changes };
    }
    return fail("editor-busy", "The user keeps editing the document. Wait a moment and retry.", { version: editor.version });
  }

  function* editDeck({ baseVersion, edits, changeId, ...about }: Static<typeof EditDeckInput>, host: DeckToolsHost): Steps<unknown> {
    if (changeId !== undefined && !changes.get(changeId)) return unknownChange(changeId);
    const start = base(baseVersion);
    if (start instanceof DeckToolError) return start;
    let deck = start;
    let touched = emptyChanges();
    // Each command expands into operations on the document that the edits before it made.
    const operations: Operation[] = [];
    const apply = (ops: readonly Operation[]) => {
      for (const op of ops) {
        const applied = applyOperation(deck, op);
        deck = applied.deck;
        touched = mergeChanges(touched, applied.changes);
      }
      operations.push(...ops);
    };
    for (const asset of host.assets ?? []) apply([{ type: "insertAsset", index: deck.assets.length, asset }]);
    for (const [index, input] of edits.entries()) {
      if ((input as { type?: unknown } | null)?.type === "insertAsset")
        return fail(
          "asset-not-imported",
          `edits[${index}]: direct image registration is unavailable. Use addContent with an image path on supported hosts, svg for diagrams or icons, or assetId for a registered image.`,
          { index },
        );
      const edit = shorthand(input);
      const misplaced = misplacedSlide(deck, input, ["edits", index]);
      if (misplaced) return fail("invalid-input", "Invalid edit.", { diagnostics: [misplaced] });
      const diagnostics = validateEdit(edit, ["edits", index], editor.validation);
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
        apply(yield* expandSteps(deck, edit as Command | Operation, host));
      } catch (error) {
        // A missing target or a value out of range goes back to the agent to correct. Anything else is a fault here.
        if (!(error instanceof OperationError)) throw error;
        // An edit on an old version does not find what was added since. Name the current version.
        const stale =
          baseVersion === editor.version
            ? ""
            : `. baseVersion ${baseVersion} is older than the current version ${editor.version}. Read the deck again and use its version.`;
        return refusedEdit(error, `Cannot apply edits[${index}]: ${error.message}${stale}`, {
          index,
          ...(stale ? { latestVersion: editor.version } : {}),
        });
      }
    }
    if (options.measureText) {
      try {
        const measured = deriveTextBoxLayout(deck, touched, (body, width, slideId) => {
          const slide = deck.slides.find((s) => s.id === slideId);
          return options.measureText!(slide ? { ...deck, theme: slideTheme(deck, slide) } : deck, body, width);
        });
        operations.push(...measured);
      } catch (error) {
        if (error instanceof OperationError) return refusedEdit(error, error.message);
        throw error;
      }
    }
    const propose = () => editor.propose({ baseVersion, operations, origin: "llm", label: about.title });
    const unseen = agentView.conflicts(start, operations);
    if (unseen.length) return refusedWrite(propose(), editor.deck, unseen)!;
    let write: Write | undefined;
    const written = yield* commit(host, propose, {
      measured: true,
      expect: (proposal) => {
        write = changes.expectWrite(proposal, about, write?.id ?? changeId);
      },
    });
    if (written instanceof DeckToolError) return written;
    if ("unchanged" in written)
      return {
        version: editor.version,
        changes: { slides: [], elements: [] },
        note: "The deck already has this content, so nothing changed.",
      };
    const { version, step } = written;
    changes.written(write!, step);
    // Report only the fonts that these edits brought in. read_deck gives the issues that the deck already had.
    const known = new Set(
      fontIssues(step.before).map(
        (issue) => `${issue.code}
${issue.font}`,
      ),
    );
    const added = fontIssues(step.after).filter(
      (issue) =>
        !known.has(`${issue.code}
${issue.font}`),
    );
    const inserted = new Set(step.operations.flatMap((op) => (op.type === "insertSlide" ? [op.slide.id] : [])));
    const addedSlides = step.after.slides
      .filter((slide) => inserted.has(slide.id))
      .map((slide) => ({ slideId: slide.id, masterLayoutId: slide.masterLayoutId ?? null }));
    return {
      version,
      changeId: write!.id,
      ...(addedSlides.length ? { addedSlides } : {}),
      changes: { slides: written.changes.slides, elements: written.changes.elements },
      ...(added.length ? { fontIssues: added } : {}),
    };
  }

  function* revertChange({ changeId, slideIds }: Static<typeof RevertChangeInput>, host: DeckToolsHost): Steps<unknown> {
    if (!changes.get(changeId)) return unknownChange(changeId);
    const members = slideIds?.map((id) => `slide:${id}` as const);
    const known = describeParts(changes.parts(changeId)).slides ?? [];
    const missing = slideIds?.filter((id) => !known.includes(id)) ?? [];
    if (missing.length) return fail("not-found", `Change ${changeId} has no slide ${missing.join(", ")}.`, { slideIds: known });
    let parts: ChangePart[] = [];
    const takeBack = () => {
      const chosen = changes.parts(changeId).filter((part) => !members || members.some((member) => part.members.includes(member)));
      parts = chosen.filter((part) => part.applied);
      return changes.takeBack(changeId, members && chosen.map((part) => part.key), "llm");
    };
    // The change was measured when it was made. Measuring again could leave a trace of it.
    const written = yield* commit(host, takeBack, { measured: false });
    if (written instanceof DeckToolError) return written;
    if ("unchanged" in written)
      return { version: editor.version, changeId, status: "already-taken-back", note: "None of this is in the deck any more." };
    const edited = parts.filter((part) => part.editedSince);
    return {
      version: written.version,
      changeId,
      status: "taken-back",
      takenBack: describeParts(parts),
      ...(edited.length ? { editedSince: describeParts(edited) } : {}),
    };
  }

  /** The operations of one edit. The host lays out the commands whose text it measures. */
  function* expandSteps(deck: Deck, edit: Command | Operation, host: DeckToolsHost): Steps<Operation[]> {
    if (edit.type === "updateDesignContent" || edit.type === "removeDesignElement" || edit.type === "addDesignContent") {
      const design = designCommandSteps(deck, edit);
      let step = design.next();
      while (!step.done) step = design.next(yield* expandSteps(step.value.deck, step.value.edit, host));
      return step.value;
    }
    if (host.layout && isLayoutCommand(edit)) return yield* wait(() => host.layout!(deck, edit));
    return expandEdit(deck, edit);
  }

  const expandEdit = (deck: Deck, edit: ExpandableCommand | Operation): Operation[] =>
    isCommand(edit) ? expand(deck, edit, options, editor.extensions, editor.validation) : [edit];
  /** The tools by name. Each returns its result, or the DeckToolError of a call that failed. */
  const handlers: Record<string, (input: unknown, host: DeckToolsHost) => unknown> = {
    read_deck(input) {
      const parsed = parse(ReadDeckInput, input ?? {});
      return parsed instanceof DeckToolError ? parsed : readDeck(parsed);
    },
    *edit_deck(input, host) {
      const parsed = parse(EditDeckInput, input);
      return parsed instanceof DeckToolError ? parsed : yield* editDeck(parsed, host);
    },
    *revert_change(input, host) {
      const parsed = parse(RevertChangeInput, input);
      return parsed instanceof DeckToolError ? parsed : yield* revertChange(parsed, host);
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
          note: "Pass example as an item in edit_deck.edits. Use existing IDs from read_deck and choose unused IDs for new elements.",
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
    *run_extension_command(input, host) {
      const value = parse(RunExtensionCommandInput, input, "Invalid extension command input.");
      if (value instanceof DeckToolError) return value;
      const { command, arguments: args, ...edit } = value;
      const deck = base(value.baseVersion);
      if (deck instanceof DeckToolError) return deck;
      const commands = editor.extensions.commands().map(({ name }) => name);
      if (!commands.includes(command)) {
        const message = `No extension command is named ${command}. Add custom elements with addContent in edit_deck.`;
        return fail("unknown-edit", message, { commands });
      }
      let edits: Operation[];
      try {
        edits = editor.command(command, args, deck);
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        return fail("extension-command-failed", `Cannot execute the extension command: ${message}`);
      }
      if (!edits.length) return fail("no-changes", "The extension command made no changes with these arguments.");
      return yield* editDeck({ ...edit, edits }, host);
    },
  };
  const call = (name: string, input: unknown, host: DeckToolsHost = {}): unknown => {
    if (!Object.hasOwn(handlers, name)) return fail("unknown-tool", `Unknown tool: ${name}`, { tools: definitions().map((t) => t.name) });
    const result = handlers[name]!(input, host);
    return isSteps(result) ? runSteps(result) : result;
  };
  const callAsync = async (name: string, input: unknown, host: DeckToolsHost): Promise<unknown> => {
    try {
      return await call(name, input, host);
    } catch (error) {
      if (error instanceof DeckToolError) return error;
      throw error;
    }
  };
  return {
    get definitions() {
      return definitions();
    },
    changes,
    execute: (name, input) => toolResult(call(name, input)),
    executeAsync: async (name, input, host) => toolResult(await callAsync(name, input, host)),
    run: (name, input) => outcome(call(name, input)),
    runAsync: async (name, input, host) => outcome(await callAsync(name, input, host)),
    shown: (version, slideIds) => {
      const slides = version.deck.slides.filter((slide) => slideIds.includes(slide.id));
      const shown = new Set(slides.flatMap((slide) => [`order:${slide.id}`, ...elementTargets(slide.elements)]));
      agentView.show((target) => shown.has(target), version);
    },
  };
}

/** A write as the document has it, which is not as it was proposed when another edit came first. */
interface Landed {
  readonly version: number;
  readonly step: AiChangeStep;
  readonly changes: Changes;
}

/** A tool call in steps, each of which the host may do in another process. */
// biome-ignore lint/suspicious/noExplicitAny: each step gets the result of its own function, which `wait` gives its type.
type Steps<T> = Generator<() => unknown, T, any>;
const isSteps = (value: unknown): value is Steps<unknown> =>
  typeof value === "object" && value !== null && "next" in value && typeof value.next === "function";

function* wait<T>(run: () => T): Steps<Awaited<T>> {
  return yield run;
}

/**
 * Runs the steps to their result. An error of a step goes back into the call, which can report it. The run stays
 * synchronous until a step returns a promise, so an app whose Editor is in the same process gets its result at once.
 */
function runSteps<T>(steps: Steps<T>): T | Promise<T> {
  const resume = (next: () => IteratorResult<() => unknown, T>): T | Promise<T> => {
    let step = next();
    while (!step.done) {
      let value: unknown;
      try {
        value = step.value();
      } catch (error) {
        step = steps.throw(error);
        continue;
      }
      if (value instanceof Promise)
        return value.then(
          (settled) => resume(() => steps.next(settled)),
          (error: unknown) => resume(() => steps.throw(error)),
        );
      step = steps.next(value);
    }
    return step.value;
  };
  return resume(() => steps.next());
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

/** The commands whose text a host lays out. The type makes every LayoutCommand one of them. */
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

/** The error for a base version that the tools or the Editor no longer keep. */
const unavailable = (version: number, current: number) =>
  fail("base-unavailable", `Version ${version} is unavailable. Read the deck again with read_deck and use its version.`, {
    version: current,
  });

/** What stops a write: content that changed since the agent read it, or a document that would be invalid. */
function refusedWrite(proposal: Proposal, deck: Deck, unseen: readonly Conflict[] = []): DeckToolError | undefined {
  const { errors, input, version } = proposal;
  const conflicts = [...proposal.conflicts, ...unseen.filter(({ target }) => !proposal.conflicts.some((own) => own.target === target))];
  if (conflicts.length)
    return fail(
      "edit-conflict",
      `Nothing was applied: the content below changed after you read it, by the user or by an earlier edit of yours. Read it again with the calls in read, keep what the user changed, and retry with baseVersion ${version}.`,
      {
        conflicts: conflicts.map(({ index, code, message, target }) => ({ code, message, target, operation: input.operations[index] })),
        read: readAgain(deck, conflicts),
        version,
      },
    );
  if (errors.some(({ code }) => code === "base-too-old")) return unavailable(input.baseVersion, version);
  if (errors.length) return fail("invalid-document", "Cannot apply the edits.", { diagnostics: errors });
  return undefined;
}

/** The calls of read_deck that show the targets of conflicts as the document has them now. */
function readAgain(deck: Deck, conflicts: readonly Conflict[]): { tool: "read_deck"; arguments: object }[] {
  const elementIds = new Set<string>();
  const slideIds = new Set<string>();
  const overview = new Set<string | null>();
  for (const { target } of conflicts) {
    const [kind, id] = [target?.split(":", 1)[0], target?.slice(target.indexOf(":") + 1) ?? ""];
    if ((kind === "element" || kind === "order") && locateElement(deck, id)) elementIds.add(id);
    else if ((kind === "slide" || kind === "order") && deck.slides.some((slide) => slide.id === id)) slideIds.add(id);
    else overview.add(target);
  }
  const elements = [...elementIds];
  const calls: object[] = [...slideIds].map((slideId) => ({ slideId }));
  for (let i = 0; i < elements.length; i += MAX_READ_ELEMENTS) calls.push({ elementIds: elements.slice(i, i + MAX_READ_ELEMENTS) });
  if (overview.size) calls.push(overview.has("deck:masters") || overview.has("deck:masterLayouts") ? { includeDesigns: true } : {});
  return calls.map((args) => ({ tool: "read_deck", arguments: args }));
}

/** Parts of a change as an agent reads them: the IDs of the slides, and whether their order and the deck belong to it. */
function describeParts(parts: readonly ChangePart[]): { slides?: string[]; order?: true; deck?: true } {
  const members = parts.flatMap((part) => part.members);
  const slides = members.flatMap((member) => (member.startsWith("slide:") ? [member.slice("slide:".length)] : []));
  return {
    ...(slides.length ? { slides } : {}),
    ...(members.includes("order") ? { order: true } : {}),
    ...(members.includes("deck") ? { deck: true } : {}),
  };
}

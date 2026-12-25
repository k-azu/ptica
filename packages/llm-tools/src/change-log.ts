// History belongs to the open document. Undo and later edits leave its snapshots intact.
import { type AiChange, type AiChangeStep, type ChangePart, type Deck, type Editor, sameJson } from "@ptica/core/app-api";
import { changeUnits, joinUnits } from "@ptica/core/engine";
import { fail } from "./tool-error.ts";

export type ChangeAbout = Pick<AiChange, "title" | "request" | "summary">;

export interface ChangeEntry extends ChangeAbout {
  id: string;
  parts: ChangePart[];
  /** Version immediately after the last write. */
  version: number;
  /** Only the most recent uninterrupted run can offer the host's ordinary Undo. */
  latest: boolean;
  /** Undo took the run out of the document, and no redo brought it back. */
  undone: boolean;
}

export interface ChangeComparison extends ChangeEntry {
  before: Deck;
  deck: Deck;
}

export interface ChangeLogEvent {
  /**
   * A change that was just written, with the slides whose content the write changed. `elsewhere` is true when the write
   * also changed what none of the slides holds, such as the theme, their order, or a slide that is gone.
   */
  arrived?: { id: string; slides: string[]; elsewhere: boolean };
}

export interface ChangeLog {
  /** Newest run first, including runs that have since been undone. */
  list(): ChangeEntry[];
  get(id: string): AiChange | undefined;
  compare(id: string): ChangeComparison | undefined;
  /**
   * The next write starts a run of its own, also for the same request. A host that keeps the undo history calls it when
   * the next edit cannot join the last undo step, such as after a save, so that each run is one step.
   */
  endRun(): void;
  subscribe(listener: (event: ChangeLogEvent) => void): () => void;
}

interface Entry {
  change: AiChange;
  version: number;
  parts: ChangePart[];
  /** The key of the undo step that holds the run. */
  mergeKey: string;
}

/** The run that a write belongs to, and the key that puts the write into the undo step of the run. */
export type Run = { readonly id: string; readonly mergeKey: string };

export class WrittenChanges implements ChangeLog {
  readonly #editor: Editor;
  readonly #nextId: () => string;
  readonly #entries = new Map<string, Entry>();
  readonly #pending = new WeakSet<object>();
  readonly #listeners = new Set<(event: ChangeLogEvent) => void>();
  /** The run that the next write can continue. */
  #open: string | undefined;
  /** The runs that the document holds, from each version on where that changed. */
  readonly #held: { version: number; runs: ReadonlySet<string> }[] = [];

  constructor(editor: Editor, options: { changeId?: () => string } = {}) {
    this.#editor = editor;
    this.#nextId = options.changeId ?? randomId;
    editor.subscribe(({ proposal, version, restores }) => {
      if (restores !== undefined) this.#held.push({ version, runs: this.#heldAt(restores) });
      if (proposal && this.#pending.delete(proposal)) return;
      if (this.#entries.size) this.#emit({});
    });
  }

  expect(proposal: object): void {
    this.#pending.add(proposal);
  }

  list(): ChangeEntry[] {
    return [...this.#entries.values()].reverse().map((entry) => this.#about(entry));
  }

  #about({ change: { steps: _, ...about }, version, parts }: Entry): ChangeEntry {
    const current = this.#editor.version;
    return { ...about, parts, version, latest: version === current, undone: !this.#heldAt(current).has(about.id) };
  }

  #heldAt(version: number): ReadonlySet<string> {
    return this.#held.findLast((held) => held.version <= version)?.runs ?? new Set();
  }

  get(id: string): AiChange | undefined {
    return this.#entries.get(id)?.change;
  }

  compare(id: string): ChangeComparison | undefined {
    const entry = this.#entries.get(id);
    if (!entry) return undefined;
    const { steps } = entry.change;
    return { ...this.#about(entry), before: steps[0]!.before, deck: steps.at(-1)!.after };
  }

  /** The run with the ID while nothing came after it. An intervening edit, undo, redo or save starts another one. */
  run(id?: string): Run {
    const open = id !== undefined && id === this.#open ? this.#entries.get(id) : undefined;
    if (open?.version === this.#editor.version) return { id: open.change.id, mergeKey: open.mergeKey };
    const next = this.#nextId();
    return { id: next, mergeKey: `ai:${next}` };
  }

  endRun(): void {
    this.#open = undefined;
  }

  written({ id, mergeKey }: Run, { title, request, summary }: ChangeAbout, step: AiChangeStep, version: number): string {
    let earlier = this.#entries.get(id);
    // Something came between while the host made the write. It has a step of its own, which keeps the key it was made with.
    if (earlier && (id !== this.#open || earlier.version !== version - 1)) {
      id = this.#nextId();
      earlier = undefined;
    }
    const steps = [...(earlier?.change.steps ?? []), step];
    const change = {
      ...earlier?.change,
      id,
      title,
      ...(request?.trim() ? { request } : {}),
      ...(summary?.trim() ? { summary } : {}),
      steps,
    };
    const units = changeUnits(step.before, step.operations);
    const parts = joinUnits(
      steps[0]!.before,
      step.after,
      [...(earlier?.parts ?? []), ...units].map((unit) => unit.members),
    );
    this.#entries.set(id, { change, version, parts, mergeKey });
    this.#open = id;
    if (!earlier) this.#held.push({ version, runs: new Set([...this.#heldAt(version), id]) });
    const before = new Map(step.before.slides.map((slide) => [slide.id, slide]));
    const slides = step.after.slides.filter((slide) => !sameJson(before.get(slide.id), slide)).map((slide) => slide.id);
    const present = new Set(step.after.slides.map((slide) => `slide:${slide.id}`));
    const elsewhere = units.some(({ members }) => members.some((member) => !present.has(member)));
    this.#emit({ arrived: { id, slides, elsewhere } });
    return id;
  }

  subscribe(listener: (event: ChangeLogEvent) => void): () => void {
    this.#listeners.add(listener);
    return () => this.#listeners.delete(listener);
  }

  #emit(event: ChangeLogEvent): void {
    for (const listener of [...this.#listeners]) listener(event);
  }
}

const randomId = () => `c${Array.from({ length: 8 }, () => Math.floor(Math.random() * 36).toString(36)).join("")}`;

export const unknownChange = (id: string) =>
  fail("change-unknown", `This document has no change ${id}. read_deck lists the recent changes with their IDs.`);

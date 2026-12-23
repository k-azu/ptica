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
}

export interface ChangeComparison extends ChangeEntry {
  before: Deck;
  deck: Deck;
}

export interface ChangeLogEvent {
  arrived?: { id: string; slides: string[] };
}

export interface ChangeLog {
  /** Newest run first, including runs that have since been undone. */
  list(): ChangeEntry[];
  get(id: string): AiChange | undefined;
  compare(id: string): ChangeComparison | undefined;
  subscribe(listener: (event: ChangeLogEvent) => void): () => void;
}

interface Entry {
  change: AiChange;
  version: number;
  parts: ChangePart[];
}

export class WrittenChanges implements ChangeLog {
  readonly #editor: Editor;
  readonly #nextId: () => string;
  readonly #entries = new Map<string, Entry>();
  readonly #pending = new WeakSet<object>();
  readonly #listeners = new Set<(event: ChangeLogEvent) => void>();

  constructor(editor: Editor, options: { changeId?: () => string } = {}) {
    this.#editor = editor;
    this.#nextId = options.changeId ?? randomId;
    editor.subscribe(({ proposal }) => {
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
    return { ...about, parts, version, latest: version === this.#editor.version };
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

  /** An intervening edit, undo or redo starts a new history entry even for the same request. */
  runId(id?: string): string {
    return id && this.#entries.get(id)?.version === this.#editor.version ? id : this.#nextId();
  }

  written(id: string, { title, request, summary }: ChangeAbout, step: AiChangeStep, version: number): string {
    let earlier = this.#entries.get(id);
    if (earlier && earlier.version !== version - 1) {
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
    this.#entries.set(id, { change, version, parts });
    const before = new Map(step.before.slides.map((slide) => [slide.id, slide]));
    const slides = step.after.slides.filter((slide) => !sameJson(before.get(slide.id), slide)).map((slide) => slide.id);
    this.#emit({ arrived: { id, slides } });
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

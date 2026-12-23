// What the agents that use the tools know of a document. The version of a document does not tell: a write merges with
// what the person changed meanwhile, and a result shows only some of the document. So the tools keep apart what each
// version holds and what no result has shown, and refuse an edit that would write over the latter.
import type { Deck, Editor, Operation, SlideElement } from "@ptica/core/app-api";
import { type Conflict, changedTargets, unknownConflicts } from "@ptica/core/engine";

type Version = Pick<Editor, "version" | "deck">;

export class AgentView {
  readonly #editor: Editor;
  readonly #limit: number;
  /** The document of each version that a result named, which an edit can name as its base. */
  readonly #versions = new Map<number, Deck>();
  /** The targets that someone else changed and no result has shown since, each with the last document that an agent knew it in. */
  readonly #unseen = new Map<string, Deck>();
  /** The version of the last write of an agent to each target. */
  readonly #written = new Map<string, number>();
  /** The document up to which #unseen is complete. Undefined until an agent knows a version: it cannot be wrong about it before. */
  #deck: Deck | undefined;

  constructor(editor: Editor, limit: number) {
    this.#editor = editor;
    this.#limit = limit;
  }

  /** The document of a version that a result named, or of the current one. */
  base(version: number): Deck | undefined {
    return this.#versions.get(version) ?? (version === this.#editor.version ? this.#editor.deck : undefined);
  }

  /** A result names a version, which an edit can then name as its base. */
  name({ version, deck }: Version = this.#editor): void {
    this.#deck ??= deck;
    this.#versions.delete(version);
    this.#versions.set(version, deck);
    for (const version of this.#versions.keys()) if (this.#versions.size > this.#limit) this.#versions.delete(version);
  }

  /** A result names a version and shows some targets as the document of that version has them. */
  show(shows: (target: string) => boolean, { version, deck }: Version = this.#editor): void {
    this.name({ version, deck });
    this.#follow(this.#editor.deck);
    // What others changed again after that version stays unseen, measured from the version this result showed. A result can
    // arrive after a later write of an agent, such as a picture drawn before it. The agent knows what it wrote.
    const since = new Set(changedTargets(deck, this.#editor.deck));
    for (const target of this.#unseen.keys()) if (shows(target) && !since.has(target)) this.#unseen.delete(target);
    for (const target of since) if (shows(target) && (this.#written.get(target) ?? version) <= version) this.#unseen.set(target, deck);
  }

  /** The document took a write of an agent, which knows what it wrote, on top of what others changed before. */
  wrote({ before, after }: { before: Deck; after: Deck }, version: number): void {
    this.#follow(before);
    for (const target of changedTargets(before, after)) this.#written.set(target, version);
    this.#deck = after;
  }

  /** Where operations written for `deck` would write over a change that no result has shown. */
  conflicts(deck: Deck, operations: readonly Operation[]): Conflict[] {
    this.#follow(this.#editor.deck);
    if (!this.#unseen.size) return [];
    const differed = new Map<Deck, ReadonlySet<string>>();
    // What the person changed and then changed back is as the agent knows it.
    return unknownConflicts(deck, operations, (target) => {
      const known = this.#unseen.get(target);
      if (!known) return false;
      let targets = differed.get(known);
      if (!targets) {
        targets = new Set(changedTargets(known, this.#editor.deck));
        differed.set(known, targets);
      }
      return targets.has(target);
    });
  }

  /** Takes in what others changed. The document is compared when a call needs it, since the person can type at any time. */
  #follow(deck: Deck): void {
    if (!this.#deck) return;
    for (const target of changedTargets(this.#deck, deck)) if (!this.#unseen.has(target)) this.#unseen.set(target, this.#deck);
    this.#deck = deck;
  }
}

/** The targets of elements and of what is in them, without the elements whose content a result leaves out. */
export const elementTargets = (elements: readonly SlideElement[], leavesOut: (element: SlideElement) => boolean = () => false): string[] =>
  elements.flatMap((element) => [
    ...(leavesOut(element) ? [] : [`element:${element.id}`]),
    ...(element.type === "group" ? [`order:${element.id}`, ...elementTargets(element.children, leavesOut)] : []),
  ]);

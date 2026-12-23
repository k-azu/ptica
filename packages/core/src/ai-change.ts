// Historical snapshots of one uninterrupted run of agent writes.

import type { UnitMember } from "./change-units.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck } from "./drawing-view.ts";

/** One write of an agent. The operations are those that the editor committed, so they lead from `before` to `after`. */
export interface AiChangeStep {
  readonly before: Deck;
  readonly after: Deck;
  readonly operations: readonly Operation[];
}

/** What an agent changed for one request, in one or more writes. A step does not change once it is made. */
export interface AiChange {
  readonly id: string;
  readonly title: string;
  readonly request?: string;
  readonly summary?: string;
  readonly steps: readonly AiChangeStep[];
}

/** A group of related changes displayed together in a comparison. */
export interface ChangePart {
  key: string;
  members: UnitMember[];
}

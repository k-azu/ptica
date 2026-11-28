import { applyOperation } from "./apply.ts";
import type { Deck } from "./drawing-view.ts";
import { createEmptyDeck } from "./factory.ts";
import { addStandardMaster } from "./masters.ts";
import { copyJson } from "./snapshot.ts";

/** 作成用文書には初めから編集可能な標準マスターと既定レイアウトを持たせる。 */
export function createDeck(): Deck {
  let deck = createEmptyDeck();
  for (const operation of addStandardMaster(deck, "standard")) deck = applyOperation(deck, operation).deck;
  return copyJson(deck);
}

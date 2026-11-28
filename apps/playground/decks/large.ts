// 描画の速さを測るための大きなデッキ（サンプルの2枚 × 20 = 40枚）。pnpm browser-check perf-check で使う。
// usage: pnpm playground apps/playground/decks/large.ts
import type { SlideElement } from "@ptica/extension-office/model";
import { images, deck as sample } from "../../../packages/ooxml/examples/sample-deck.ts";

export { images };

const copy = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T;
const renamed = (el: SlideElement, n: number): SlideElement =>
  el.type === "group" ? { ...el, id: `${el.id}-${n}`, children: el.children.map((c) => renamed(c, n)) } : { ...el, id: `${el.id}-${n}` };

export const deck = copy(sample);
deck.slides = Array.from({ length: 20 }, (_, n) =>
  sample.slides.map((s) => ({ ...copy(s), id: `${s.id}-${n}`, elements: s.elements.map((e) => renamed(copy(e), n)) })),
).flat();

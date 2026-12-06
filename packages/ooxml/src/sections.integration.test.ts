import { addSection, moveSection } from "@ptica/core/engine";
import { createEmptyDeck, createSlide, Editor, setPageNumbering } from "@ptica/extension-office/model";
import { exportPptx, exportPptxParts, importPptx } from "@ptica/extension-office/pptx";
import { expect, it } from "vitest";

it("セクションはネイティブの章とページ参照として保存し、採番を変えずに往復する", () => {
  const deck = createEmptyDeck();
  deck.slides = Array.from({ length: 4 }, (_, i) => createSlide(`s${i}`));
  const e = new Editor(deck);
  for (const ops of [setPageNumbering(e.deck, { enabled: true, start: 1 }), addSection(e.deck, "sec", "本文 & まとめ", "s2")])
    expect(e.transact({ operations: ops }).ok).toBe(true);
  expect(e.transact({ operations: moveSection(e.deck, "sec", 0) }).ok).toBe(true);
  const data = exportPptx(e.deck).data;
  expect(data).toEqual(exportPptx(e.deck).data);
  expect(exportPptxParts(e.deck).data.get("ppt/presentation.xml")).toContain("p14:sectionLst");
  const loaded = importPptx(data);
  expect(loaded.diagnostics).toEqual([]);
  expect(loaded.deck.sections!.map((s) => [s.name, s.slideIds.length])).toEqual([
    ["本文 & まとめ", 2],
    ["既定のセクション", 2],
  ]);
  expect(loaded.deck.sections!.flatMap((s) => s.slideIds)).toEqual(loaded.deck.slides.map((s) => s.id));
  expect(loaded.deck.pageNumbering).toEqual({ enabled: true, start: 1 });
});

import { addSection, moveSection } from "@ptica/core/engine";
import { createEmptyDeck, createSlide, Editor, setPageNumbering } from "@ptica/extension-office/model";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../tests/fixtures/office-sdk.ts";

it("セクションはネイティブの章とページ参照として保存し、採番を変えずに往復する", async () => {
  const deck = createEmptyDeck();
  deck.slides = Array.from({ length: 4 }, (_, i) => createSlide(`s${i}`));
  const e = new Editor(deck);
  for (const ops of [setPageNumbering(e.deck, { enabled: true, start: 1 }), addSection(e.deck, "sec", "本文 & まとめ", "s2")])
    expect(e.transact({ operations: ops }).ok).toBe(true);
  expect(e.transact({ operations: moveSection(e.deck, "sec", 0) }).ok).toBe(true);
  const data = (await exportPptx(e.deck)).data;
  expect(data).toEqual((await exportPptx(e.deck)).data);
  expect((await exportPptxParts(e.deck)).data.get("ppt/presentation.xml")).toContain("p14:sectionLst");
  const loaded = importPptx(data);
  expect(loaded.diagnostics).toEqual([]);
  expect(loaded.deck.sections!.map((s) => [s.name, s.slideIds.length])).toEqual([
    ["本文 & まとめ", 2],
    ["既定のセクション", 2],
  ]);
  expect(loaded.deck.sections!.flatMap((s) => s.slideIds)).toEqual(loaded.deck.slides.map((s) => s.id));
  expect(loaded.deck.pageNumbering).toEqual({ enabled: true, start: 1 });
});

it("shortens a long section name by code points, so a surrogate pair at the limit stays whole", async () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s0")];
  const e = new Editor(deck);
  expect(e.transact({ operations: addSection(e.deck, "sec", "Short", "s0") }).ok).toBe(true);
  const files = unzipSync((await exportPptx(e.deck)).data);
  // 121 code points, where the 120th is a surrogate pair. Cutting at 120 UTF-16 units would leave half of it.
  const long = `${"a".repeat(119)}😀b`;
  files["ppt/presentation.xml"] = strToU8(strFromU8(files["ppt/presentation.xml"]!).replace('name="Short"', `name="${long}"`));
  const loaded = importPptx(zipSync(files));
  expect(loaded.deck.sections?.[0]?.name).toBe(`${"a".repeat(119)}😀`);
});

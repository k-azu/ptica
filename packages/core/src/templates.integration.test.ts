import {
  applyTablePreset,
  createEmptyDeck,
  createFrame,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  Editor,
  insertTemplateSlide,
  pasteTableTsv,
} from "@ptica/core";
import { expect, it } from "vitest";

it("テンプレートの複製と表書式は内容を保ち、Undoで戻る", () => {
  const source = new Editor(createEmptyDeck());
  source.transact({
    operations: [
      {
        type: "insertSlide",
        index: 0,
        slide: createSlide("s", [
          createTextBox("s.title", createFrame(0, 0, 1000000, 200000), createTextBody([])),
          createTable("s.table", createFrame(0, 300000, 1000000, 1000000), 2, 2),
        ]),
      },
    ],
  });
  source.transact({ operations: pasteTableTsv(source.deck, "s.table", 0, 0, "A\tB\nC\tD") });
  source.transact({ operations: applyTablePreset(source.deck, "s.table", "banded") });
  const e = new Editor(createEmptyDeck()),
    before = e.deck;
  const result = insertTemplateSlide(e.deck, source.deck, "s", "new");
  expect(e.transact({ operations: result.operations }).ok).toBe(true);
  const copied = e.deck.slides[0]!.elements[1]!;
  expect(copied.id).not.toBe("s.table");
  if (copied.type !== "table") throw new Error("Table not found.");
  expect(copied.cells[0]!.text.paragraphs[0]!.inlines[0]).toMatchObject({ text: "A" });
  expect(copied.cells[0]!.fill).toEqual({ kind: "solid", color: { kind: "theme", value: "accent1" } });
  e.undo();
  expect(e.deck).toEqual(before);
  expect(() => insertTemplateSlide({ ...e.deck, slideSize: { cx: 100, cy: 100 } }, source.deck, "s", "bad")).toThrow(
    expect.objectContaining({ code: "invalid-size" }),
  );
});

it("テンプレート背景は同じテーマなら参照を保ち、異なる場合だけ具体色にする", () => {
  const source = createEmptyDeck();
  source.slides.push({ ...createSlide("s"), background: { kind: "solid", color: { kind: "theme", value: "accent1" } } });
  for (const different of [false, true]) {
    const destination = createEmptyDeck();
    if (different) destination.theme.colors.accent1 = "112233";
    const e = new Editor(destination);
    expect(e.transact({ operations: insertTemplateSlide(e.deck, source, "s", "new").operations }).ok).toBe(true);
    expect(e.deck.slides[0]!.background).toEqual({
      kind: "solid",
      color: different ? { kind: "rgb", value: source.theme.colors.accent1 } : { kind: "theme", value: "accent1" },
    });
  }
});

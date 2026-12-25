import {
  addPlaceholder,
  addSlide,
  addStandardMaster,
  applyMasterLayout,
  createDeck,
  createEmptyDeck,
  createFrame,
  createMasterLayout,
  createShape,
  createSlide,
  deleteSlideMaster,
  Editor,
  masterGraphics,
  masterPlaceholder,
  type Operation,
  prepareMasterStyles,
  resetMasterLayout,
  setDefaultMasterLayout,
  setPlainText,
  setTextStyle,
  upsertMasterLayout,
  upsertSlideMaster,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

const run = (e: Editor, operations: Operation[]) => expect(e.transact({ operations })).toMatchObject({ ok: true });

it("未使用のマスターは配下の全レイアウトごと削除し、1回のUndoで戻る", () => {
  const e = new Editor(createDeck());
  run(e, addSlide(e.deck, "s"));
  run(e, addStandardMaster(e.deck, "spare"));
  const before = e.deck;
  run(e, deleteSlideMaster(e.deck, "spare"));
  expect(e.deck.masters).toHaveLength(1);
  expect(e.deck.masterLayouts).toHaveLength(6);
  expect(e.deck.defaultMasterLayoutId).toBe(before.defaultMasterLayoutId);
  expect(e.deck.slides).toEqual(before.slides);
  const after = e.deck;
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(before);
  expect(e.redo()?.ok).toBe(true);
  expect(e.deck).toEqual(after);
});

it("既定や使用中のレイアウトを含むマスターは、一部も削除しない", () => {
  const e = new Editor(createDeck());
  run(e, addStandardMaster(e.deck, "spare"));
  expect(() => deleteSlideMaster(e.deck, "standard")).toThrow("default");
  run(e, addSlide(e.deck, "s", 0, "spare.layout2"));
  const before = e.deck;
  expect(() => deleteSlideMaster(e.deck, "spare")).toThrow("using this");
  expect(e.deck).toBe(before);
  run(e, setDefaultMasterLayout(e.deck, "spare.layout1"));
  run(e, deleteSlideMaster(e.deck, "standard"));
  expect(e.deck.masters!.map((m) => m.id)).toEqual(["spare"]);
  expect(e.deck.masterLayouts!.every((l) => l.masterId === "spare")).toBe(true);
});
function setup() {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s")];
  const e = new Editor(deck);
  run(
    e,
    upsertSlideMaster(e.deck, {
      id: "master",
      name: "標準",
      background: deck.slides[0]!.background,
      elements: [createShape("logo", "ellipse", createFrame(0, 0, 100000, 100000)), masterPlaceholder("master-title", "title")],
    }),
  );
  run(e, createMasterLayout(e.deck, "master", "layout", "タイトル"));
  run(e, applyMasterLayout(e.deck, "s", "layout"));
  return e;
}

it("マスターの大文字指定を入力枠へ反映し、指定の削除もUndo/Redoできる", () => {
  const e = setup();
  const change = (caps: "all" | undefined) => {
    const master = structuredClone(e.deck.masters![0]!);
    for (const element of master.elements)
      if (element.type === "shape" && element.placeholder && element.text)
        for (const paragraph of element.text.paragraphs) {
          if (caps === undefined) delete paragraph.endStyle.caps;
          else paragraph.endStyle.caps = caps;
        }
    run(e, upsertSlideMaster(e.deck, master));
  };
  const caps = () => {
    const element = e.deck.slides[0]!.elements[0]!;
    return element.type === "shape" ? element.text!.paragraphs[0]!.endStyle.caps : undefined;
  };
  change("all");
  expect(caps()).toBe("all");
  const before = e.deck;
  change(undefined);
  expect(caps()).toBeUndefined();
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(before);
  expect(e.redo()?.ok).toBe(true);
  expect(caps()).toBeUndefined();
});
it("マスターの文字方向を同期し、個別変更を保ってリセットと指定削除にも追従する", () => {
  const e = setup();
  const change = (vertical: "eaVert" | undefined) => {
    const master = structuredClone(e.deck.masters![0]!);
    for (const element of master.elements)
      if (element.type === "shape" && element.placeholder && element.text) {
        if (vertical === undefined) delete element.text.vertical;
        else element.text.vertical = vertical;
      }
    run(e, upsertSlideMaster(e.deck, master));
  };
  const vertical = () => {
    const element = e.deck.slides[0]!.elements[0]!;
    return element.type === "shape" ? element.text!.vertical : undefined;
  };
  change("eaVert");
  expect(vertical()).toBe("eaVert");
  const id = e.deck.slides[0]!.elements[0]!.id;
  run(e, [{ type: "setTextBodyProps", elementId: id, props: { vertical: "vert270" } }]);
  change(undefined);
  expect(vertical()).toBe("vert270");
  run(e, resetMasterLayout(e.deck, "s"));
  expect(vertical()).toBeUndefined();
  change("eaVert");
  const before = e.deck;
  change(undefined);
  expect(vertical()).toBeUndefined();
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(before);
  expect(e.redo()?.ok).toBe(true);
  expect(vertical()).toBeUndefined();
});

it("puts only the placeholders on a slide, and shows the graphics of the master behind them", () => {
  const e = setup();
  expect(e.deck.slides[0]!.elements).toHaveLength(1);
  expect(masterGraphics(e.deck, e.deck.slides[0]!).map((e) => e.id)).toEqual(["logo"]);
  run(e, setPlainText(e.deck, { elementId: e.deck.slides[0]!.elements[0]!.id }, "実際のタイトル"));
  run(e, [{ type: "deleteElement", elementId: "logo" }]);
  expect(masterGraphics(e.deck, e.deck.slides[0]!)).toEqual([]);
});

it("原本の移動は未変更の枠へ届き、本文と個別位置を保持し、リセットで復元する", () => {
  const e = setup(),
    id = e.deck.slides[0]!.elements[0]!.id;
  run(e, setPlainText(e.deck, { elementId: id }, "本文は保持"));
  let master = e.deck.masters![0]!;
  run(
    e,
    upsertSlideMaster(e.deck, {
      ...master,
      elements: master.elements.map((el) => (el.placeholder ? { ...el, frame: { ...el.frame, x: 200000 } } : el)),
    }),
  );
  expect(e.deck.slides[0]!.elements[0]!.frame.x).toBe(200000);
  run(e, [{ type: "setElementProps", elementId: id, props: { frame: { ...e.deck.slides[0]!.elements[0]!.frame, x: 300000 } } }]);
  master = e.deck.masters![0]!;
  run(
    e,
    upsertSlideMaster(e.deck, {
      ...master,
      elements: master.elements.map((el) => (el.placeholder ? { ...el, frame: { ...el.frame, x: 400000 } } : el)),
    }),
  );
  expect(e.deck.slides[0]!.elements[0]!.frame.x).toBe(300000);
  run(e, resetMasterLayout(e.deck, "s"));
  const el = e.deck.slides[0]!.elements[0]!;
  expect(el.frame.x).toBe(400000);
  expect(el.type === "shape" && el.text!.paragraphs[0]!.inlines[0]).toMatchObject({ text: "本文は保持" });
});

it("原本の追加・削除を反映し、入力済み本文と削除済み枠を失わない", () => {
  const e = setup(),
    id = e.deck.slides[0]!.elements[0]!.id;
  run(e, [{ type: "deleteElement", elementId: id }]);
  let layout = e.deck.masterLayouts![0]!;
  run(e, upsertMasterLayout(e.deck, { ...layout, name: "改名" }));
  expect(e.deck.slides[0]!.elements).toHaveLength(0);
  run(e, resetMasterLayout(e.deck, "s"));
  layout = e.deck.masterLayouts![0]!;
  run(e, upsertMasterLayout(e.deck, { ...layout, elements: [...layout.elements, masterPlaceholder("body", "body")] }));
  expect(e.deck.slides[0]!.elements).toHaveLength(2);
  const title = e.deck.slides[0]!.elements[0]!;
  run(e, setPlainText(e.deck, { elementId: title.id }, "削除しない本文"));
  run(e, upsertMasterLayout(e.deck, { ...e.deck.masterLayouts![0]!, elements: [masterPlaceholder("body", "body")] }));
  expect(e.deck.slides[0]!.elements[0]!.placeholder).toBeUndefined();
  expect(e.deck.slides[0]!.elements).toHaveLength(2);
});

it.each([1, 7, 11])("マスター編集と個別操作のランダム列を完全にUndo/Redoできる: %i", (seed) => {
  const e = setup(),
    initial = e.deck,
    start = e.version;
  let value = seed;
  for (let i = 0; i < 35; i++) {
    value = (Math.imul(value, 1664525) + 1013904223) >>> 0;
    const master = e.deck.masters![0]!,
      el = e.deck.slides[0]!.elements[0]!;
    run(
      e,
      value % 3 === 0
        ? resetMasterLayout(e.deck, "s")
        : value % 3 === 1
          ? [{ type: "setElementProps", elementId: el.id, props: { frame: { ...el.frame, x: value % 1000000 } } }]
          : upsertSlideMaster(e.deck, {
              ...master,
              elements: master.elements.map((el) => ({ ...el, frame: { ...el.frame, x: value % 1000000 } })),
            }),
    );
  }
  const final = e.deck;
  const steps = e.version - start;
  for (let i = 0; i < steps; i++) expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(initial);
  for (let i = 0; i < steps; i++) expect(e.redo()?.ok).toBe(true);
  expect(e.deck).toEqual(final);
});

it("段落レベルごとに既定書式を更新し、本文のレベルを保持する", () => {
  const e = setup(),
    master = structuredClone(e.deck.masters![0]!);
  const source = master.elements[1]!;
  if (source.type !== "shape" || !source.text) throw new Error("入力枠がありません");
  const paragraph = source.text.paragraphs[0]!;
  source.text.paragraphs.push({ ...paragraph, level: 1, endStyle: { ...paragraph.endStyle, size: 1800 } });
  run(e, upsertSlideMaster(e.deck, master));
  const actual = e.deck.slides[0]!.elements[0]!;
  if (actual.type !== "shape" || !actual.text) throw new Error("入力枠がありません");
  run(e, [
    {
      type: "setElementProps",
      elementId: actual.id,
      props: {
        text: {
          ...actual.text,
          paragraphs: [
            {
              ...paragraph,
              level: 1,
              endStyle: { ...paragraph.endStyle, size: 1800 },
              inlines: [{ type: "text", text: "下位の項目", style: { ...paragraph.endStyle, size: 1800 } }],
            },
          ],
        },
      },
    },
  ]);
  const changed = structuredClone(e.deck.masters![0]!),
    slot = changed.elements[1]!;
  if (slot.type !== "shape" || !slot.text) throw new Error("入力枠がありません");
  slot.text.paragraphs[1]!.endStyle.size = 2200;
  run(e, upsertSlideMaster(e.deck, changed));
  expect(e.deck.slides[0]!.elements[0]).toMatchObject({
    text: { paragraphs: [{ level: 1, inlines: [{ text: "下位の項目", style: { size: 2200 } }] }] },
  });
});

it("原本の案内文字は新規スライドの本文へコピーしない", () => {
  const e = setup(),
    master = structuredClone(e.deck.masters![0]!),
    slot = master.elements[1]!;
  if (slot.type !== "shape" || !slot.text) throw new Error("入力枠がありません");
  const p = slot.text.paragraphs[0]!;
  p.inlines = [{ type: "text", text: "マスターの案内文", style: { ...p.endStyle, size: 4200 } }];
  run(e, upsertSlideMaster(e.deck, master));
  run(e, createMasterLayout(e.deck, "master", "second", "別のレイアウト"));
  run(e, [{ type: "insertSlide", index: 1, slide: createSlide("second-slide") }]);
  run(e, applyMasterLayout(e.deck, "second-slide", "second"));
  expect(e.deck.slides[1]!.elements[0]).toMatchObject({ text: { paragraphs: [{ inlines: [], endStyle: { size: 4200 } }] } });
});

it("標準のタイトル・本文は親の書式へつながり、白紙の枠数と個別の位置を保持する", () => {
  const e = new Editor(createDeck());
  run(e, addSlide(e.deck, "s", 0, e.deck.masterLayouts![1]!.id));
  const before = e.deck;
  const master = structuredClone(e.deck.masters![0]!);
  const title = master.elements.find((el) => el.placeholder?.kind === "title")!;
  const body = master.elements.find((el) => el.placeholder?.kind === "body")!;
  if (title.type !== "shape" || body.type !== "shape") throw new Error("書式枠がありません");
  expect(body.text!.paragraphs.map((p) => p.level)).toEqual([0, 1, 2, 3, 4, 5, 6, 7, 8]);
  title.text!.paragraphs[0]!.endStyle.size = 4000;
  body.text!.paragraphs[0]!.endStyle.size = 2400;
  body.text!.paragraphs[2]!.endStyle.bold = true;
  run(e, upsertSlideMaster(e.deck, master));
  const slide = e.deck.slides[0]!;
  expect(slide.elements).toHaveLength(3);
  expect(slide.elements.map((el) => el.frame)).toEqual(before.slides[0]!.elements.map((el) => el.frame));
  expect(slide.elements.map((el) => el.type === "shape" && el.text!.paragraphs[0]!.endStyle.size)).toEqual([4000, 2400, 2400]);
  expect(e.deck.masterLayouts!.find((l) => l.name === "白紙")!.elements).toHaveLength(0);
  expect(e.deck.masterLayouts![1]!.elements[1]).toMatchObject({
    text: {
      paragraphs: expect.arrayContaining([expect.objectContaining({ level: 2, endStyle: expect.objectContaining({ bold: true }) })]),
    },
  });
  expect(e.undo()?.ok).toBe(true);
  expect(e.deck).toEqual(before);
  expect(e.redo()?.ok).toBe(true);
  expect(e.deck.slides[0]!.elements).toEqual(slide.elements);
});

it("親の入力枠を後から増やしても既存レイアウトに重複枠を追加しない", () => {
  const e = new Editor(createDeck());
  const counts = e.deck.masterLayouts!.map((l) => l.elements.length);
  run(
    e,
    upsertSlideMaster(e.deck, { ...e.deck.masters![0]!, elements: [...e.deck.masters![0]!.elements, masterPlaceholder("extra", "title")] }),
  );
  expect(e.deck.masterLayouts!.map((l) => l.elements.length)).toEqual(counts);
});

it("links what follows nothing to a placeholder that a master gets, and keeps its format", () => {
  const old = createDeck();
  old.masters![0]!.elements = [];
  for (const layout of old.masterLayouts!) for (const el of layout.elements) if (el.placeholder) delete el.placeholder.sourceId;
  const title = old.masterLayouts![0]!.elements[0]!;
  if (title.type !== "shape") throw new Error("Expected a title placeholder.");
  title.text!.paragraphs[0]!.endStyle.size = 5000;
  const e = new Editor(old);
  run(e, addPlaceholder(e.deck, e.deck.masters![0]!.id, "parent", "title"));
  expect(e.deck.masterLayouts![0]!.elements[0]).toEqual({ ...title, placeholder: { kind: "title", sourceId: "parent" } });
  run(e, addSlide(e.deck, "s"));
  run(e, setTextStyle(e.deck, { elementId: "parent" }, { size: 4000, italic: true }));
  expect(e.deck.slides[0]!.elements[0]).toMatchObject({
    text: { paragraphs: [expect.objectContaining({ endStyle: expect.objectContaining({ size: 5000, italic: true }) })] },
  });
});

it("既存の独立した書式枠を参照付きに整え、個別書式・配置を保持し繰り返しても変わらない", () => {
  const old = createDeck();
  old.masters![0]!.elements = [];
  for (const layout of old.masterLayouts!) for (const el of layout.elements) if (el.placeholder) delete el.placeholder.sourceId;
  const title = old.masterLayouts![0]!.elements[0]!;
  if (title.type !== "shape") throw new Error("書式枠がありません");
  title.text!.paragraphs[0]!.endStyle.size = 5000;
  const e = new Editor(old);
  run(e, prepareMasterStyles(e.deck));
  expect(e.deck.masterLayouts![0]!.elements[0]).toMatchObject({
    frame: title.frame,
    text: { paragraphs: [expect.objectContaining({ endStyle: expect.objectContaining({ size: 5000 }) })] },
  });
  expect(e.deck.masterLayouts![0]!.elements[0]!.placeholder!.sourceId).toBeDefined();
  expect(prepareMasterStyles(e.deck)).toEqual([]);
  run(e, addSlide(e.deck, "s"));
  const master = structuredClone(e.deck.masters![0]!);
  const parent = master.elements.find((el) => el.placeholder?.kind === "title")!;
  if (parent.type !== "shape") throw new Error("書式枠がありません");
  parent.text!.paragraphs[0]!.endStyle.size = 4000;
  run(e, upsertSlideMaster(e.deck, master));
  expect(e.deck.slides[0]!.elements[0]).toMatchObject({
    text: { paragraphs: [expect.objectContaining({ endStyle: expect.objectContaining({ size: 5000 }) })] },
  });
});

it("leaves out what the source leaves out, so that a stored document reads back the same", () => {
  const e = new Editor(createDeck());
  run(e, addSlide(e.deck, "s"));
  run(e, setTextStyle(e.deck, { elementId: e.deck.masters![0]!.elements[0]!.id }, { bold: true }));
  expect(JSON.parse(JSON.stringify(e.deck))).toStrictEqual(e.deck);
});

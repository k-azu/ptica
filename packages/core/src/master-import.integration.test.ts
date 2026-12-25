import {
  addSlide,
  addStandardMaster,
  createDeck,
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createLine,
  createMasterLayout,
  createShape,
  createTable,
  Editor,
  importMasters,
  type MasterLayout,
  masterPlaceholder,
  type SlideMaster,
  upsertSlideMaster,
  validateDeck,
} from "@ptica/core/app-api";
import { expect, it } from "vitest";

function source() {
  const deck = createEmptyDeck();
  deck.theme.colors.accent1 = "123456";
  deck.assets = ["image", "unused"].map((id) => ({
    id,
    kind: "image",
    uri: `asset:${id}`,
    mimeType: "image/png",
    pixelWidth: 1,
    pixelHeight: 1,
  }));
  const editor = new Editor(deck);
  const frame = createFrame(0, 0, 1000000, 1000000);
  expect(
    editor.transact({
      operations: upsertSlideMaster(editor.deck, {
        id: "standard",
        name: "取り込み原本",
        background: { kind: "solid", color: { kind: "theme", value: "accent1" } },
        elements: [
          masterPlaceholder("title", "title"),
          masterPlaceholder("number", "slideNumber"),
          createGroup("group", [
            createImage("logo", "image", frame),
            createShape("box", "rect", frame),
            createLine(
              "connector",
              { x: 1000000, y: 500000 },
              { x: 2000000, y: 500000 },
              { connections: { start: { elementId: "box", side: "right" } } },
            ),
          ]),
          createTable("table", frame, 2, 2),
        ],
      }),
    }).ok,
  ).toBe(true);
  expect(editor.transact({ operations: createMasterLayout(editor.deck, "standard", "layout", "本文") }).ok).toBe(true);
  expect(editor.transact({ operations: addStandardMaster(editor.deck, "other") }).ok).toBe(true);
  return editor.deck;
}

it("選択したマスターと全レイアウトだけを独立コピーし、参照・画像・テーマ・番号枠を保持する", () => {
  const original = source(),
    before = JSON.stringify(original);
  const editor = new Editor(createDeck());
  editor.transact({ operations: addSlide(editor.deck, "s") });
  const target = editor.deck;
  const imported = importMasters(target, original, ["standard", "standard"]);
  expect(editor.transact({ operations: imported.operations })).toMatchObject({ ok: true });
  expect(editor.deck.slides).toEqual(target.slides);
  expect(editor.deck.defaultMasterLayoutId).toBe(target.defaultMasterLayoutId);
  expect(editor.deck.theme).toEqual(target.theme);
  expect(editor.deck.masters).toHaveLength(2);
  expect(editor.deck.masterLayouts).toHaveLength(7);
  expect(Object.values(imported.assetIds)).toEqual(["image"]);
  const master = editor.deck.masters![1]!;
  expect(master.id).toBe(imported.masterIds[0]);
  expect(master.theme!.colors.accent1).toBe("123456");
  expect(master.elements[1]).toMatchObject({ placeholder: { kind: "slideNumber" }, pageNumber: { visible: true } });
  const layout = editor.deck.masterLayouts![6]!;
  expect(layout.masterId).toBe(master.id);
  expect(layout.elements[0]!.placeholder!.sourceId).toBe(master.elements[0]!.id);
  const group = master.elements[2]!;
  if (group.type !== "group") throw new Error("グループがありません");
  expect(group.children[0]).toMatchObject({ assetId: Object.keys(imported.assetIds)[0] });
  expect(group.children[2]).toMatchObject({ connections: { start: { elementId: group.children[1]!.id, side: "right" } } });
  expect(validateDeck(editor.deck).filter((d) => d.severity === "error")).toEqual([]);
  const after = editor.deck;
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(target);
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
  expect(editor.transact({ operations: importMasters(editor.deck, original, ["standard", "other"]).operations }).ok).toBe(true);
  expect(editor.deck.masters).toHaveLength(4);
  expect(JSON.stringify(original)).toBe(before);
});

it("空文書への取り込みでも既定は設定せず、適用は別操作にする", () => {
  const editor = new Editor(createEmptyDeck());
  expect(editor.transact({ operations: importMasters(editor.deck, source(), ["other"]).operations }).ok).toBe(true);
  expect(editor.deck.defaultMasterLayoutId).toBeUndefined();
  expect(editor.deck.slides).toEqual([]);
  expect(editor.deck.assets).toEqual([]);
});

it("scales the masters and layouts of another slide size like pasted slides", () => {
  const original = source();
  const target = { ...createEmptyDeck(), slideSize: { cx: original.slideSize.cx * 2, cy: original.slideSize.cy * 3 } };
  const editor = new Editor(target);
  expect(editor.transact({ operations: importMasters(target, original, ["standard"]).operations }).ok).toBe(true);
  const place = ({ x, y, cx, cy }: { x: number; y: number; cx: number; cy: number }) => ({ x, y, cx, cy });
  const [from, to] = [original, editor.deck].map(({ masters, masterLayouts }) => [
    masters![0]!,
    masterLayouts!.find(({ name }) => name === "本文")!,
  ]);
  for (const [i, surface] of from!.entries()) {
    const { x, y, cx, cy } = surface.elements[0]!.frame;
    // All of it shows, in the middle of the higher slides.
    const shift = original.slideSize.cy / 2;
    expect(place(to![i]!.elements[0]!.frame)).toEqual({ x: x * 2, y: y * 2 + shift, cx: cx * 2, cy: cy * 2 });
  }
  const size = (surface: MasterLayout | SlideMaster) => {
    const [title] = surface.elements;
    return title?.type === "shape" ? title.text?.paragraphs[0]?.endStyle.size : undefined;
  };
  expect(size(to![0]!)).toBe(size(from![0]!)! * 2);
});

it("returns no change for a broken source, an empty choice or a wrong prefix", () => {
  const target = createDeck(),
    original = structuredClone(source());
  expect(() => importMasters(target, original, [])).toThrow("master");
  expect(() => importMasters(target, original, ["missing"])).toThrow("master");
  expect(() => importMasters(target, original, ["standard"], "不正")).toThrow("prefix");
  original.masterLayouts![0]!.masterId = "missing";
  expect(() => importMasters(target, original, ["standard"])).toThrow("master");
});

import { customAssetOperations, pasteElements } from "@ptica/core/engine";
import { customFallbackImage } from "@ptica/extension-office/app-api";
import { type CustomElement, createDeck, createFrame, createSlide, Editor, migrateDeck } from "@ptica/extension-office/model";
import { Window } from "happy-dom";
import { expect, it, vi } from "vitest";
import { type CustomRenderer, CustomRendererRegistry, createSlideView, prepareCustomAssets } from "./index.ts";

function sample() {
  const deck = createDeck();
  const element: CustomElement = {
    type: "custom",
    id: "custom",
    name: "独自",
    role: "none",
    description: "図",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension: "test:static",
    dataVersion: 1,
    data: { value: 1 },
    references: { assets: {}, elements: {} },
  };
  deck.slides.push(createSlide("s", [element]));
  const document = new Window().document as unknown as Document;
  Object.defineProperty(document, "fonts", { value: { ready: Promise.resolve() } });
  const data = Uint8Array.from(
    atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLttAAAAABJRU5ErkJggg=="),
    (char) => char.charCodeAt(0),
  );
  const render = vi.fn<NonNullable<CustomRenderer["static"]>["render"]>(async () => ({ data, pixelWidth: 1, pixelHeight: 1 }));
  const registry = new CustomRendererRegistry([
    {
      id: "test:static",
      version: 1,
      static: { revision: "1", render },
      create() {
        throw new Error("静止画出力でDOM描画は使いません");
      },
    },
  ]);
  return { deck, element, document, render, options: { document, customRenderers: registry } };
}
it("固定した文書版から生成し、原本とUndo履歴を変えず、鮮度と未知拡張を扱う", async () => {
  const { deck, element, options, render, document } = sample();
  const original = structuredClone(deck);
  const prepared = await prepareCustomAssets(deck, {}, options);
  expect(deck).toEqual(original);
  const saved = prepared.deck.slides[0]!.elements[0] as CustomElement;
  expect(customFallbackImage(saved, prepared.deck)?.type).toBe("image");
  await prepareCustomAssets(prepared.deck, prepared.images, options);
  expect(render).toHaveBeenCalledTimes(1);
  const moved = structuredClone(prepared.deck);
  const movedElement = moved.slides[0]!.elements[0] as CustomElement;
  movedElement.frame.x += 100;
  movedElement.frame.rot = 60000;
  expect(customFallbackImage(movedElement, moved)).toBeDefined();
  const view = createSlideView({ document, resolveAssetUrl: () => "data:image/png;base64,AA==" });
  view.update(moved, moved.slides[0]!);
  expect(view.element.querySelector("[data-custom-fallback] img")).not.toBeNull();
  view.dispose();
  movedElement.frame.cx += 100;
  expect(customFallbackImage(movedElement, moved)).toBeUndefined();
  await expect(prepareCustomAssets(moved, prepared.images, { document }, "export")).rejects.toThrow(/fallback image/i);
  expect(element.fallback).toBeUndefined();
});
it("画像登録と代替画像設定を同じトランザクションで適用しUndo/Redoする", async () => {
  const { deck, options } = sample();
  const ed = new Editor(deck);
  const prepared = await prepareCustomAssets(deck, {}, options);
  expect(ed.transact({ operations: customAssetOperations(deck, prepared.deck) }).ok).toBe(true);
  expect(ed.deck).toEqual(prepared.deck);
  expect(ed.undo()?.ok).toBe(true);
  expect(ed.deck).toEqual(deck);
  expect(ed.redo()?.ok).toBe(true);
  expect(ed.deck).toEqual(prepared.deck);
});
it("生成中に元データを変えても取得開始時の内容だけを保存し、失敗を伝える", async () => {
  const { deck, element, options, render } = sample();
  const promise = prepareCustomAssets(deck, {}, options);
  element.data = { value: 999 };
  const prepared = await promise;
  expect((prepared.deck.slides[0]!.elements[0] as CustomElement).data).toEqual({ value: 1 });
  render.mockRejectedValueOnce(new Error("生成失敗"));
  await expect(prepareCustomAssets(deck, {}, options)).rejects.toThrow("生成失敗");
});
it("v3の独自データをそのままv4へ移す", () => {
  const { deck } = sample();
  const old = { ...deck, schemaVersion: 3 };
  expect(migrateDeck(old)).toEqual(deck);
  expect(old.schemaVersion).toBe(3);
});

it("代替画像を持つ独自要素を別文書へコピーしても未登録ホストで表示できる", async () => {
  const { deck, options } = sample();
  const prepared = await prepareCustomAssets(deck, {}, options);
  const target = createDeck();
  target.slides.push(createSlide("target"));
  const copy = pasteElements(target, "target", prepared.deck, ["custom"]);
  const editor = new Editor(target);
  expect(editor.transact({ operations: copy.operations }).ok).toBe(true);
  const copied = editor.deck.slides[0]!.elements[0] as CustomElement;
  expect(copied.id).not.toBe("custom");
  expect(customFallbackImage(copied, editor.deck)).toBeDefined();
  expect(Object.values(copy.assetIds)).toContain(
    prepared.deck.slides[0]!.elements[0]!.type === "custom"
      ? (prepared.deck.slides[0]!.elements[0] as CustomElement).references.assets["ptica.snapshot"]
      : "",
  );
});

it("参照先の派生画像を後から生成しても、参照元の画像を古いと判定しない", async () => {
  const { deck, element, options } = sample();
  const other = { ...structuredClone(element), id: "other" };
  element.references.elements.other = other.id;
  deck.slides[0]!.elements.push(other);
  const prepared = await prepareCustomAssets(deck, {}, options);
  for (const entry of prepared.deck.slides[0]!.elements) expect(customFallbackImage(entry as CustomElement, prepared.deck)).toBeDefined();
});

it("未登録要素の画像がなくても文書保存用の元データは保持する", async () => {
  const { deck, document } = sample();
  const prepared = await prepareCustomAssets(deck, {}, { document });
  expect(prepared.deck).toEqual(deck);
  expect(prepared.diagnostics.map((diagnostic) => diagnostic.code)).toContain("custom-image-unavailable");
  await expect(prepareCustomAssets(deck, {}, { document }, "export")).rejects.toThrow(/fallback image/i);
});

it("警告通知先の例外で画像生成を止めず、reportErrorは失敗にする", async () => {
  const { deck, options, render } = sample();
  const encode = render.getMockImplementation()!;
  render.mockImplementationOnce(async (element, context) => {
    context.reportWarning?.("既定の並び順に補正しました");
    return encode(element, context);
  });
  const consoleError = vi.spyOn(console, "error").mockImplementation(() => {});
  try {
    const prepared = await prepareCustomAssets(
      deck,
      {},
      {
        ...options,
        onCustomRenderWarning: () => {
          throw new Error("通知先の失敗");
        },
      },
    );
    expect(prepared.diagnostics).toEqual([
      { severity: "warning", code: "custom-render-warning", message: "既定の並び順に補正しました", path: ["elements", "custom"] },
    ]);
    expect(prepared.deck.assets).toHaveLength(1);
    expect(consoleError).toHaveBeenCalledOnce();
  } finally {
    consoleError.mockRestore();
  }
  render.mockImplementationOnce(async (element, context) => {
    context.reportError(new Error("描画失敗"));
    return encode(element, context);
  });
  // The message names the element, so a host can tell which one blocks an export.
  await expect(prepareCustomAssets(deck, {}, options)).rejects.toThrow("Cannot render the static image of custom: Error: 描画失敗");
});

it("v3の拡張データ内に文書の予約語があっても移行時に解釈しない", () => {
  const { deck, element } = sample();
  element.data = { nested: { type: "custom", fallback: { arbitrary: true } }, values: [{ type: "table", rows: [] }] };
  const old = { ...deck, schemaVersion: 3 };
  expect(migrateDeck(old)).toEqual(deck);
});

it("単一スライドの画像準備で別スライドの未登録拡張を描画しない", async () => {
  const { deck, document } = sample();
  deck.slides.push(createSlide("plain"));
  const { prepareStaticRender } = await import("./export.ts");
  await expect(prepareStaticRender(deck, { document }, "plain")).resolves.toMatchObject({ deck });
  await expect(prepareStaticRender(deck, { document }, "s")).rejects.toThrow(/fallback image/i);
});

it("画像出力で非表示のマスターは省き、表示するマスターの拡張は準備する", async () => {
  const { deck, element, document } = sample();
  deck.slides[0]!.elements = [];
  deck.masters![0]!.elements.push(element);
  deck.slides[0]!.masterLayoutId = deck.masterLayouts![0]!.id;
  deck.slides[0]!.hideMasterGraphics = true;
  const { prepareStaticRender } = await import("./export.ts");
  await expect(prepareStaticRender(deck, { document }, "s")).resolves.toMatchObject({ deck });
  deck.slides[0]!.hideMasterGraphics = false;
  await expect(prepareStaticRender(deck, { document }, "s")).rejects.toThrow(/fallback image/i);
});

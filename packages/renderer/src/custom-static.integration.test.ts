import { type CustomElement, createDeck, createFrame, createGroup, createSlide, migrateDeck } from "@ptica/extension-office/model";
import { type CustomRenderer, CustomRendererRegistry, createSlideView } from "@ptica/renderer";
import { prepareCustomAssetSelection, prepareCustomAssets } from "@ptica/renderer/adapter";
import { StaticImageCache } from "@ptica/renderer/engine";
import { Window } from "happy-dom";
import { expect, it, vi } from "vitest";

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
it("replaces the custom elements of a copy of the document with images of them, and leaves the document as it was", async () => {
  const { deck, element, options } = sample();
  const original = structuredClone(deck);
  const prepared = await prepareCustomAssets(deck, {}, options);
  expect(deck).toEqual(original);
  const image = prepared.deck.slides[0]!.elements[0]!;
  expect(image).toMatchObject({
    type: "image",
    id: element.id,
    name: element.name,
    description: element.description,
    frame: element.frame,
  });
  if (image.type !== "image") throw new Error("The element is not an image.");
  expect(prepared.deck.assets.map((asset) => asset.id)).toEqual([image.assetId]);
  expect(prepared.images[image.assetId]?.length).toBeGreaterThan(0);
  expect(prepared.diagnostics.map((diagnostic) => diagnostic.code)).toEqual(["custom-rasterized"]);
});
it("replaces custom elements in groups and on masters", async () => {
  const { deck, element, options } = sample();
  deck.slides[0]!.elements = [createGroup("group", [{ ...structuredClone(element), id: "grouped" }])];
  deck.masters![0]!.elements.push({ ...structuredClone(element), id: "on-master" });
  const prepared = await prepareCustomAssets(deck, {}, options);
  const group = prepared.deck.slides[0]!.elements[0]!;
  expect(group.type === "group" && group.children[0]!.type).toBe("image");
  expect(prepared.deck.masters![0]!.elements.find((entry) => entry.id === "on-master")?.type).toBe("image");
});
it("draws an element on a master with the theme of the master, as its slides show it", async () => {
  const { deck, element, options, render } = sample();
  deck.slides = [];
  deck.masters![0]!.theme = { ...deck.theme, colors: { ...deck.theme.colors, accent1: "000000" } };
  deck.masters![0]!.elements.push({ ...structuredClone(element), id: "on-master" });
  await prepareCustomAssets(deck, {}, options);
  expect(render.mock.calls.map(([, context]) => context.theme)).toEqual([deck.masters![0]!.theme]);
});
it("draws with options.drawStaticImages when it is given", async () => {
  const { deck, options, render } = sample();
  const drawn = await prepareCustomAssets(deck, {}, options);
  const drawStaticImages = vi.fn(async () => drawn);
  expect(await prepareCustomAssetSelection(deck, {}, { ...options, drawStaticImages })).toBe(drawn);
  expect(drawStaticImages).toHaveBeenCalledWith(deck, {}, new Set(["custom"]));
  expect(render).toHaveBeenCalledOnce();
});
it("draws an element as it was when preparing started, and reports a failure", async () => {
  const { deck, element, options, render } = sample();
  const promise = prepareCustomAssets(deck, {}, options);
  element.data = { value: 999 };
  await promise;
  expect(render.mock.calls[0]![0].data).toEqual({ value: 1 });
  render.mockRejectedValueOnce(new Error("生成失敗"));
  await expect(prepareCustomAssets(deck, {}, options)).rejects.toThrow("生成失敗");
});
it("v3の独自データをそのままv4へ移す", () => {
  const { deck } = sample();
  const old = { ...deck, schemaVersion: 3 };
  expect(migrateDeck(old)).toEqual(deck);
  expect(old.schemaVersion).toBe(3);
});

it("a host without the renderer shows that it cannot draw an element, and cannot export it", async () => {
  const { deck, document } = sample();
  const view = createSlideView({ document });
  view.update(deck, deck.slides[0]!);
  expect(view.element.textContent).toContain("未対応の要素: test:static");
  view.dispose();
  await expect(prepareCustomAssets(deck, {}, { document })).rejects.toThrow("No renderer for the custom element: custom");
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
      {
        severity: "warning",
        code: "custom-rasterized",
        message: "Drew the custom element as a static image.",
        path: ["elements", "custom"],
      },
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
  await expect(prepareStaticRender(deck, { document }, "s")).rejects.toThrow("No renderer for the custom element");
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
  await expect(prepareStaticRender(deck, { document }, "s")).rejects.toThrow("No renderer for the custom element");
});

it("an export uses the images that a cache drew ahead, with their warnings, and a cache draws again only what changed", async () => {
  const { deck, element, options, render } = sample();
  const encode = render.getMockImplementation()!;
  render.mockImplementation(async (drawn, context) => {
    context.reportWarning?.("Sorted the categories.");
    return encode(drawn, context);
  });
  const cache = new StaticImageCache();
  await cache.fill(deck, options);
  expect(render).toHaveBeenCalledTimes(1);
  const warned = vi.fn();
  const prepared = await cache.draw(deck, {}, { ...options, onCustomRenderWarning: warned });
  expect(render).toHaveBeenCalledTimes(1);
  expect(warned).toHaveBeenCalledWith("custom", "Sorted the categories.");
  // The document and the images are those an export without a cache makes.
  expect(prepared).toEqual(await prepareCustomAssets(deck, {}, options));
  expect(render).toHaveBeenCalledTimes(2);

  const changed = structuredClone(deck);
  (changed.slides[0]!.elements[0] as CustomElement).data = { value: 2 };
  await cache.fill(changed, options);
  expect(render).toHaveBeenCalledTimes(3);
  await cache.draw(changed, {}, options);
  expect(render).toHaveBeenCalledTimes(3);
  // The cache forgets the image of the element as it was.
  await cache.draw(deck, {}, options);
  expect(render).toHaveBeenCalledTimes(4);
  expect(render.mock.calls.map(([drawn]) => drawn.data)).toEqual([element.data, element.data, { value: 2 }, element.data]);
});

it("a cache draws an element once for each theme that it appears with", async () => {
  const { deck, element, options, render } = sample();
  const master = structuredClone(deck.masters![0]!);
  master.id = "dark";
  master.elements = [];
  master.theme = { ...deck.theme, colors: { ...deck.theme.colors, accent1: "000000" } };
  deck.masters!.push(master);
  deck.masterLayouts!.push({ ...structuredClone(deck.masterLayouts![0]!), id: "dark-layout", masterId: "dark", elements: [] });
  deck.slides.push(createSlide("s2", [{ ...structuredClone(element), id: "same-theme" }]), {
    ...createSlide("s3", [{ ...structuredClone(element), id: "dark-theme" }]),
    masterLayoutId: "dark-layout",
  });
  const cache = new StaticImageCache();
  await cache.fill(deck, options);
  expect(render.mock.calls.map(([, context]) => context.theme.colors.accent1)).toEqual([deck.theme.colors.accent1, "000000"]);
  await cache.draw(deck, {}, options);
  expect(render).toHaveBeenCalledTimes(2);
});

it("a cache stops drawing when its signal aborts, and does not keep an image that failed", async () => {
  const { deck, options, render } = sample();
  const cache = new StaticImageCache();
  await cache.fill(deck, options, AbortSignal.abort());
  expect(render).not.toHaveBeenCalled();
  const encode = render.getMockImplementation()!;
  render.mockImplementationOnce(async (drawn, context) => {
    context.reportError(new Error("Failed to draw."));
    return encode(drawn, context);
  });
  await cache.fill(deck, options);
  expect(render).toHaveBeenCalledTimes(1);
  const prepared = await cache.draw(deck, {}, options);
  expect(render).toHaveBeenCalledTimes(2);
  expect(prepared.deck.assets).toHaveLength(1);
});

it("an export draws several elements at once and adds their images in the order of the document", async () => {
  const { deck, element, options, render } = sample();
  const ids = ["a", "b", "c", "d", "e", "f"];
  deck.slides[0]!.elements = ids.map((id, index) => ({ ...structuredClone(element), id, data: { value: index } }));
  const encode = render.getMockImplementation()!;
  let drawing = 0,
    most = 0;
  render.mockImplementation(async (drawn, context) => {
    most = Math.max(most, ++drawing);
    // Later elements finish first.
    await new Promise((resolve) => setTimeout(resolve, 30 - 5 * (drawn.data as { value: number }).value));
    drawing--;
    return encode(drawn, context);
  });
  const prepared = await prepareCustomAssets(deck, {}, options);
  expect(most).toBeGreaterThan(1);
  expect(most).toBeLessThanOrEqual(4);
  const assetOf = (id: string) => {
    const image = prepared.deck.slides[0]!.elements.find((entry) => entry.id === id);
    return image?.type === "image" ? image.assetId : undefined;
  };
  expect(prepared.deck.assets.map((asset) => asset.id)).toEqual(ids.map(assetOf));
});

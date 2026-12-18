import { customFallbackImage } from "@ptica/extension-office/app-api";
import { createDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { prepareCustomAssets } from "@ptica/extension-office/renderer";
import { Window } from "happy-dom";
import { View } from "vega";
import { expect, it, vi } from "vitest";
import { createVegaLite } from "./index.ts";
import { createVegaLiteRenderers } from "./renderer.ts";

it("並び順が競合するlayerの警告を保持し、提案反映用の静止画像を生成できる", async () => {
  const deck = createDeck();
  const element = createVegaLite("chart", createFrame(0, 0, 4000000, 3000000), {
    data: {
      values: [
        { category: "A", value: 2 },
        { category: "B", value: 1 },
      ],
    },
    layer: [
      {
        mark: "bar",
        encoding: { x: { field: "category", type: "nominal", sort: "ascending" }, y: { field: "value", type: "quantitative" } },
      },
      {
        mark: "point",
        encoding: { x: { field: "category", type: "nominal", sort: "descending" }, y: { field: "value", type: "quantitative" } },
      },
    ],
  });
  deck.slides.push(createSlide("slide", [element]));
  const original = structuredClone(deck);
  const document = new Window().document as unknown as Document;
  Object.defineProperty(document, "fonts", { value: { ready: Promise.resolve() } });
  const png = Uint8Array.from(
    atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLttAAAAABJRU5ErkJggg=="),
    (char) => char.charCodeAt(0),
  );
  // コンパイルとデータフローは実装を使い、DOMのないテスト環境のPNG符号化だけを置き換える。
  const encode = vi.spyOn(View.prototype, "toCanvas").mockResolvedValue({
    width: 1,
    height: 1,
    ownerDocument: document,
    toBlob: (callback: BlobCallback) => callback(new Blob([png], { type: "image/png" })),
  } as HTMLCanvasElement);
  const warning = vi.fn(),
    error = vi.fn();
  try {
    const prepared = await prepareCustomAssets(
      deck,
      {},
      {
        document,
        customRenderers: createVegaLiteRenderers(),
        onCustomRenderWarning: warning,
        onCustomRenderError: error,
      },
    );
    expect(encode).toHaveBeenCalledOnce();
    expect(prepared.diagnostics).toContainEqual(
      expect.objectContaining({
        severity: "warning",
        code: "custom-render-warning",
        message: expect.stringContaining("Domains that should be unioned has conflicting sort properties"),
      }),
    );
    expect(warning).toHaveBeenCalledWith("chart", expect.stringContaining("Sort will be set to true"));
    expect(error).not.toHaveBeenCalled();
    expect(customFallbackImage(prepared.deck.slides[0]!.elements[0] as typeof element, prepared.deck)).toBeDefined();
    expect(deck).toEqual(original);
  } finally {
    encode.mockRestore();
  }
});

it("式の構文エラーは警告に変えず、静止画像の生成を失敗させる", async () => {
  const deck = createDeck();
  deck.slides.push(
    createSlide("slide", [
      createVegaLite("chart", createFrame(0, 0, 4000000, 3000000), {
        data: { values: [{ value: 2 }] },
        mark: "point",
        transform: [{ calculate: "datum.", as: "invalid" }],
        encoding: { x: { field: "invalid", type: "quantitative" } },
      }),
    ]),
  );
  const document = new Window().document as unknown as Document;
  Object.defineProperty(document, "fonts", { value: { ready: Promise.resolve() } });
  await expect(prepareCustomAssets(deck, {}, { document, customRenderers: createVegaLiteRenderers() })).rejects.toThrow();
});

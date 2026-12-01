import { type CustomElement, createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { getDocument } from "pdfjs-dist/legacy/build/pdf.mjs";
import { beforeEach, expect, it, vi } from "vitest";
import { renderPreparedSlideCanvas } from "./export.ts";
import { exportPdf } from "./pdf.ts";

// ラスタ化だけを置き換え、文書検証・対象選択・PDF生成は実装を通す。実際の文字とリンクはslide-options-checkで検証する。
vi.mock("./export.ts", async (original) => ({
  ...(await original<typeof import("./export.ts")>()),
  renderPreparedSlideCanvas: vi.fn(
    async () =>
      ({
        width: 1,
        height: 1,
        getContext: () => ({ fillRect: vi.fn(), getImageData: () => ({ data: new Uint8ClampedArray([255, 255, 255, 255]) }) }),
      }) as unknown as HTMLCanvasElement,
  ),
}));
beforeEach(() => vi.clearAllMocks());
const document = { fonts: { ready: Promise.resolve() } } as unknown as Document;
const sample = () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("one"), { ...createSlide("hidden"), hidden: true }, createSlide("three")];
  deck.sections = [{ id: "section", name: "本文", slideIds: ["one", "hidden", "three"] }];
  return deck;
};

it.each([false, true])("セクションを保持し、指定したページだけをPDFへ出す（非表示を含む: %s）", async (includeHidden) => {
  const deck = sample(),
    original = structuredClone(deck);
  const loading = getDocument({ data: await exportPdf(deck, { document, includeHidden }), verbosity: 0 });
  const pdf = await loading.promise;
  try {
    expect(pdf.numPages).toBe(includeHidden ? 3 : 2);
    expect(vi.mocked(renderPreparedSlideCanvas).mock.calls.map(([, id]) => id)).toEqual(
      includeHidden ? ["one", "hidden", "three"] : ["one", "three"],
    );
    for (const [prepared] of vi.mocked(renderPreparedSlideCanvas).mock.calls) expect(prepared).toEqual(original);
    expect(deck).toEqual(original);
  } finally {
    await loading.destroy();
  }
});

it("非表示ページの描画拡張を要求せず、含める場合は不足を報告する", async () => {
  const deck = sample();
  const custom: CustomElement = {
    type: "custom",
    id: "custom",
    name: "独自",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension: "test:missing",
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
  };
  deck.slides[1]!.elements.push(custom);
  await expect(exportPdf(deck, { document })).resolves.toBeInstanceOf(Uint8Array);
  await expect(exportPdf(deck, { document, includeHidden: true })).rejects.toThrow(
    "No renderer or valid fallback image for the custom element",
  );
});

it("出力するページがない場合は理由を返す", async () => {
  const deck = sample();
  for (const slide of deck.slides) slide.hidden = true;
  await expect(exportPdf(deck, { document })).rejects.toThrow("No slides to export to PDF.");
  expect(renderPreparedSlideCanvas).not.toHaveBeenCalled();
});

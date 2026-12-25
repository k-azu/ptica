import { type CustomElement, createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { Window } from "happy-dom";
import { getDocument } from "pdfjs-dist/legacy/build/pdf.mjs";
import { expect, it } from "vitest";
import { exportPdf } from "./pdf.ts";

// happy-dom cannot load fonts, decode images or draw on a canvas. The host document stands in for those browser features
// and records the SVG each page draws, while validation, slide selection and PDF writing run as shipped. The pixels,
// text and links are checked in a real browser by slide-options-check.
function rasterizingDocument() {
  const document = new Window().document as unknown as Document;
  const drawn: string[] = [];
  const createElement = document.createElement.bind(document);
  Object.assign(document, {
    fonts: { ready: Promise.resolve(), status: "loaded", addEventListener: () => {} },
    createElement: (tag: string, options?: ElementCreationOptions) => {
      if (tag === "img") return Object.assign(createElement(tag, options), { decode: async () => {} });
      if (tag !== "canvas") return createElement(tag, options);
      const canvas = {
        width: 0,
        height: 0,
        getContext: () => ({
          drawImage: (image: HTMLImageElement) => drawn.push(decodeURIComponent(image.src)),
          fillRect: () => {},
          getImageData: () => ({ data: new Uint8ClampedArray(canvas.width * canvas.height * 4).fill(255) }),
        }),
      };
      return canvas;
    },
  });
  return { document, drawn };
}
const sample = () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("one"), { ...createSlide("hidden"), hidden: true }, createSlide("three")];
  deck.sections = [{ id: "section", name: "本文", slideIds: ["one", "hidden", "three"] }];
  return deck;
};

it.each([false, true])(
  "draws only the selected pages into the PDF and leaves the document unchanged (hidden included: %s)",
  async (includeHidden) => {
    const deck = sample(),
      original = structuredClone(deck);
    const { document, drawn } = rasterizingDocument();
    // Each slide is counted before it is drawn.
    const progress: [number, number, number][] = [];
    const onProgress = (current: number, total: number) => progress.push([current, total, drawn.length]);
    const loading = getDocument({ data: await exportPdf(deck, { document, includeHidden, width: 16, onProgress }), verbosity: 0 });
    const pdf = await loading.promise;
    try {
      expect(pdf.numPages).toBe(includeHidden ? 3 : 2);
      expect(progress).toEqual(
        includeHidden
          ? [
              [1, 3, 0],
              [2, 3, 1],
              [3, 3, 2],
            ]
          : [
              [1, 2, 0],
              [2, 2, 1],
            ],
      );
      expect(drawn.map((svg) => svg.match(/data-slide-id="(\w+)"/)?.[1])).toEqual(
        includeHidden ? ["one", "hidden", "three"] : ["one", "three"],
      );
      expect(deck).toEqual(original);
    } finally {
      await loading.destroy();
    }
  },
);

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
  const { document } = rasterizingDocument();
  await expect(exportPdf(deck, { document, width: 16 })).resolves.toBeInstanceOf(Uint8Array);
  await expect(exportPdf(deck, { document, includeHidden: true, width: 16 })).rejects.toThrow("No renderer for the custom element");
});

it("出力するページがない場合は理由を返す", async () => {
  const deck = sample();
  for (const slide of deck.slides) slide.hidden = true;
  const { document, drawn } = rasterizingDocument();
  await expect(exportPdf(deck, { document })).rejects.toThrow("No slides to export.");
  expect(drawn).toEqual([]);
});

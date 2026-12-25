import { getDocument } from "pdfjs-dist/legacy/build/pdf.mjs";
import { describe, expect, it } from "vitest";
import { glyphlessFont, pdfLinkUri, writePdf } from "./pdf-writer.ts";

const image = { width: 1, height: 1, data: new Uint8Array([120, 156, 99, 96, 96, 96, 0, 0, 0, 4, 0, 1]) };
const size = { width: 720, height: 405 };

async function read(data: Uint8Array) {
  const pdf = await getDocument({ data: data.slice(), useSystemFonts: false, verbosity: 0 }).promise;
  const pages = [];
  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const content = await page.getTextContent();
    const items = content.items.flatMap((item) => ("str" in item ? [item] : []));
    pages.push({ items, annotations: await page.getAnnotations() });
  }
  return pages;
}

describe("PDFの文字とリンク", () => {
  it("日本語・絵文字を位置つきで読み取れる", async () => {
    const data = writePdf(size, [
      {
        image,
        text: [
          { text: "売上高 2026", matrix: [12, 0, 0, 14, 100, 300] },
          { text: "😀ABC", matrix: [10, 0, 0, 12, 50, 200] },
        ],
        links: [],
      },
    ]);
    const [page] = await read(data);
    expect(page!.items.map((i) => i.str).join("")).toBe("売上高 2026😀ABC");
    expect(page!.items[0]!.transform[4]).toBeCloseTo(100);
    expect(page!.items[0]!.transform[5]).toBeCloseTo(300);
    expect(page!.items[0]!.width).toBeCloseTo(12 * 3);
  });

  it("ページごとに同じ文字の対応を共有する", async () => {
    const data = writePdf(size, [
      { image, text: [{ text: "あい", matrix: [10, 0, 0, 10, 0, 0] }], links: [] },
      { image, text: [{ text: "いう", matrix: [10, 0, 0, 10, 0, 0] }], links: [] },
    ]);
    expect((await read(data)).map((p) => p.items.map((i) => i.str).join(""))).toEqual(["あい", "いう"]);
  });

  it("文字のないページだけでも読める", async () => {
    const [page] = await read(writePdf(size, [{ image, text: [], links: [] }]));
    expect(page!.items).toEqual([]);
  });

  it("writes links as annotations, without those that no viewer may open", async () => {
    const data = writePdf(size, [
      {
        image,
        text: [],
        links: [
          { target: { url: "https://example.com/日本語?q=1" }, rect: [10, 20, 110, 40] },
          { target: { url: "javascript:alert(1)" }, rect: [0, 0, 10, 10] },
        ],
      },
    ]);
    const [page] = await read(data);
    expect(page!.annotations).toHaveLength(1);
    expect(page!.annotations[0]).toMatchObject({ subtype: "Link", url: "https://example.com/%E6%97%A5%E6%9C%AC%E8%AA%9E?q=1" });
    expect(page!.annotations[0]!.rect).toEqual([10, 20, 110, 40]);
    expect(pdfLinkUri("not a url")).toBeUndefined();
  });

  it("leads from a link to the page of a slide, before or after it, and leaves out a slide without a page", async () => {
    const rect = [10, 20, 110, 40] as const;
    const page = (slideId: string, ...targets: string[]) => ({
      slideId,
      image,
      text: [],
      links: targets.map((target) => ({ target: { slideId: target }, rect })),
    });
    const data = writePdf(size, [page("a", "b", "hidden"), page("b", "a")]);
    const pages = await read(data);
    expect(pages.map(({ annotations }) => annotations.length)).toEqual([1, 1]);
    const pdf = await getDocument({ data, verbosity: 0 }).promise;
    const targets = pages.map(({ annotations }) => pdf.getPageIndex(annotations[0]!.dest[0]));
    expect(await Promise.all(targets)).toEqual([1, 0]);
  });

  it("同じ入力から同じバイト列を出す", () => {
    const page = { image, text: [{ text: "あ", matrix: [1, 0, 0, 1, 0, 0] as const }], links: [] };
    expect(writePdf(size, [page])).toEqual(writePdf(size, [page]));
  });

  it("埋め込む書体のチェックサムを満たす", () => {
    const font = glyphlessFont();
    let sum = 0;
    const view = new DataView(font.buffer);
    for (let i = 0; i < font.length; i += 4) sum = (sum + view.getUint32(i)) >>> 0;
    expect(font.length % 4).toBe(0);
    expect(sum).toBe(0xb1b0afba);
  });
});

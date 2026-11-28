import { strToU8, type Zippable, zipSync } from "fflate";
import { PNG } from "pngjs";
import {
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "../../packages/extension-office/src/model.ts";
import { exportPptxParts } from "../../packages/extension-office/src/pptx.ts";

export interface GeneratedCase {
  slides: number;
  media: "shared" | "unique";
  table: boolean;
}

function picture(seed: number): Uint8Array {
  const png = new PNG({ width: 256, height: 256 });
  let state = seed;
  for (let i = 0; i < png.data.length; i += 4) {
    state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
    png.data[i] = state >>> 24;
    png.data[i + 1] = state >>> 16;
    png.data[i + 2] = state >>> 8;
    png.data[i + 3] = 255;
  }
  return PNG.sync.write(png);
}

/** 性能用の合成資料。PowerPoint由来資料や描画の期待値の代わりにはしない。 */
export function generate(config: GeneratedCase): Uint8Array {
  const deck = createEmptyDeck();
  const images = new Map<string, Uint8Array>();
  const imageCount = config.media === "shared" ? 1 : config.slides;
  for (let i = 0; i < imageCount; i++) {
    const id = `asset-${i}`;
    images.set(id, picture(i + 1));
    deck.assets.push({ id, kind: "image", mimeType: "image/png", uri: `asset:${id}`, pixelWidth: 256, pixelHeight: 256 });
  }
  for (let s = 0; s < config.slides; s++) {
    const elements = Array.from({ length: 30 }, (_, i) =>
      createTextBox(
        `s${s}-text-${i}`,
        createFrame(100000 + (i % 3) * 3000000, 100000 + Math.floor(i / 3) * 500000, 2800000, 450000),
        createTextBody([
          createParagraph([
            createTextRun(`資料${s + 1} `),
            createTextRun(`項目${i + 1} `, { bold: true }),
            createTextRun(" 00123 日本語とLatin "),
          ]),
        ]),
      ),
    );
    deck.slides.push(
      createSlide(`slide-${s}`, [
        ...elements,
        createImage(`s${s}-image`, `asset-${config.media === "shared" ? 0 : s}`, createFrame(10000000, 100000, 1000000, 1000000)),
      ]),
    );
  }
  const { data: parts } = exportPptxParts(deck, { resolveAsset: (asset) => images.get(asset.id)! });
  if (config.table) {
    const rows = Array.from(
      { length: 10 },
      (_, row) =>
        `<a:tr h="200000">${Array.from(
          { length: 5 },
          (_, col) =>
            `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${row + 1},${col + 1}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`,
        ).join("")}</a:tr>`,
    ).join("");
    const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="1000" name="評価用の表"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="100000" y="100000"/><a:ext cx="5000000" cy="2000000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${'<a:gridCol w="1000000"/>'.repeat(5)}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
    for (let i = 1; i <= config.slides; i++) {
      const name = `ppt/slides/slide${i}.xml`;
      parts.set(name, (parts.get(name) as string).replace("</p:spTree>", `${table}</p:spTree>`));
    }
  }
  const files: Zippable = {};
  for (const [name, data] of parts)
    files[name] = [typeof data === "string" ? strToU8(data) : data, { mtime: new Date("1980-01-01T00:00:00Z") }];
  return zipSync(files, { level: 6 });
}

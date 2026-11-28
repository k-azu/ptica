// 出力の確認用のサンプルデッキ。basic.ts（PowerPointで開く用）と検証テストで使う。
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  createTextStyle,
  degrees,
  inches,
} from "@ptica/extension-office/model";
import { zlibSync } from "fflate";

const frame = (x: number, y: number, cx: number, cy: number) => createFrame(inches(x), inches(y), inches(cx), inches(cy));
const at = (x: number, y: number) => ({ x: inches(x), y: inches(y) });

export const deck = createEmptyDeck();
deck.assets.push({ id: "gradient", kind: "image", mimeType: "image/png", uri: "generated:gradient", pixelWidth: 64, pixelHeight: 64 });

// 1枚目：テキスト
const bulletStyle = { kind: "char", char: "•", size: 100000 } as const;
deck.slides.push(
  createSlide("text", [
    createTextBox(
      "title",
      frame(0.5, 0.4, 12.333, 1),
      createTextBody([createParagraph([createTextRun("cupptx 出力テスト：テキスト", { size: 3600, bold: true })])]),
    ),
    createTextBox(
      "body",
      frame(0.5, 1.6, 6.5, 5),
      createTextBody([
        createParagraph([
          createTextRun("日本語と English の混在。"),
          createTextRun("太字", { bold: true }),
          createTextRun("・"),
          createTextRun("斜体", { italic: true }),
          createTextRun("・"),
          createTextRun("下線", { underline: "single" }),
          createTextRun("・"),
          createTextRun("取り消し線", { strike: true }),
        ]),
        createParagraph([
          createTextRun("H"),
          createTextRun("2", { baseline: -25000 }),
          createTextRun("O と x"),
          createTextRun("2", { baseline: 30000 }),
        ]),
        createParagraph([createTextRun("段落内の改行の前"), { type: "break", style: createTextStyle() }, createTextRun("改行の後")]),
        createParagraph([createTextRun("記号の箇条書き（レベル0）")], {
          bullet: bulletStyle,
          marginLeft: inches(0.25),
          indent: -inches(0.25),
        }),
        createParagraph([createTextRun("記号の箇条書き（レベル1）")], {
          bullet: bulletStyle,
          level: 1,
          marginLeft: inches(0.5),
          indent: -inches(0.25),
        }),
        createParagraph([createTextRun("番号付き（3から）")], {
          bullet: { kind: "number", scheme: "arabicPeriod", startAt: 3 },
          marginLeft: inches(0.25),
          indent: -inches(0.25),
        }),
        createParagraph(
          [
            createTextRun(
              "行間150%・段落前12pt。禁則（、。」）の確認用の長めの文章です。折り返し位置がWebとPowerPointでどう変わるかを見ます。",
            ),
          ],
          {
            lineSpacing: { kind: "percent", value: 150000 },
            spaceBefore: { kind: "points", value: 1200 },
          },
        ),
        createParagraph([
          createTextRun("リンク（example.com）", {
            link: { url: "https://example.com/" },
            underline: "single",
            color: { kind: "theme", value: "hlink" },
          }),
        ]),
        createParagraph(
          [
            createTextRun("右寄せ・RGB色・明朝体", {
              color: { kind: "rgb", value: "C00000" },
              fonts: { latin: { kind: "name", value: "Times New Roman" }, eastAsian: { kind: "name", value: "游明朝" } },
            }),
          ],
          { align: "right" },
        ),
      ]),
    ),
    createTextBox(
      "box",
      frame(7.5, 1.6, 5.3, 2),
      createTextBody([createParagraph([createTextRun("中央揃え・上下中央・塗りと枠線あり")], { align: "center" })], { anchor: "middle" }),
      {
        fill: { kind: "solid", color: { kind: "theme", value: "lt2" } },
        line: { kind: "solid", color: { kind: "theme", value: "accent1" }, width: 19050, dash: "dash", headEnd: noEnd(), tailEnd: noEnd() },
      },
    ),
  ]),
);

// 2枚目：図形・線・画像・グループ
deck.slides.push(
  createSlide("shapes", [
    createTextBox(
      "title2",
      frame(0.5, 0.4, 12.333, 1),
      createTextBody([createParagraph([createTextRun("cupptx 出力テスト：図形", { size: 3600, bold: true })])]),
    ),
    createShape("rect", "rect", frame(0.5, 1.6, 2.5, 1.5)),
    createShape("round", "roundRect", frame(3.5, 1.6, 2.5, 1.5), {
      adjustments: { adj: 30000 },
      fill: { kind: "solid", color: { kind: "theme", value: "accent3" } },
    }),
    createShape("ellipse", "ellipse", frame(6.5, 1.6, 2, 1.5), {
      fill: { kind: "solid", color: { kind: "theme", value: "accent2", alpha: 50000 } },
      line: { kind: "solid", color: { kind: "theme", value: "dk1" }, width: 25400, dash: "solid", headEnd: noEnd(), tailEnd: noEnd() },
    }),
    createShape(
      "rotated",
      "roundRect",
      { ...frame(9.3, 1.6, 3, 1.5), rot: degrees(15), flipH: true },
      {
        text: createTextBody(
          [createParagraph([createTextRun("回転15°＋左右反転", { color: { kind: "theme", value: "lt1" } })], { align: "center" })],
          { anchor: "middle" },
        ),
      },
    ),
    createLine("line", at(0.5, 4), at(3, 4)),
    createLine("arrow", at(3.5, 5.5), at(6, 3.8), { arrow: true }),
    createImage("image", "gradient", frame(6.5, 3.6, 2, 2)),
    createImage("cropped", "gradient", frame(9, 3.6, 1.5, 2), {
      crop: { left: 25000, top: 0, right: 0, bottom: 0 },
      description: "左を25%トリミングした画像",
    }),
    createGroup(
      "group",
      [
        createShape("g-rect", "rect", frame(0.6, 5.6, 1.2, 0.8), { fill: { kind: "solid", color: { kind: "theme", value: "accent5" } } }),
        createShape("g-ellipse", "ellipse", frame(2, 5.8, 1, 1), { fill: { kind: "solid", color: { kind: "theme", value: "accent6" } } }),
      ],
      { rot: degrees(-10) },
    ),
  ]),
);

function noEnd() {
  return { type: "none", width: "med", length: "med" } as const;
}

/** 左上から右下へのグラデーションの PNG を作る。 */
function gradientPng(size: number): Uint8Array {
  const raw = new Uint8Array(size * (size * 3 + 1));
  for (let y = 0; y < size; y++) {
    raw[y * (size * 3 + 1)] = 0; // フィルタなし
    for (let x = 0; x < size; x++) {
      const i = y * (size * 3 + 1) + 1 + x * 3;
      raw[i] = Math.round((x / (size - 1)) * 255);
      raw[i + 1] = 96;
      raw[i + 2] = Math.round((y / (size - 1)) * 255);
    }
  }
  const ihdr = new Uint8Array(13);
  new DataView(ihdr.buffer).setUint32(0, size);
  new DataView(ihdr.buffer).setUint32(4, size);
  ihdr.set([8, 2, 0, 0, 0], 8); // 8bit RGB
  return concat([
    new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", ihdr),
    chunk("IDAT", zlibSync(raw)),
    chunk("IEND", new Uint8Array()),
  ]);
}

function chunk(type: string, data: Uint8Array): Uint8Array {
  const body = concat([new TextEncoder().encode(type), data]);
  const out = new Uint8Array(12 + data.length);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length);
  out.set(body, 4);
  view.setUint32(8 + data.length, crc32(body));
  return out;
}

function crc32(bytes: Uint8Array): number {
  let c = 0xffffffff;
  for (const b of bytes) {
    c ^= b;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  return (c ^ 0xffffffff) >>> 0;
}

function concat(parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let offset = 0;
  for (const p of parts) {
    out.set(p, offset);
    offset += p.length;
  }
  return out;
}

export const images: Record<string, Uint8Array> = { gradient: gradientPng(64) };

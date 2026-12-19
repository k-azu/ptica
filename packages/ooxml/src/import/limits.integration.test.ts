import { createEmptyDeck, createFrame, createImage, createSlide } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { exportPptx, importPptx } from "../../../../tests/fixtures/office-sdk.ts";

// 100MiBの画像のCRCを計算する試験。タイムアウトは停止の検出だけに使う。
const LARGE_TEST_TIMEOUT = 60_000;
it(
  "100MiBを超えるPPTXも既定の上限で取り込める",
  async () => {
    const deck = createEmptyDeck();
    deck.assets.push({ id: "big", kind: "image", uri: "asset:big", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
    deck.slides.push(createSlide("s", [createImage("i", "big", createFrame(0, 0, 100, 100))]));
    const bytes = new Uint8Array(101 * 1024 * 1024);
    // PNGの署名とIHDR（幅1・高さ1）。取り込みは見出しだけを読む。
    bytes.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 1, 0, 0, 0, 1]);
    // 圧縮が効かない画像と同じ大きさにする。
    for (let i = 64; i < bytes.length; i += 4096) bytes[i] = (i * 2654435761) >>> 24;
    const { data } = await exportPptx(deck, { resolveAsset: () => bytes });
    const imported = importPptx(data);
    expect(Object.values(imported.images).map((image) => image.length)).toEqual([bytes.length]);
  },
  LARGE_TEST_TIMEOUT,
);

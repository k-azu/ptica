import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { createPrintDocument } from "./print.ts";

// 配置とスタイルの固定はブラウザが必要なので、pdf-print-checkで検証する。ここでは描画の前に決まる条件だけを見る。
it("印刷するスライドが無ければ、描画を始める前に知らせる", async () => {
  const deck = createEmptyDeck();
  await expect(createPrintDocument(deck)).rejects.toThrow("No slides to print.");
  deck.slides = [{ ...createSlide("hidden"), hidden: true }];
  await expect(createPrintDocument(deck)).rejects.toThrow("No slides to print.");
});

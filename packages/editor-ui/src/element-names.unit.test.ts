import { createFrame, createGroup, createParagraph, createShape, createTable, createTextBody, createTextRun } from "@ptica/core";
import { expect, it } from "vitest";
import { elementTitle } from "./element-names.ts";

const frame = createFrame(0, 0, 1000000, 1000000);
const text = (words: string) => createTextBody([createParagraph([createTextRun(words)])]);

it("calls an element by its text, then by the name that someone gave it, and never by its ID", () => {
  const id = "element-3f2a";
  expect(elementTitle("図形", createShape(id, "rect", frame))).toBe("図形");
  expect(elementTitle("グループ", createGroup(id, [createShape("child", "rect", frame)]))).toBe("グループ");
  expect(elementTitle("図形", createShape(id, "rect", frame, { name: "正方形/長方形 3" }))).toBe("図形「正方形/長方形 3」");
  expect(elementTitle("図形", createShape(id, "rect", frame, { name: "正方形/長方形 3", text: text("計画") }))).toBe("図形「計画」");
  expect(elementTitle("テキスト", createShape(id, "rect", frame, { text: text("既存顧客の継続率を6月までに95%へ引き上げる") }))).toBe(
    "テキスト「既存顧客の継続率を6月までに95%へ引き…」",
  );
  expect(elementTitle("表", createTable(id, frame, 1, 1))).toBe("表");
});

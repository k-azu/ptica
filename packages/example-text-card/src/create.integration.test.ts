import { createFrame } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { createTextCard, createTextCardExtensions, TEXT_CARD_ID } from "./index.ts";

it("配置から作るカードは、見出しと本文を名前付き本文に入れ、挿入と同じ内容になる", () => {
  const extensions = createTextCardExtensions();
  const frame = createFrame(0, 0, 3200000, 1800000);
  const element = extensions.createElement(TEXT_CARD_ID, "card", { title: "見出し", body: "1行目\n2行目" }, frame);
  expect(element).toEqual(createTextCard("card", frame, "見出し", "1行目\n2行目"));
  expect(() => extensions.createElement(TEXT_CARD_ID, "bad", { title: "見出し" }, frame)).toThrow(
    expect.objectContaining({ code: "extension-input" }),
  );
});

import { createEmptyDeck, createFrame, createSlide, validateDeck } from "@ptica/extension-office/model";
import { createVennDiagram, readSmartArt } from "@ptica/extension-smartart";
import { expect, it } from "vitest";

it("原本なしで1〜7項目のベン図を作り、円と本文を編集可能な別要素として持つ", () => {
  for (let count = 1; count <= 7; count++) {
    const frame = createFrame(100, 200, 1000000, 1000000);
    const group = createVennDiagram(
      "venn",
      frame,
      Array.from({ length: count }, (_, i) => `項目${i + 1}\n本文`),
    );
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [group]));
    expect(validateDeck(deck)).toEqual([]);
    expect(group.children).toHaveLength(count * 2);
    expect(readSmartArt(group)!.nodes).toHaveLength(count);
    expect(new Set(group.children.map((el) => el.id)).size).toBe(count * 2);
    expect(group.children[0]).toMatchObject({ geometry: "ellipse", fill: { color: { alpha: 50000 } } });
    expect(group.children[1]).toMatchObject({ text: { paragraphs: [{}, {}] } });
    expect(group.frame).toEqual(frame);
  }
  const single = createVennDiagram("one", createFrame(100, 200, 1000000, 1000000), ["単独"]);
  expect(single.children[0]!.frame).toMatchObject({ x: 50100, y: 50200, cx: 900000, cy: 900000 });
  expect(() => createVennDiagram("bad", single.frame, [])).toThrow(/1–7/);
  expect(() => createVennDiagram("bad", single.frame, Array(8).fill("項目"))).toThrow(/1–7/);
});

it("3項目のベン図は表示図形の外接枠を中央へ寄せ、本文も同じ量だけ移動する", () => {
  const group = createVennDiagram("v", createFrame(0, 0, 5486400, 5486400));
  // PowerPointの直接PNGと保存後のdrawingで確認した、上下余白の非対称分。
  expect(group.children[0]!.frame).toMatchObject({ x: 960120, y: 240030, cx: 3566160, cy: 3566160 });
  expect(group.children[1]!.frame).toMatchObject({ x: 1316736, y: 1131570 });
});

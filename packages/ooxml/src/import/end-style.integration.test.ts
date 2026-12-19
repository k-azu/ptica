import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type TextBody,
  validateDeck,
} from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../../tests/fixtures/office-sdk.ts";

async function fixture(paragraph: string, table: boolean) {
  const deck = createEmptyDeck();
  const frame = createFrame(0, 0, 3000000, 3000000);
  deck.slides.push(
    createSlide("s", [
      table ? createTable("t", frame, 1, 1) : createTextBox("t", frame, createTextBody([createParagraph([createTextRun("本文")])])),
    ]),
  );
  const parts = (await exportPptxParts(deck)).data;
  const slide = parts.get("ppt/slides/slide1.xml") as string;
  parts.set(
    "ppt/slides/slide1.xml",
    slide.replace(
      /<(p|a):txBody>[\s\S]*?<\/\1:txBody>/,
      (_, prefix: string) =>
        `<${prefix}:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="2800" b="1"/></a:lvl1pPr></a:lstStyle><a:p>${paragraph}</a:p></${prefix}:txBody>`,
    ),
  );
  return zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
}
function body(deck: ReturnType<typeof importPptx>["deck"]): TextBody {
  const element = deck.slides[0]!.elements[0]!;
  if (element.type === "table") return element.cells[0]!.text;
  if (element.type !== "shape" || !element.text) throw new Error("本文がありません");
  return element.text;
}
const run = '<a:r><a:rPr sz="1800" b="0"/><a:t>A</a:t></a:r>';
describe.each([false, true])("PPTXの段落末書式（表セル=%s）", (table) => {
  it.each([
    [run, 1800, false],
    [`<a:r><a:rPr sz="1200"/><a:t>前</a:t></a:r>${run}`, 1800, false],
    [`${run}<a:br><a:rPr sz="1400"/></a:br>`, 1400, true],
    ['<a:fld id="{00000000-0000-0000-0000-000000000000}" type="datetime"><a:rPr sz="1600"/><a:t>表示</a:t></a:fld>', 1600, true],
    ["", 2800, true],
    [`${run}<a:endParaRPr sz="3200" b="1"/>`, 3200, true],
    [`${run}<a:endParaRPr b="0"/>`, 2800, false],
    [`${run}<a:endParaRPr/>`, 2800, true],
    ['<a:endParaRPr sz="2400"/>', 2400, true],
  ])("末尾のランを省略時の既定とし、明示指定と空段落を保持する: %s", async (xml, size, bold) => {
    const result = importPptx(await fixture(xml, table));
    const p = body(result.deck).paragraphs[0]!;
    expect(p.endStyle).toMatchObject({ size, bold });
    if (xml === run) expect(p.endStyle).toEqual(p.inlines[0]!.style);
    expect(validateDeck(result.deck).filter((d) => d.severity === "error")).toEqual([]);
    const roundtrip = importPptx((await exportPptx(result.deck)).data);
    expect(body(roundtrip.deck).paragraphs[0]!.endStyle).toEqual(p.endStyle);
  });
});

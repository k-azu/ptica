import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { changeListLevel } from "../../packages/core/src/index.ts";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  points,
  setParagraphStyle,
} from "../../packages/extension-office/src/model.ts";
import { exportPptx } from "../../packages/extension-office/src/pptx.ts";

export interface DefaultCase {
  id: string;
  kind: "char" | "number";
  font: string;
  size: number;
  level: number;
  marginLeft?: number;
  indent?: number;
  char?: string;
  bulletFont?: string;
  numberThenChar?: boolean;
  remove?: boolean;
}
const reference = JSON.parse(readFileSync(new URL("./fixtures/bullet-defaults.json", import.meta.url), "utf8")) as {
  cases: { kind: "char" | "number"; font: string; size: number }[];
};
export const cases: DefaultCase[] = reference.cases
  .filter((c) => c.size >= 800 && c.size <= 7200)
  .map((c, i) => ({ id: `defaults-${i}`, kind: c.kind, font: c.font, size: c.size, level: 0 }));
function add(c: Omit<DefaultCase, "id">): void {
  cases.push({ id: `defaults-${cases.length}`, ...c });
}
for (const kind of ["char", "number"] as const) for (let level = 1; level < 9; level++) add({ kind, level, font: "Arial", size: 2400 });
for (const char of ["●", "○", "■", "◆", "✓", "→"]) add({ kind: "char", level: 0, font: "Arial", size: 2400, char });
add({ kind: "char", level: 0, font: "Arial", size: 2400, char: "l", bulletFont: "Wingdings" });
for (const kind of ["char", "number"] as const)
  for (const [left, indent] of [
    [30, 0],
    [30, -12],
    [30, 3],
    [0, -12],
    [30, -60],
  ])
    add({ kind, level: 0, font: "Arial", size: 2400, marginLeft: points(left!), indent: points(indent!) });
for (const size of [1200, 2400, 3600]) add({ kind: "char", level: 0, font: "Arial", size, numberThenChar: true });
add({ kind: "char", level: 2, font: "Arial", size: 2400, remove: true });
add({ kind: "number", level: 0, font: "Arial", size: 2400, marginLeft: points(30), indent: -points(12), remove: true });
export const requiredFonts = [...new Set([...cases.map((c) => c.font), "Wingdings", "Segoe UI Symbol"])];
export const caseSource = `${JSON.stringify(cases, null, 2)}\n`;
const initial = createEmptyDeck();
initial.slideSize = { cx: points(960), cy: points(540) };
for (const [index, c] of cases.entries()) {
  const page = Math.floor(index / 4);
  initial.slides[page] ??= createSlide(`defaults-slide-${page}`);
  initial.slides[page]!.elements.push(
    createTextBox(
      c.id,
      createFrame(points(24), points(12 + (index % 4) * 130), points(850), points(120)),
      createTextBody([
        createParagraph(
          [
            createTextRun("Body", {
              size: c.size,
              fonts: { latin: { kind: "name", value: c.font }, eastAsian: { kind: "name", value: c.font } },
            }),
          ],
          {
            marginLeft: c.marginLeft ?? 0,
            indent: c.indent ?? 0,
          },
        ),
      ]),
    ),
  );
}
const editor = new Editor(initial);
for (const c of cases) {
  const target = { elementId: c.id };
  const char = {
    kind: "char",
    char: c.char ?? "•",
    size: 100000,
    font: { kind: "name", value: c.bulletFont ?? "Arial" },
  } as const;
  const number = { kind: "number", scheme: "arabicPeriod", startAt: 1 } as const;
  const apply = (operations: Parameters<Editor["transact"]>[0]["operations"]) => {
    const result = editor.transact({ operations });
    if (!result.ok) throw new Error(`箇条書きの設定に失敗しました: ${c.id}`);
  };
  apply(setParagraphStyle(editor.deck, target, { bullet: c.kind === "char" ? char : number }));
  if (c.numberThenChar) {
    apply(setParagraphStyle(editor.deck, target, { bullet: number }));
    apply(setParagraphStyle(editor.deck, target, { bullet: char }));
  }
  for (let level = 0; level < c.level; level++) apply(changeListLevel(editor.deck, target, 1));
  if (c.remove) apply(setParagraphStyle(editor.deck, target, { bullet: { kind: "none" } }));
}
export const deck = editor.deck;
if (import.meta.main) {
  const output = process.argv[2];
  if (!output) throw new Error("合成資料の保存先を指定してください");
  mkdirSync(output, { recursive: true });
  writeFileSync(resolve(output, "cases.json"), caseSource);
  writeFileSync(resolve(output, "ptica.pptx"), exportPptx(deck).data);
  console.log(`${cases.length}条件の操作入力とPticaのPPTXを保存しました`);
}

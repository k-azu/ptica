import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/core";
import { sampleVegaLiteSpec, vegaLiteExtension } from "@ptica/extension-vega-lite";
import { createVegaLiteRenderers } from "@ptica/extension-vega-lite/renderer";
import { createDeckTools } from "@ptica/llm-tools";
import { createRenderSdk } from "@ptica/sdk/render";
import { TextEditing } from "@ptica/text-editor";

const sdk = createRenderSdk({ ...vegaLiteExtension, renderers: createVegaLiteRenderers() });
const deck = createEmptyDeck();
const frame = createFrame(127000, 127000, 2600000, 650000);
deck.slides.push(
  createSlide("s", [
    createTextBox("title", frame, createTextBody([createParagraph([createTextRun("下書き")])])),
    createTable("table", { ...frame, y: 1000000 }, 1, 1),
    createShape(
      "triangle",
      "triangle",
      { ...frame, y: 2100000 },
      {
        fill: {
          kind: "gradient",
          angle: 2700000,
          scaled: false,
          stops: [
            { position: 0, color: { kind: "rgb", value: "115577" } },
            { position: 100000, color: { kind: "rgb", value: "CCEEFF", alpha: 60000 } },
          ],
        },
      },
    ),
  ]),
);
const editor = sdk.createEditor(deck);
const tools = createDeckTools(editor);
const session = new TextEditing({ editor, elementId: "title", selection: { anchor: 1, focus: 1 } });

export function start() {
  const pending = tools.execute("propose_edits", {
    baseVersion: editor.version,
    label: "本文",
    edits: [{ type: "setPlainText", elementId: "title", text: "本" }],
  });
  if (pending.isError || !tools.accept(JSON.parse(pending.content).proposalId).ok) throw new Error("編集提案を確定できません");
  const slide = sdk.renderSlide(editor.deck, "s");
  document.body.append(slide);
  const text = slide.querySelector<HTMLElement>('[data-element-id="title"] .cx-text');
  if (text?.textContent?.replaceAll("\u200b", "") !== "本") throw new Error("確定した本文が画面にありません");
  session.attach(text);
}

export async function finish() {
  session.detach();
  if (!sdk.renderSlide(editor.deck, "s").textContent?.includes("本文")) throw new Error("キーボード入力が文書に反映されていません");
  const result = editor.transact({ operations: editor.command("vegaLite.insert", { slideId: "s", id: "v", spec: sampleVegaLiteSpec }) });
  if (!result.ok) throw new Error(result.errors.map((d) => d.message).join(" / "));
  return Array.from((await sdk.exportPptx(editor.deck)).data);
}

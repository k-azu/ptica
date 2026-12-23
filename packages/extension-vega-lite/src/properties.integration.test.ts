// @vitest-environment happy-dom

import { SlideCanvas } from "@ptica/canvas";
import type { EditorUiContext } from "@ptica/editor-ui";
import { createDeck, createFrame, createSlide, Editor, type JsonValue, locateElement } from "@ptica/extension-office/app-api";
import { CustomRendererRegistry } from "@ptica/renderer/adapter";
import { afterEach, expect, it, vi } from "vitest";
import { createVegaLite, createVegaLiteExtensions, sampleVegaLiteSpec, VEGA_LITE_ID } from "./index.ts";
import { vegaLiteEditorExtension } from "./ui.ts";

let canvas: SlideCanvas;
/** The format panel of Vega-Lite charts, as StandardEditor calls it for any custom element of the extension. */
const panel = vegaLiteEditorExtension.ui[0]!.customElement!;
let dispose: (() => void) | undefined;
/** The editing context that StandardEditor gives the properties of a UI extension. */
const uiOf = (canvas: SlideCanvas): EditorUiContext => ({
  canvas,
  edit: (run, label) => canvas.editStructure(() => canvas.editor.storeDrawingOperations(run(canvas.editor.drawingDeck())), { label }),
  selectTab: () => {},
});
afterEach(() => {
  dispose?.();
  canvas?.dispose();
  document.body.replaceChildren();
});
function setup(captureData: () => Promise<JsonValue> = async () => ({ spec: sampleVegaLiteSpec })) {
  const element = createVegaLite("chart", createFrame(0, 0, 6000000, 4000000), structuredClone(sampleVegaLiteSpec));
  const deck = createDeck();
  deck.slides.push(createSlide("s", [element]));
  const root = document.createElement("div");
  const host = document.createElement("div");
  document.body.append(root, host);
  canvas = new SlideCanvas(root, {
    editor: new Editor(deck, { extensions: createVegaLiteExtensions() }),
    customRenderers: new CustomRendererRegistry([
      {
        id: VEGA_LITE_ID,
        version: 1,
        interactive: true,
        create(_element, context) {
          const node = context.document.createElement("div");
          return { element: node, update() {}, dispose() {}, captureData };
        },
      },
    ]),
  });
  canvas.select([element.id]);
  dispose = panel.properties(host, element, uiOf(canvas), { chart: host, data: host });
  const button = (name: string) => [...host.querySelectorAll("button")].find((node) => node.textContent === name)!;
  return {
    host,
    button,
    data: () => {
      const current = locateElement(canvas.editor.deck, element.id)!.element;
      if (current.type !== "custom") throw new Error("グラフがありません");
      return current.data;
    },
  };
}
it("配置中は保存・復元を無効にし、操作モードを一つのボタンで切り替える", () => {
  const { host, button } = setup();
  expect(button("現在の状態を保存").disabled).toBe(true);
  expect(button("保存した状態に戻す").disabled).toBe(true);
  expect([...host.querySelectorAll("details")].every((node) => !node.open)).toBe(true);
  button("グラフを操作").click();
  expect(canvas.state.mode).toEqual({ kind: "custom", elementId: "chart" });
  expect(button("グラフの操作を終了").getAttribute("aria-pressed")).toBe("true");
  expect(button("現在の状態を保存").disabled).toBe(false);
  // 説明は画面に置かず、ボタンのツールチップと読み上げに持たせる。
  expect(button("グラフの操作を終了").title).toBe("グラフ内を直接操作できます。終了すると未保存の変更は戻ります");
  expect(host.querySelector(".pg-field-help")).toBeNull();
  button("グラフの操作を終了").click();
  expect(canvas.state.mode).toEqual({ kind: "select" });
  expect(button("現在の状態を保存").disabled).toBe(true);
  canvas.startCustomInteraction("chart");
  expect(button("グラフの操作を終了")).toBeDefined();
  canvas.exitMode("custom");
  expect(button("グラフを操作")).toBeDefined();
});
it("取得中の重複保存を防ぎ、保存した状態はUndoで戻せる", async () => {
  let resolve!: (value: JsonValue) => void;
  const capture = vi.fn(
    () =>
      new Promise<JsonValue>((done) => {
        resolve = done;
      }),
  );
  const { button, data } = setup(capture);
  button("グラフを操作").click();
  const before = data();
  button("現在の状態を保存").click();
  button("状態を保存中…").click();
  expect(capture).toHaveBeenCalledTimes(1);
  expect(button("グラフの操作を終了").disabled).toBe(true);
  expect(button("保存した状態に戻す").disabled).toBe(true);
  const next = structuredClone(sampleVegaLiteSpec);
  next.params = [{ name: "minimum", value: 30 }];
  resolve({ spec: next });
  await vi.waitFor(() => expect(button("現在の状態を保存")?.disabled).toBe(false));
  expect(data()).toEqual({ spec: next });
  canvas.undo();
  expect(data()).toEqual(before);
});
it("取得失敗は操作欄に表示し、再試行を可能にする", async () => {
  const { host, button } = setup(async () => {
    throw new Error("複数ビューの選択は保存できません");
  });
  button("グラフを操作").click();
  button("現在の状態を保存").click();
  await vi.waitFor(() => expect(button("現在の状態を保存")?.disabled).toBe(false));
  expect(host.querySelector('[role="alert"]')!.textContent).toContain("保存できませんでした");
  expect(host.querySelector<HTMLElement>('[role="alert"]')!.hidden).toBe(false);
});
it("仕様の入力エラーは文書を変えず、修正したJSONを適用できる", () => {
  const { host, button, data } = setup();
  const before = data();
  const input = host.querySelector("textarea")!;
  input.value = "{";
  button("仕様を適用").click();
  expect(input.getAttribute("aria-invalid")).toBe("true");
  expect(host.querySelector('[role="alert"]:not([hidden])')!.textContent).toBe(
    "JSON形式を確認してください。文字列は二重引用符で囲み、括弧やカンマを確認してください。",
  );
  expect(input.value).toBe("{");
  expect(data()).toEqual(before);
  const next = { ...sampleVegaLiteSpec, title: "更新したグラフ" };
  input.value = JSON.stringify(next);
  input.dispatchEvent(new Event("input"));
  expect(input.hasAttribute("aria-invalid")).toBe(false);
  button("仕様を適用").click();
  expect(data()).toEqual({ spec: next });
});
it("初期値は名前を表示し、JSON値の直接編集を適用する", () => {
  const { host, button, data } = setup();
  const input = host.querySelector("input")!;
  expect(input.closest("label")!.textContent).toBe("minimum");
  input.value = "35";
  button("minimumの初期値を適用").click();
  expect(data()).toMatchObject({ spec: { params: [{ name: "minimum", value: 35 }] } });
  // A command the canvas refuses tells why on the status line, and the panel points there.
  vi.spyOn(canvas, "executeCommand").mockReturnValue(false);
  input.value = "40";
  button("minimumの初期値を適用").click();
  expect(host.querySelector('[role="alert"]:not([hidden])')!.textContent).toBe(
    "初期値を更新できませんでした。画面下のメッセージを確認してください。",
  );
});

it("shows why an initial value or a specification cannot be applied, and keeps the document", () => {
  const { host, button, data } = setup();
  const before = data();
  const shown = () => [...host.querySelectorAll<HTMLElement>('[role="alert"]:not([hidden])')].map((node) => node.textContent);
  const value = host.querySelector("input")!;
  value.value = "{";
  button("minimumの初期値を適用").click();
  expect(shown()).toEqual(["JSON形式を確認してください。文字列は二重引用符で囲み、括弧やカンマを確認してください。"]);
  value.value = "35";
  button("minimumの初期値を適用").click();
  expect(shown()).toEqual([]);
  canvas.undo();
  const spec = host.querySelector("textarea")!;
  spec.value = JSON.stringify({ ...sampleVegaLiteSpec, data: { url: "https://example.com/data.csv" } });
  button("仕様を適用").click();
  expect(shown()).toEqual(["Embed data in values or datasets. External URLs are unsupported."]);
  expect(spec.getAttribute("aria-invalid")).toBe("true");
  vi.spyOn(canvas, "executeCommand").mockReturnValue(false);
  spec.value = JSON.stringify({ ...sampleVegaLiteSpec, title: "更新したグラフ" });
  button("仕様を適用").click();
  expect(shown()).toEqual(["仕様を更新できませんでした。画面下のメッセージを確認してください。"]);
  expect(data()).toEqual(before);
});

it("builds the panel again without writing out an unchanged specification", () => {
  setup();
  const element = locateElement(canvas.editor.deck, "chart")!.element;
  if (element.type !== "custom") throw new Error("Expected a custom chart.");
  const build = () => {
    const host = document.createElement("div");
    document.body.append(host);
    const close = panel.properties(host, element, uiOf(canvas), { chart: host, data: host });
    close?.();
    return host.querySelector<HTMLTextAreaElement>("textarea.pg-chart-data")!.value;
  };
  const text = build();
  expect(JSON.parse(text)).toEqual(sampleVegaLiteSpec);
  // The panel is built again after each edit. The frozen specification of the Editor is written out once.
  const stringify = vi.spyOn(JSON, "stringify");
  expect(build()).toBe(text);
  const { data } = element;
  const spec = data && typeof data === "object" && !Array.isArray(data) ? data.spec : undefined;
  expect(spec).toBeDefined();
  expect(stringify.mock.calls.some(([value]) => value === spec)).toBe(false);
  stringify.mockRestore();
});

it("shows the current specification when it is not frozen all the way down or is not an object", () => {
  setup();
  const element = locateElement(canvas.editor.deck, "chart")!.element;
  if (element.type !== "custom") throw new Error("Expected a custom chart.");
  const build = (spec: unknown) => {
    const host = document.createElement("div");
    document.body.append(host);
    const close = panel.properties(host, { ...element, data: { spec } } as typeof element, uiOf(canvas), { chart: host, data: host });
    close?.();
    return host.querySelector<HTMLTextAreaElement>("textarea.pg-chart-data")!.value;
  };
  // A specification frozen only at the top can still change inside.
  const spec = Object.freeze(structuredClone(sampleVegaLiteSpec) as Record<string, unknown>);
  expect(JSON.parse(build(spec))).toEqual(sampleVegaLiteSpec);
  (spec.encoding as Record<string, unknown>).changed = true;
  expect(JSON.parse(build(spec))).toEqual(spec);
  // A document that the Vega-Lite extension does not check can hold any JSON value.
  expect(build("x")).toBe('"x"');
});

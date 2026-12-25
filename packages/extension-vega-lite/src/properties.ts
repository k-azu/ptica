import type { CustomElement, JsonValue, SlideElement } from "@ptica/core";
import { isSnapshot } from "@ptica/core/app-api";
import { type EditorUiContext, type PanelSection, PropertyFields, showFieldProblem } from "@ptica/editor-ui";
import { type VegaLiteData, validateVegaLite } from "./index.ts";

/**
 * The text of the last specification shown while frozen all the way down. The panel is built again after each edit, and
 * writing a specification with a large data set took tens of milliseconds. The panel shows one chart, so only the
 * last text is kept: the text is several times the size of the data, and the undo history keeps every version.
 */
let shownSpec: object | undefined,
  shownText = "";
function specText(spec: VegaLiteData["spec"]): string {
  if (spec !== shownSpec || shownSpec === undefined) {
    shownText = JSON.stringify(spec, null, 2);
    shownSpec = spec !== null && typeof spec === "object" && isSnapshot(spec) ? spec : undefined;
  }
  return shownText;
}

/** What validateVegaLite refuses. */
const INVALID_SPEC =
  "Vega-Lite 6 の仕様に合っていません。データは values か datasets に入れてください。外部の URL、画像のマーク、乱数、現在の時刻は使えません。";

/** The value of JSON text, or why it is not JSON, with the line that the browser names. */
function parseJson(text: string): { value: JsonValue } | { problem: string } {
  try {
    return { value: JSON.parse(text) };
  } catch (error) {
    const { message } = error as Error;
    const [, position] = /position (\d+)/u.exec(message) ?? [];
    const line = /line (\d+)/u.exec(message)?.[1] ?? (position && text.slice(0, Number(position)).split("\n").length);
    return {
      problem: `${line ? `${line}行目: ` : ""}JSON として読めません。文字列を二重引用符で囲み、括弧とカンマを確かめてください。`,
    };
  }
}

const describe = (node: HTMLElement, text: string) => {
  node.title = text;
  node.setAttribute("aria-description", text);
};

/** The parameters whose value a person can set, which are those without a selection or an expression. */
const editableParams = ({ params }: VegaLiteData["spec"]): Record<string, JsonValue>[] =>
  Array.isArray(params)
    ? params.filter(
        (param): param is Record<string, JsonValue> =>
          !!param && typeof param === "object" && !Array.isArray(param) && typeof param.name === "string" && !param.select && !param.expr,
      )
    : [];

/** Turns the interaction of the chart on and off, and keeps or gives up what it shows. */
function interactionFields(host: HTMLElement, id: string, canvas: EditorUiContext["canvas"]): () => void {
  const fields = new PropertyFields(host);
  const operating = () => {
    const { mode } = canvas.state;
    return mode.kind === "custom" && mode.elementId === id;
  };
  let saving = false;
  let disposed = false;
  const toggle = fields.button("グラフを操作", () => {
    if (operating()) canvas.exitMode("custom");
    else canvas.startCustomInteraction(id);
  });
  const save = fields.button("今の表示を保つ", () => {
    if (saving || !operating()) return;
    saving = true;
    sync();
    void canvas
      .saveCustomState(id)
      .catch((error: unknown) => canvas.showFailure("グラフの表示状態を保存できませんでした", error))
      .finally(() => {
        if (disposed) return;
        saving = false;
        sync();
      });
  });
  describe(save, "ズーム・選択・フィルターを保ち、スライドと書き出しに使います。ファイルの保存は別に行います");
  const reset = fields.button("保った表示に戻す", () => {
    canvas.exitMode("custom");
    canvas.startCustomInteraction(id);
  });
  describe(reset, "保っていない操作を捨て、最後に保った表示に戻します");
  const sync = () => {
    const active = operating();
    const editable = canvas.canExecute("edit");
    fields.parent.dataset.interacting = String(active);
    toggle.textContent = active ? "グラフの操作を終える" : "グラフを操作";
    describe(
      toggle,
      active
        ? "グラフの中を直接操作できます。終えると、保っていない操作は元に戻ります"
        : "グラフの中のズームや選択を操作します。ふだんは、移動と大きさの変更ができます",
    );
    toggle.setAttribute("aria-pressed", String(active));
    toggle.disabled = !editable || saving;
    save.textContent = saving ? "表示を保存中…" : "今の表示を保つ";
    save.disabled = reset.disabled = !active || !editable || saving;
    fields.parent.setAttribute("aria-busy", String(saving));
  };
  sync();
  const unsubscribe = canvas.subscribe(sync);
  return () => {
    disposed = true;
    unsubscribe();
  };
}

function parameterFields(
  host: HTMLElement,
  id: string,
  params: readonly Record<string, JsonValue>[],
  canvas: EditorUiContext["canvas"],
): void {
  const fields = new PropertyFields(host);
  for (const param of params) {
    const name = String(param.name);
    // The button applies the value, so a change keeps the panel and the typed value.
    const field = fields.input(`param:${name}`, `保存するパラメーター ${name}`, JSON.stringify(param.value ?? null), "text", {
      wide: true,
      rebuildOnChange: false,
      caption: name,
    });
    fields
      .button("適用", () => {
        const parsed = parseJson(field.value);
        showFieldProblem(field, "problem" in parsed ? parsed.problem : undefined);
        if ("value" in parsed)
          canvas.executeCommand("vegaLite.setParameter", { elementId: id, name, value: parsed.value }, "グラフの初期値の変更");
      })
      .setAttribute("aria-label", `${name}の初期値を適用`);
  }
}

function specFields(host: HTMLElement, id: string, spec: VegaLiteData["spec"], canvas: EditorUiContext["canvas"]): void {
  const fields = new PropertyFields(host);
  // The button applies the spec, so a change keeps the panel and the typed spec. The title of the section names the field.
  const input = fields.textarea("spec", "Vega-Lite仕様JSON", specText(spec), { rows: 14, caption: "", rebuildOnChange: false });
  input.className = "pg-chart-data";
  describe(input, "データ・見た目・操作の定義を編集します。「適用」でグラフ全体を更新します");
  input.spellcheck = false;
  fields
    .button("適用", () => {
      const parsed = parseJson(input.value);
      const problem = "problem" in parsed ? parsed.problem : validateVegaLite({ spec: parsed.value }).length ? INVALID_SPEC : undefined;
      showFieldProblem(input, problem);
      if ("value" in parsed && !problem)
        canvas.executeCommand("vegaLite.update", { elementId: id, spec: parsed.value }, "グラフの仕様の変更");
    })
    .setAttribute("aria-label", "仕様を適用");
}

/** The sections of a Vega-Lite chart in the format panel. */
export const vegaLiteSections = (element: SlideElement, { canvas }: EditorUiContext): PanelSection[] => {
  const { id, data } = element as CustomElement<VegaLiteData>;
  const params = editableParams(data.spec);
  return [
    { id: "vega-lite", title: "グラフ", open: true, render: (host) => interactionFields(host, id, canvas) },
    ...(params.length
      ? [
          {
            id: "vega-lite-params",
            title: "初めの値",
            open: true,
            render: (host: HTMLElement) => parameterFields(host, id, params, canvas),
          },
        ]
      : []),
    { id: "vega-lite-spec", title: "仕様（JSON）", render: (host) => specFields(host, id, data.spec, canvas) },
  ];
};

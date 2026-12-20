import type { CustomElement, JsonValue } from "@ptica/core";
import { isSnapshot } from "@ptica/core/app-api";
import { type EditorUiContext, PropertyFields } from "@ptica/editor-ui";
import { type VegaLiteData, validateVegaLite } from "./index.ts";

/** 書式パネルのタブ。操作と表示状態を「グラフ」、パラメーターと仕様を組み込みのグラフと同じ「データ」に置く。 */
export const vegaLitePropertyTabs = [
  { id: "chart", label: "グラフ" },
  { id: "data", label: "データ" },
] as const;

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

/**
 * 書式パネルの他の節と同じ部品（PropertyFields）で組み立てる。説明の文章は置かず、
 * 状態は見出しの短い表示（配置中・操作中）で、補足はツールチップと読み上げで示す。
 */
export const vegaLiteProperties = (
  host: HTMLElement,
  element: CustomElement<VegaLiteData>,
  { canvas }: EditorUiContext,
  tabs: Readonly<Record<string, HTMLElement>>,
) => {
  const doc = host.ownerDocument;
  const chartTab = tabs?.chart ?? host,
    dataTab = tabs?.data ?? host;
  const describe = (node: HTMLElement, text: string) => {
    node.title = text;
    node.setAttribute("aria-description", text);
  };
  const button = (parent: HTMLElement, label: string, run: () => void, className = "pg-apply") => {
    const control = doc.createElement("button");
    control.type = "button";
    control.textContent = label;
    control.className = className;
    control.onclick = run;
    parent.append(control);
    return control;
  };
  const alert = (parent: HTMLElement) => {
    const node = doc.createElement("p");
    node.className = "pg-extension-error";
    node.setAttribute("role", "alert");
    node.hidden = true;
    parent.append(node);
    return node;
  };
  /** The value of JSON text, or undefined for text that is not JSON. */
  const parse = (text: string): { value: JsonValue } | undefined => {
    try {
      return { value: JSON.parse(text) };
    } catch {
      return undefined;
    }
  };
  const invalidJson = "JSON形式を確認してください。文字列は二重引用符で囲み、括弧やカンマを確認してください。";
  const report = (status: HTMLElement, error?: unknown) => {
    status.textContent = error instanceof Error ? error.message : error === undefined ? "" : String(error);
    status.hidden = error === undefined;
  };

  // グラフ: 操作モードの切り替えと、表示状態の保存・復元。
  const operate = new PropertyFields(chartTab, "操作");
  operate.parent.setAttribute("aria-label", "Vega-Liteグラフの操作");
  const heading = operate.heading!;
  heading.classList.add("pg-section-head");
  const badge = doc.createElement("span");
  badge.className = "pg-extension-mode";
  heading.append(badge);
  const operating = () => {
    const { mode } = canvas.state;
    return mode.kind === "custom" && mode.elementId === element.id;
  };
  const toggle = button(operate.parent, "グラフを操作", () => {
    if (operating()) canvas.exitMode("custom");
    else canvas.startCustomInteraction(element.id);
  });
  const state = new PropertyFields(chartTab, "表示状態");
  const row = state.parent;
  let saving = false;
  let disposed = false;
  const save = button(row, "現在の状態を保存", () => {
    if (saving || !operating()) return;
    saving = true;
    report(status);
    sync();
    void canvas
      .saveCustomState(element.id)
      .then(
        (ok) => {
          if (!disposed && !ok) report(status, "保存できませんでした。画面下のメッセージを確認してください。");
        },
        (error: unknown) => {
          if (!disposed) report(status, error);
        },
      )
      .finally(() => {
        if (disposed) return;
        saving = false;
        sync();
      });
  });
  describe(save, "ズーム・選択・フィルターを保存し、スライドと出力に反映します。ホバー表示は保存されません。ファイルの保存は別途行います");
  const reset = button(row, "保存した状態に戻す", () => {
    canvas.exitMode("custom");
    canvas.startCustomInteraction(element.id);
  });
  describe(reset, "未保存の操作を破棄し、最後に保存した表示に戻します");
  const status = alert(state.parent);
  const sync = () => {
    const active = operating();
    const editable = canvas.canExecute("edit");
    badge.textContent = active ? "操作中" : "配置中";
    operate.parent.dataset.interacting = String(active);
    toggle.textContent = active ? "グラフの操作を終了" : "グラフを操作";
    describe(
      toggle,
      active
        ? "グラフ内を直接操作できます。終了すると未保存の変更は戻ります"
        : "グラフ内のズームや選択を操作します。配置中は移動・サイズ変更ができます",
    );
    toggle.setAttribute("aria-pressed", String(active));
    toggle.className = active ? "pg-apply" : "pg-apply pg-extension-primary";
    toggle.disabled = !editable || saving;
    save.textContent = saving ? "状態を保存中…" : "現在の状態を保存";
    save.className = active ? "pg-apply pg-extension-primary" : "pg-apply";
    save.disabled = !active || !editable || saving;
    reset.disabled = save.disabled;
    state.parent.setAttribute("aria-busy", String(saving));
  };

  // データ: 再表示したときのパラメーターの値と、グラフ全体の仕様。
  const spec = element.data.spec;
  const params = Array.isArray(spec.params)
    ? spec.params.filter(
        (param): param is Record<string, JsonValue> =>
          !!param && typeof param === "object" && !Array.isArray(param) && typeof param.name === "string" && !param.select && !param.expr,
      )
    : [];
  if (params.length) {
    const initial = new PropertyFields(dataTab, "パラメーターの初期値");
    describe(initial.heading!, "再表示したときの値を直接編集します。値はJSON形式です");
    for (const param of params) {
      // The button applies the value, so a change keeps the panel and the typed value.
      const field = initial.input(`param:${String(param.name)}`, String(param.name), JSON.stringify(param.value ?? null), "text", {
        wide: true,
        rebuildOnChange: false,
      });
      field.setAttribute("aria-label", `保存するパラメーター ${param.name}`);
      const error = alert(initial.parent);
      /** Apply the typed value, and return the message to show when it cannot be applied. */
      const apply = (): string | undefined => {
        const parsed = parse(field.value);
        if (!parsed) return invalidJson;
        if (!canvas.executeCommand("vegaLite.setParameter", { elementId: element.id, name: param.name, value: parsed.value }))
          return "初期値を更新できませんでした。画面下のメッセージを確認してください。";
        return undefined;
      };
      button(initial.parent, `${param.name}の初期値を適用`, () => report(error, apply()));
    }
  }
  const advanced = new PropertyFields(dataTab, "仕様（JSON）");
  // The button applies the spec, so a change keeps the panel and the typed spec. The section heading names the field.
  const input = advanced.textarea("spec", "Vega-Lite仕様JSON", specText(spec), {
    rows: 14,
    wide: true,
    caption: "",
    rebuildOnChange: false,
  });
  input.className = "pg-chart-data";
  describe(input, "データ・見た目・操作の定義を編集します。「仕様を適用」でグラフ全体を更新します");
  input.spellcheck = false;
  const error = alert(advanced.parent);
  /** Apply the typed specification, and return the message to show when it cannot be applied. */
  const apply = (): string | undefined => {
    const parsed = parse(input.value);
    if (!parsed) return invalidJson;
    const errors = validateVegaLite({ spec: parsed.value });
    if (errors.length) return errors.join(" / ");
    if (!canvas.executeCommand("vegaLite.update", { elementId: element.id, spec: parsed.value }))
      return "仕様を更新できませんでした。画面下のメッセージを確認してください。";
    return undefined;
  };
  button(
    advanced.parent,
    "仕様を適用",
    () => {
      const message = apply();
      if (message !== undefined) input.setAttribute("aria-invalid", "true");
      report(error, message);
    },
    "pg-apply pg-extension-primary",
  );
  input.oninput = () => {
    input.removeAttribute("aria-invalid");
    report(error);
  };
  sync();
  const unsubscribe = canvas.subscribe(sync);
  return () => {
    disposed = true;
    unsubscribe();
  };
};

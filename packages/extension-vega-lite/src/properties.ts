import type { JsonValue } from "@ptica/core";
import { type EditorUiExtension, PropertyFields } from "@ptica/editor-ui";
import { isDeeplyFrozen } from "./frozen.ts";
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
    shownSpec = spec !== null && typeof spec === "object" && isDeeplyFrozen(spec) ? spec : undefined;
  }
  return shownText;
}

/**
 * 書式パネルの他の節と同じ部品（PropertyFields）で組み立てる。説明の文章は置かず、
 * 状態は見出しの短い表示（配置中・操作中）で、補足はツールチップと読み上げで示す。
 */
export const vegaLiteProperties: NonNullable<EditorUiExtension["properties"]> = (host, element, canvas, tabs) => {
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
  const parse = (value: string): JsonValue => {
    try {
      return JSON.parse(value);
    } catch {
      throw new Error("Check the JSON syntax, including double-quoted strings, brackets, and commas.");
    }
  };
  const report = (status: HTMLElement, error?: unknown) => {
    status.textContent = error instanceof Error ? error.message : error === undefined ? "" : String(error);
    status.hidden = error === undefined;
  };

  // グラフ: 操作モードの切り替えと、表示状態の保存・復元。
  const operate = new PropertyFields(chartTab, "操作");
  operate.parent.setAttribute("aria-label", "Vega-Liteグラフの操作");
  const heading = operate.parent.querySelector("h3")!;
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
        ? "Interact with the chart directly. Leaving this view discards unsaved changes."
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
  const spec = (element.data as unknown as VegaLiteData).spec;
  const params = Array.isArray(spec.params)
    ? spec.params.filter(
        (param): param is Record<string, JsonValue> =>
          !!param && typeof param === "object" && !Array.isArray(param) && typeof param.name === "string" && !param.select && !param.expr,
      )
    : [];
  if (params.length) {
    const initial = new PropertyFields(dataTab, "パラメーターの初期値");
    describe(initial.parent.querySelector("h3")!, "再表示したときの値を直接編集します。値はJSON形式です");
    for (const param of params) {
      const field = initial.input(`param:${String(param.name)}`, String(param.name), JSON.stringify(param.value ?? null));
      // 適用前の入力を、共通プロパティのchange再描画で失わないようにする。
      field.dataset.pendingApply = "true";
      field.setAttribute("aria-label", `保存するパラメーター ${param.name}`);
      field.closest("label")!.classList.add("pg-field-wide");
      const error = alert(initial.parent);
      button(initial.parent, `${param.name}の初期値を適用`, () => {
        try {
          const value: JsonValue = parse(field.value);
          if (!canvas.executeCommand("vegaLite.setParameter", { elementId: element.id, name: param.name, value }))
            throw new Error("Could not update the initial value. Check the message below.");
          report(error);
        } catch (reason) {
          report(error, reason);
        }
      });
    }
  }
  const advanced = new PropertyFields(dataTab, "仕様（JSON）");
  const input = doc.createElement("textarea");
  input.className = "pg-chart-data";
  input.setAttribute("aria-label", "Vega-Lite仕様JSON");
  describe(input, "データ・見た目・操作の定義を編集します。「仕様を適用」でグラフ全体を更新します");
  input.dataset.pendingApply = "true";
  input.rows = 14;
  input.spellcheck = false;
  input.value = specText(spec);
  advanced.parent.append(input);
  const error = alert(advanced.parent);
  button(
    advanced.parent,
    "仕様を適用",
    () => {
      try {
        const next = parse(input.value);
        const errors = validateVegaLite({ spec: next });
        if (errors.length) throw new Error(errors.join(" / "));
        if (!canvas.executeCommand("vegaLite.update", { elementId: element.id, spec: next }))
          throw new Error("Could not update the specification. Check the message below.");
        report(error);
      } catch (reason) {
        input.setAttribute("aria-invalid", "true");
        report(error, reason);
      }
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

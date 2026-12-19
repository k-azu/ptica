import type { Deck, Fill } from "@ptica/core/app-api";
import { applyColorEdit, type ColorEdit, resolveColor } from "@ptica/core/engine";
import { colorEdit, enableColorAlpha } from "./color-picker.ts";
import { CENTER_FOCUS, convertFill, type FillKindChoice } from "./fill-kinds.ts";
import { insertStop, moveStop, reverseStops, type StopEdit, stopCss, stopsCss, widestGapCenter } from "./gradient-stops.ts";
import { type PropertyIconName, propertyIcon, shortLabel } from "./icon-controls.ts";
import { PropertyEditSession } from "./property-edit.ts";
import { detailsBlock, type PropertyFields } from "./property-fields.ts";

export type Gradient = Extract<Fill, { kind: "gradient" }>;
type GradientPath = NonNullable<Gradient["path"]>;
/** 適用の関数。mergeKey が同じ連続した変更は、1回のUndoにまとまる。 */
export type ApplyFill = (fill: Fill, mergeKey?: string) => void;
/** グラデーションへの変更。複数選択では要素ごとのグラデーションへ同じ変更を適用する。 */
export type GradientEdit = (gradient: Gradient) => Gradient;
export type ApplyGradient = (edit: GradientEdit, mergeKey?: string) => void;
/** 描き直しをまたいで覚える、選択中の分岐点。編集画面が持ち、対象が変わると0に戻す。 */
export interface GradientStopState {
  index: number;
  /** 描き直した後に選択中の分岐点へフォーカスを戻す。 */
  refocus?: boolean;
  /** 変更された欄を読む変更。複数選択のときに要素ごとへ適用する。 */
  edit?: GradientEdit;
}

const MAX_STOPS = 256;
const SHAPES = [
  ["linear", "線形"],
  ["circle", "円形"],
  ["rect", "四角形"],
  ["shape", "図形に沿う"],
] as const;
const FOCUS_POINTS = [
  ["左上", 0, 0],
  ["上", 50000, 0],
  ["右上", 100000, 0],
  ["左", 0, 50000],
  ["中央", 50000, 50000],
  ["右", 100000, 50000],
  ["左下", 0, 100000],
  ["下", 50000, 100000],
  ["右下", 100000, 100000],
] as const;
const SELECTED_LABEL = "選択中の分岐点";
const STOP_FIELDS = ["stopColor", "stopPosition"];

const percent = (position: number) => `${position / 1000}%`;
const clamp = (value: number, min: number, max: number) => Math.max(min, Math.min(max, value));
const normalAngle = (angle: number) => ((angle % 21600000) + 21600000) % 21600000;

function iconButton(doc: Document, label: string, icon: PropertyIconName, run: () => void): HTMLButtonElement {
  const button = doc.createElement("button");
  button.type = "button";
  button.className = "pg-gradient-action";
  button.title = label;
  button.setAttribute("aria-label", label);
  button.append(propertyIcon(doc, icon));
  button.onclick = run;
  return button;
}

/**
 * ポインターの移動を文書へ流す。移動中はキャンバスに反映し、書式パネルは作り直さない（作り直すと操作中の要素が消える）。
 * 更新は1フレームに1回へまとめ、離したときに同じ mergeKey で確定して1回のUndoにする。
 */
function dragFill(
  node: HTMLElement,
  event: PointerEvent,
  apply: ApplyGradient,
  update: (event: PointerEvent) => GradientEdit | undefined,
): void {
  const view = node.ownerDocument.defaultView!;
  const session = new PropertyEditSession(node);
  let latest: GradientEdit | undefined;
  let frame: number | undefined;
  node.setPointerCapture(event.pointerId);
  const move = (next: PointerEvent) => {
    const edit = update(next);
    if (!edit) return;
    latest = edit;
    frame ??= view.requestAnimationFrame(() => {
      frame = undefined;
      session.update((key) => apply(latest!, key));
    });
  };
  const end = () => {
    node.removeEventListener("pointermove", move);
    node.removeEventListener("pointerup", end);
    node.removeEventListener("pointercancel", end);
    node.removeEventListener("lostpointercapture", end);
    if (frame !== undefined) view.cancelAnimationFrame(frame);
    if (latest) session.update((key) => apply(latest!, key));
    session.end();
  };
  node.addEventListener("pointermove", move);
  node.addEventListener("pointerup", end);
  node.addEventListener("pointercancel", end);
  node.addEventListener("lostpointercapture", end);
  move(event);
}

function angleDial(fields: PropertyFields, fill: Gradient, apply: ApplyGradient): HTMLElement {
  const doc = fields.parent.ownerDocument;
  const dial = doc.createElement("div");
  dial.className = "pg-gradient-dial";
  dial.title = "ドラッグで角度を変更（Shiftで45度刻み）";
  // キーボードでは隣の数値欄で同じ操作ができるので、読み上げの対象から外す。
  dial.setAttribute("aria-hidden", "true");
  const needle = doc.createElement("span");
  const show = (angle: number) => needle.style.setProperty("--pg-gradient-angle", `${angle / 60000}deg`);
  show(fill.angle);
  dial.append(needle);
  dial.addEventListener("pointerdown", (start) => {
    if (start.button !== 0) return;
    start.preventDefault();
    let current = fill.angle;
    dragFill(dial, start, apply, (event) => {
      const box = dial.getBoundingClientRect();
      const degrees = (Math.atan2(event.clientY - box.top - box.height / 2, event.clientX - box.left - box.width / 2) * 180) / Math.PI;
      const step = event.shiftKey ? 45 : 1;
      const angle = normalAngle(Math.round(degrees / step) * step * 60000);
      if (angle === current) return undefined;
      current = angle;
      show(angle);
      (fields.fields.get("gradientAngle") as HTMLInputElement).value = String(angle / 60000);
      return (gradient) => ({ ...gradient, angle });
    });
  });
  return dial;
}

function focusPicker(fields: PropertyFields, path: GradientPath, apply: ApplyGradient): void {
  const doc = fields.parent.ownerDocument;
  const wrap = doc.createElement("div");
  wrap.className = "pg-field pg-gradient-focus-field";
  wrap.textContent = "焦点の位置";
  const grid = doc.createElement("div");
  grid.className = "pg-gradient-focus";
  grid.setAttribute("role", "group");
  grid.setAttribute("aria-label", "焦点の位置");
  for (const [name, x, y] of FOCUS_POINTS) {
    const button = doc.createElement("button");
    button.type = "button";
    button.title = name;
    button.setAttribute("aria-label", `焦点: ${name}`);
    // 取り込んだ資料の任意の焦点は、9点のどれにも当たらなければ何も選ばずそのまま保つ。
    const { left, top, right, bottom } = path.focus;
    button.setAttribute("aria-pressed", String(left === x && top === y && right === 100000 - x && bottom === 100000 - y));
    const focus = { left: x, top: y, right: 100000 - x, bottom: 100000 - y };
    button.onclick = () => apply((gradient) => (gradient.path ? { ...gradient, path: { ...gradient.path, focus } } : gradient));
    grid.append(button);
  }
  wrap.append(grid);
  fields.parent.append(wrap);
}

export function gradientFields(
  fields: PropertyFields,
  fill: Gradient,
  deck: Deck,
  profile: "basic" | "office",
  apply?: ApplyFill,
  state: GradientStopState = { index: 0 },
  /** 指定すると、帯やボタンの変更を要素ごとに適用する。 */
  applyEdit?: ApplyGradient,
): (event?: Event) => Fill {
  const doc = fields.parent.ownerDocument;
  const theme = deck.theme;
  let current = fill;
  let stopEdit: ColorEdit | undefined;
  const stops = fill.stops.toSorted((a, b) => a.position - b.position);
  let selected = Math.min(state.index, stops.length - 1);
  state.index = selected;
  const sorted = (gradient: Gradient) => gradient.stops.toSorted((a, b) => a.position - b.position);
  const run: ApplyGradient | undefined = apply && (applyEdit ?? ((edit, mergeKey) => apply(edit(fill), mergeKey)));

  fields
    .select(
      "gradientPath",
      "グラデーションの形",
      profile === "basic" ? SHAPES.filter(([kind]) => kind === "linear" || kind === "circle") : SHAPES,
      fill.path?.kind ?? "linear",
    )
    .closest("label")!
    .classList.add("pg-field-wide");
  if (!fill.path) {
    const angle = fields.input("gradientAngle", "グラデーションの角度(度)", fill.angle / 60000, "number");
    const row = doc.createElement("div");
    row.className = "pg-icon-row";
    const label = angle.closest("label")!;
    label.style.flex = "1";
    row.append(label);
    if (run) row.append(angleDial(fields, fill, run));
    fields.parent.append(row);
  } else if (run) focusPicker(fields, fill.path, run);

  const editor = doc.createElement("div");
  editor.className = "pg-gradient-editor";
  const track = doc.createElement("div");
  track.className = "pg-gradient-track";
  track.title = "クリックで分岐点を追加";
  track.style.setProperty("--pg-gradient", stopsCss(stops, theme));
  const rail = doc.createElement("div");
  rail.className = "pg-gradient-rail";
  editor.append(track, rail);
  fields.parent.append(editor);
  const positionAt = (x: number) => {
    const box = track.getBoundingClientRect();
    return box.width ? clamp(Math.round(((x - box.left) / box.width) * 100), 0, 100) * 1000 : undefined;
  };

  const add = (position: number) => {
    state.index = insertStop(stops, position, theme).index;
    run?.((gradient) => ({ ...gradient, stops: insertStop(sorted(gradient), position, theme).stops }));
  };
  const remove = () => {
    const index = selected;
    state.index = Math.min(selected, stops.length - 2);
    run?.((gradient) => {
      const own = sorted(gradient);
      return own.length > 2 && index < own.length ? { ...gradient, stops: own.toSpliced(index, 1) } : gradient;
    });
  };

  const handles: HTMLElement[] = [];
  const box = doc.createElement("div");
  box.className = "pg-gradient-stop-fields";
  const positionInput = () => fields.fields.get("stopPosition") as HTMLInputElement;

  const renderStop = () => {
    box.replaceChildren();
    for (const key of STOP_FIELDS) fields.dirty.delete(key);
    const stop = stops[selected]!;
    fields.within(box, () => {
      const color = fields.input("stopColor", "分岐点の色", `#${resolveColor(stop.color, theme)}`, "color");
      color.closest("label")!.classList.add("pg-field-wide");
      enableColorAlpha(color, stop.color);
      const position = fields.input("stopPosition", "分岐点の位置(%)", stop.position / 1000, "number");
      position.min = "0";
      position.max = "100";
    });
  };
  const select = (index: number) => {
    if (index === selected) return;
    selected = state.index = index;
    for (const [i, handle] of handles.entries()) mark(handle, i);
    renderStop();
  };
  const mark = (handle: HTMLElement, index: number) => {
    const active = index === selected;
    handle.toggleAttribute("data-selected", active);
    handle.setAttribute("aria-label", active ? SELECTED_LABEL : `分岐点${index + 1}`);
    // The selected handle is a field of its own, so that the focus follows the selected stop when a change reorders stops.
    if (active) handle.dataset.fieldKey = "selectedStop";
    else delete handle.dataset.fieldKey;
  };

  /** 数値欄と同じ経路で確定する。変更のイベントが、描き直しとフォーカスの復元を受け持つ。 */
  const nudge = (position: number) => {
    const input = positionInput();
    input.value = String(position / 1000);
    input.dispatchEvent(new doc.defaultView!.Event("input", { bubbles: true }));
    input.dispatchEvent(new doc.defaultView!.Event("change", { bubbles: true }));
  };
  const keys = (event: KeyboardEvent) => {
    const current = Math.round(Number(positionInput().value) * 1000);
    const step = event.shiftKey ? 10000 : 1000;
    const next: Record<string, number> = {
      ArrowLeft: current - step,
      ArrowDown: current - step,
      ArrowRight: current + step,
      ArrowUp: current + step,
      Home: 0,
      End: 100000,
    };
    if (event.key in next) nudge(clamp(next[event.key]!, 0, 100000));
    else if (["Delete", "Backspace"].includes(event.key) && stops.length > 2) {
      state.refocus = true;
      remove();
    } else return;
    // 図形の移動・削除のショートカットへ渡さない。
    event.preventDefault();
    event.stopPropagation();
  };

  for (const [index, stop] of stops.entries()) {
    const handle = doc.createElement("div");
    handle.className = "pg-gradient-stop";
    handle.tabIndex = 0;
    handle.setAttribute("role", "slider");
    handle.setAttribute("aria-orientation", "horizontal");
    handle.setAttribute("aria-valuemin", "0");
    handle.setAttribute("aria-valuemax", "100");
    handle.setAttribute("aria-valuenow", String(stop.position / 1000));
    handle.style.left = percent(stop.position);
    handle.style.setProperty("--pg-stop-color", `#${resolveColor(stop.color, theme)}`);
    handle.addEventListener("focus", () => select(handles.indexOf(handle)));
    if (run) handle.addEventListener("keydown", keys);
    handle.addEventListener("pointerdown", (start) => {
      if (!run || start.button !== 0) return;
      select(handles.indexOf(handle));
      const from = selected;
      let current: StopEdit = { stops, index: selected };
      dragFill(handle, start, run, (event) => {
        const position = positionAt(event.clientX);
        if (position === undefined || position === current.stops[current.index]!.position) return undefined;
        current = moveStop(current.stops, current.index, position);
        state.index = current.index;
        state.refocus = true;
        handle.style.left = percent(position);
        handle.setAttribute("aria-valuenow", String(position / 1000));
        track.style.setProperty("--pg-gradient", stopsCss(current.stops, theme));
        positionInput().value = String(position / 1000);
        const moved = current.stops;
        // 他の要素は、描いた時点の分岐点から同じ順番の分岐点を動かす。
        return (gradient) => {
          if (gradient === fill) return { ...gradient, stops: moved };
          const own = sorted(gradient);
          return from < own.length ? { ...gradient, stops: moveStop(own, from, position).stops } : gradient;
        };
      });
    });
    handles.push(handle);
    rail.append(handle);
    mark(handle, index);
    handle.title = `${stop.position / 1000}%・${stopCss(stop.color, theme).toUpperCase()}`;
  }
  if (run && stops.length < MAX_STOPS)
    track.addEventListener("click", (event) => {
      const position = positionAt(event.clientX);
      if (position !== undefined) add(position);
    });

  if (run) {
    const actions = doc.createElement("div");
    actions.className = "pg-gradient-actions";
    if (stops.length < MAX_STOPS) actions.append(iconButton(doc, "分岐点を追加", "plus", () => add(widestGapCenter(stops))));
    actions.append(
      iconButton(doc, "色の順序を反転", "reverse", () => {
        state.index = stops.length - 1 - selected;
        run((gradient) => ({ ...gradient, stops: reverseStops(sorted(gradient)) }));
      }),
    );
    if (stops.length > 2) actions.append(iconButton(doc, "分岐点を削除", "trash", remove));
    fields.parent.append(actions);
  }
  fields.parent.append(box);
  renderStop();
  if (!fill.path)
    fields.within(detailsBlock(fields.parent, "グラデーションの詳細", "gradientDetails"), () =>
      fields.input("gradientScaled", "図形の縦横比に合わせる", fill.scaled, "checkbox").closest("label")!.classList.add("pg-field-wide"),
    );
  if (profile === "office") {
    const range = detailsBlock(fields.parent, "グラデーションの範囲", "gradientRange");
    fields.within(range, () => {
      for (const [side, label] of [
        ["left", "左"],
        ["top", "上"],
        ["right", "右"],
        ["bottom", "下"],
      ] as const) {
        const input = fields.input(`gradientTile-${side}`, `塗りの${label}からの距離(%)`, (fill.tileRect?.[side] ?? 0) / 1000, "number");
        input.min = String(-2147483648 / 1000);
        input.max = String(2147483647 / 1000);
        shortLabel(input, label);
      }
      const help = doc.createElement("p");
      help.className = "pg-field-help";
      help.textContent = "端からの距離（%）。負の値は塗りの範囲を外側へ広げます。";
      range.append(help);
      fields.select(
        "gradientFlip",
        "塗りの反転",
        [
          ["none", "なし"],
          ["x", "左右"],
          ["y", "上下"],
          ["xy", "上下左右"],
        ],
        fill.flip ?? "none",
      );
    });
  }
  if (state.refocus) {
    state.refocus = false;
    // 編集画面が節をタブへ移した後でないと、フォーカスが外れる。
    doc.defaultView!.requestAnimationFrame(() => handles[selected]?.focus({ preventScroll: true }));
  }

  /** 変更された欄だけを重ねる。選択中の分岐点は同じ順番の分岐点として扱い、ない要素では分岐点を変えない。 */
  const edit: GradientEdit = (gradient) => {
    const own = sorted(gradient);
    const stop = own[selected];
    let moved: StopEdit = { stops: own, index: selected };
    if (stop) {
      const color = stopEdit ? applyColorEdit(stop.color, stopEdit) : stop.color;
      const edited = own.with(selected, { position: stop.position, color });
      moved = fields.dirty.has("stopPosition")
        ? moveStop(edited, selected, Math.round(fields.number("stopPosition") * 1000))
        : { stops: edited, index: selected };
    }
    if (gradient === fill || gradient === current) state.index = moved.index;
    const { path, ...linear } = gradient;
    const shape = fields.value("gradientPath") as "linear" | GradientPath["kind"];
    const nextPath = !fields.dirty.has("gradientPath")
      ? path
      : shape === "linear"
        ? undefined
        : { focus: path?.focus ?? { ...CENTER_FOCUS }, kind: shape };
    const tileRect = { left: 0, top: 0, right: 0, bottom: 0, ...gradient.tileRect };
    const changedRect = ["left", "top", "right", "bottom"].some((side) => fields.dirty.has(`gradientTile-${side}`));
    if (changedRect)
      for (const side of ["left", "top", "right", "bottom"] as const) {
        if (fields.dirty.has(`gradientTile-${side}`)) tileRect[side] = Math.round(fields.number(`gradientTile-${side}`) * 1000);
      }
    return {
      ...linear,
      ...(nextPath ? { path: nextPath } : {}),
      ...(changedRect ? { tileRect } : {}),
      ...(fields.dirty.has("gradientFlip") ? { flip: fields.value("gradientFlip") as NonNullable<Gradient["flip"]> } : {}),
      angle: fields.dirty.has("gradientAngle") ? normalAngle(Math.round(fields.number("gradientAngle") * 60000)) : gradient.angle,
      scaled: fields.dirty.has("gradientScaled") ? fields.checked("gradientScaled") : gradient.scaled,
      stops: moved.stops,
    };
  };
  state.edit = edit;
  return (event) => {
    const paint = colorEdit(event, fields.fields.get("stopColor") as HTMLInputElement);
    stopEdit = paint?.kind === "none" ? undefined : paint;
    const kind = fields.value("fillKind") as FillKindChoice;
    if (kind !== "gradient") return convertFill(current, kind);
    current = edit(current);
    return current;
  };
}

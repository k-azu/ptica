import type { Deck, DrawingCapabilities, Fill } from "@ptica/core/app-api";
import { applyColorEdit, type ColorEdit, normalizeAngle } from "@ptica/core/engine";
import { choiceGrid } from "./choice-grid.ts";
import { colorEdit } from "./color-field.ts";
import { CENTER_FOCUS } from "./fill-kinds.ts";
import { insertStop, moveStop, reverseStops, type StopEdit, stopCss, stopsCss, widestGapCenter } from "./gradient-stops.ts";
import { iconButton } from "./icon-controls.ts";
import { followDrag } from "./property-edit.ts";
import type { PropertyFields } from "./property-fields.ts";
import { OPAQUE } from "./units.ts";

type Gradient = Extract<Fill, { kind: "gradient" }>;
type GradientPath = NonNullable<Gradient["path"]>;
/**
 * A change of a gradient, made from the gradient as it is when the change applies. id names the element or the slide that
 * has it, since one change can apply to each of several elements.
 */
type GradientEdit = (gradient: Gradient, id: string) => Gradient;
type ApplyGradient = (edit: GradientEdit) => void;
/** The stop that is selected, which stays so when the fields are drawn again. Another selection starts at the first. */
export interface GradientStopState {
  index: number;
  /** Gives the focus to the selected stop once the fields are drawn again. */
  refocus?: boolean;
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
const STOP_FIELDS = ["stopColor", "stopPosition", "stopAlpha"];

const percent = (position: number) => `${position / 1000}%`;
const clamp = (value: number, min: number, max: number) => Math.max(min, Math.min(max, value));

/** The point that the colors of a gradient start from. An imported one that is none of the nine stays until one is chosen. */
function centerPicker(fields: PropertyFields, path: GradientPath, apply: ApplyGradient): void {
  const { left, top, right, bottom } = path.focus;
  const doc = fields.parent.ownerDocument;
  fields.row("中心", () =>
    fields.append(
      choiceGrid(
        doc,
        "中心の位置",
        3,
        FOCUS_POINTS.map(([name, x, y]) => ({
          label: `中心: ${name}`,
          checked: left === x && top === y && right === 100000 - x && bottom === 100000 - y,
          dress: (cell) => cell.classList.add("pg-point"),
          choose: () => {
            const focus = { left: x, top: y, right: 100000 - x, bottom: 100000 - y };
            apply((gradient) => (gradient.path ? { ...gradient, path: { ...gradient.path, focus } } : gradient));
          },
        })),
      ),
    ),
  );
}

/** The fields of a gradient. The bar and the buttons apply their edits themselves. Returns the edit that a change of a field makes. */
export function gradientFields(
  fields: PropertyFields,
  fill: Gradient,
  deck: Deck,
  gradients: DrawingCapabilities["gradients"],
  run: ApplyGradient,
  state: GradientStopState = { index: 0 },
): (event?: Event) => GradientEdit {
  const doc = fields.parent.ownerDocument;
  const theme = deck.theme;
  const stops = fill.stops.toSorted((a, b) => a.position - b.position);
  let selected = Math.min(state.index, stops.length - 1);
  state.index = selected;
  const sorted = (gradient: Gradient) => gradient.stops.toSorted((a, b) => a.position - b.position);

  const shape = fill.path?.kind ?? "linear";
  const shapes = gradients === "basic" ? SHAPES.filter(([kind]) => kind === "linear" || kind === "circle") : SHAPES;
  fields.select("gradientPath", "グラデーションの形", shapes, shape, {
    caption: "形",
    unlisted: SHAPES.find(([kind]) => kind === shape)![1],
  });
  if (!fill.path) fields.number("gradientAngle", "グラデーションの角度(度)", fill.angle, { unit: "degree", caption: "角度" });
  else centerPicker(fields, fill.path, run);

  const track = doc.createElement("div");
  track.className = "pg-gradient-track";
  track.title = "クリックで色を追加";
  track.style.setProperty("--pg-gradient", stopsCss(stops, theme));
  const rail = doc.createElement("div");
  rail.className = "pg-gradient-rail";
  const editor = doc.createElement("div");
  editor.className = "pg-gradient-editor";
  editor.append(track, rail);
  const positionAt = (x: number) => {
    const box = track.getBoundingClientRect();
    return box.width ? clamp(Math.round(((x - box.left) / box.width) * 100), 0, 100) * 1000 : undefined;
  };

  const add = (position: number) => {
    state.index = insertStop(stops, position, theme).index;
    run((gradient) => ({ ...gradient, stops: insertStop(sorted(gradient), position, theme).stops }));
  };
  const remove = () => {
    const index = selected;
    state.index = Math.min(selected, stops.length - 2);
    run((gradient) => {
      const own = sorted(gradient);
      return own.length > 2 && index < own.length ? { ...gradient, stops: own.toSpliced(index, 1) } : gradient;
    });
  };
  fields.row("色の帯", () => {
    if (stops.length < MAX_STOPS) fields.append(iconButton(doc, "色を追加", "plus", () => add(widestGapCenter(stops))));
    if (stops.length > 2) fields.append(iconButton(doc, "色を削除", "trash", remove));
    fields.append(
      iconButton(doc, "色を逆に", "reverse", () => {
        state.index = stops.length - 1 - selected;
        run((gradient) => ({ ...gradient, stops: reverseStops(sorted(gradient)) }));
      }),
    );
  });
  fields.append(editor);

  const handles: HTMLElement[] = [];
  const box = doc.createElement("div");
  box.className = "pg-gradient-stop-fields";
  const positionInput = () => fields.fields.get("stopPosition") as HTMLInputElement;

  const renderStop = () => {
    box.replaceChildren();
    for (const key of STOP_FIELDS) fields.dirty.delete(key);
    const stop = stops[selected]!;
    fields.within(box, () => {
      fields.color("stopColor", "分岐点の色", stop.color, theme, { caption: "色" });
      fields.number("stopPosition", "分岐点の位置(%)", stop.position, { unit: "percent", min: 0, max: 100, caption: "位置" });
      fields.bar("stopAlpha", "分岐点の不透明度(%)", stop.color.alpha ?? OPAQUE, {
        unit: "percent",
        min: 0,
        max: 100,
        caption: "不透明度",
      });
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

  /** Applies as a number typed into the field does, whose change event also draws the fields again and keeps the focus. */
  const nudge = (position: number) => {
    const input = positionInput();
    input.value = String(position / 1000);
    input.dispatchEvent(new doc.defaultView!.Event("input", { bubbles: true }));
    input.dispatchEvent(new doc.defaultView!.Event("change", { bubbles: true }));
  };
  const keys = (event: KeyboardEvent) => {
    const current = fields.stored("stopPosition");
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
    // The slide would take these keys for the selection.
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
    handle.style.setProperty("--pg-stop-color", stopCss(stop.color, theme));
    handle.addEventListener("focus", () => select(handles.indexOf(handle)));
    handle.addEventListener("keydown", keys);
    handle.addEventListener("pointerdown", (start) => {
      if (start.button !== 0) return;
      select(handles.indexOf(handle));
      const from = selected;
      let current: StopEdit = { stops, index: selected };
      /** Where each gradient has the dragged stop, which passes the others as it moves. The shown gradient comes first. */
      const at = new Map<string, number>();
      const show = () => {
        const { position } = current.stops[current.index]!;
        handle.style.left = percent(position);
        handle.setAttribute("aria-valuenow", String(position / 1000));
        track.style.setProperty("--pg-gradient", stopsCss(current.stops, theme));
        positionInput().value = String(position / 1000);
      };
      followDrag(handle, start, {
        move: (event) => {
          const position = positionAt(event.clientX);
          if (position === undefined || position === current.stops[current.index]!.position) return undefined;
          current = moveStop(current.stops, current.index, position);
          state.refocus = true;
          show();
          return () =>
            run((gradient, id) => {
              const own = sorted(gradient);
              const index = at.get(id) ?? from;
              if (index >= own.length) return gradient;
              const moved = moveStop(own, index, position);
              at.set(id, moved.index);
              if (at.keys().next().value === id) state.index = moved.index;
              return { ...gradient, stops: moved.stops };
            });
        },
        restore: () => {
          current = { stops, index: from };
          state.index = from;
          show();
        },
      });
    });
    handles.push(handle);
    rail.append(handle);
    mark(handle, index);
    handle.title = `${stop.position / 1000}%・${stopCss(stop.color, theme).toUpperCase()}`;
  }
  if (stops.length < MAX_STOPS)
    track.addEventListener("click", (event) => {
      const position = positionAt(event.clientX);
      if (position !== undefined) add(position);
    });
  fields.append(box);
  renderStop();
  if (state.refocus) {
    state.refocus = false;
    doc.defaultView!.requestAnimationFrame(() => handles[selected]?.focus({ preventScroll: true }));
  }

  // Only the changed fields apply. The selected stop is the one at the same place in the order, and a gradient without one
  // keeps its stops.
  return (event) => {
    const paint = colorEdit(event, fields.fields.get("stopColor") as HTMLInputElement);
    const colored: ColorEdit | undefined =
      paint && paint.kind !== "none"
        ? paint
        : fields.dirty.has("stopAlpha")
          ? { kind: "alpha", alpha: fields.stored("stopAlpha") }
          : undefined;
    const position = fields.dirty.has("stopPosition") ? fields.stored("stopPosition") : undefined;
    if (position !== undefined) state.index = moveStop(stops, selected, position).index;
    const angle = fields.dirty.has("gradientAngle") ? normalizeAngle(fields.stored("gradientAngle")) : undefined;
    return (gradient) => {
      const own = sorted(gradient);
      const stop = own[selected];
      if (stop && colored) own[selected] = { ...stop, color: applyColorEdit(stop.color, colored) };
      const { path, ...linear } = gradient;
      const shape = fields.value("gradientPath") as "linear" | GradientPath["kind"];
      const nextPath = !fields.dirty.has("gradientPath")
        ? path
        : shape === "linear"
          ? undefined
          : { focus: path?.focus ?? { ...CENTER_FOCUS }, kind: shape };
      return {
        ...linear,
        ...(nextPath ? { path: nextPath } : {}),
        ...(angle !== undefined && { angle }),
        stops: stop && position !== undefined ? moveStop(own, selected, position).stops : own,
      };
    };
  };
}

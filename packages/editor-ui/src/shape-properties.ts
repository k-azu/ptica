import {
  type Color,
  type Deck,
  type DrawingCapabilities,
  EMU_PER_POINT,
  type Fill,
  type Frame,
  type Line,
  lineEndpoints,
  type Operation,
  points,
  type ShapeElement,
  type SlideElement,
  setShapeAdjustments,
  shapeAdjustmentHandles,
} from "@ptica/core/app-api";
import {
  applyFillEdit,
  applyLineEdit,
  contentFrame,
  frameCapabilities,
  isLineGeometry,
  type LinePatch,
  moveLineEnd,
  patchLine,
  resolveColor,
  selectionFormat,
  setElementFrame,
} from "@ptica/core/engine";
import { colorEdit, enableColorAlpha, markColorMixed } from "./color-picker.ts";
import {
  convertFill,
  FILL_KIND_OPTIONS,
  FILL_KIND_OPTIONS_WITH_IMAGE,
  type FillKindChoice,
  fillKindChoice,
  patternFields,
} from "./fill-kinds.ts";
import { type GradientEdit, type GradientStopState, gradientFields } from "./gradient-fields.ts";
import { iconButton, iconToggle, propertyIcon, shortLabel } from "./icon-controls.ts";
import { lineEndSizes, linePicker } from "./line-picker.ts";
import { type ApplyEdit, elementEdit } from "./property-edit.ts";
import { detailsBlock, PropertyFields } from "./property-fields.ts";
import { EMU_PER_CM } from "./units.ts";

const rgb = (color: Color, deck: Deck) => `#${resolveColor(color, deck.theme)}`;

/**
 * 節の見出しの右に、追加（＋）または削除（−）のボタンを置く。Figmaと同じく、色なしのときは欄を出さず、
 * 追加すると既定の色で始める。チェックボックスで「なし」を切り替えるより、今の状態が見出しだけで分かる。
 */
function sectionToggle(fields: PropertyFields, label: string, present: boolean, run: () => void): HTMLButtonElement {
  const doc = fields.parent.ownerDocument;
  let heading = fields.parent.querySelector<HTMLElement>(":scope > h3");
  if (!heading) {
    heading = doc.createElement("h3");
    heading.textContent = label;
    fields.parent.prepend(heading);
  }
  heading.classList.add("pg-section-head");
  const button = iconButton(doc, `${label}を${present ? "削除" : "追加"}`, present ? "minus" : "plus", run);
  button.className = "pg-section-toggle";
  heading.append(button);
  if (!present) fields.parent.classList.add("pg-fields-empty");
  return button;
}

export const DEFAULT_SHAPE_FILL: Fill = { kind: "solid", color: { kind: "theme", value: "accent1" } };
export const DEFAULT_BACKGROUND: Fill = { kind: "solid", color: { kind: "theme", value: "lt1" } };

/**
 * A change of a fill, made from the fill as it is when the change applies. id names the element or the slide that has it.
 * A change of one kind of fill, such as the angle of a gradient, leaves a fill that became another kind as it is.
 */
export type FillEdit = (fill: Fill, id: string) => Fill;
/** A change of a line, as {@link FillEdit}. */
type LineEdit = (line: Line) => Line;

type ImageTile = NonNullable<Extract<Fill, { kind: "image" }>["tile"]>;
const NONE = { kind: "none" } as const;

/** The edit that changes the fills of the elements that have one. */
export const fillEdit =
  (ids: readonly string[], edit: FillEdit) =>
  (deck: Deck): Operation[] =>
    selectionFormat(deck, ids).elements.flatMap((el) => {
      if (el.type !== "shape" || isLineGeometry(el.geometry)) return [];
      const fill = edit(el.fill, el.id);
      return fill === el.fill ? [] : [{ type: "setElementProps", elementId: el.id, props: { fill } }];
    });

/** The edit that changes the lines of the elements that have one. */
export const lineEdit =
  (ids: readonly string[], edit: LineEdit) =>
  (deck: Deck): Operation[] =>
    selectionFormat(deck, ids).elements.flatMap((el) => {
      if (el.type !== "shape" && el.type !== "image") return [];
      const line = edit(el.line);
      return line === el.line ? [] : [{ type: "setElementProps", elementId: el.id, props: { line } }];
    });

const DEFAULT_TILE: ImageTile = { x: 0, y: 0, scaleX: 100000, scaleY: 100000, alignment: "tl", flip: "none" };

/**
 * The fields of a fill, with buttons in the heading that add and remove it. The color picker changes the opacity. Without
 * a fill there are no fields. Returns the edit that a change of a field makes.
 */
export function fillFields(
  fields: PropertyFields,
  fill: Fill,
  deck: Deck,
  gradients: DrawingCapabilities["gradients"],
  set: {
    /** Applies an edit of the buttons and the gradient bar. Changes in a row with the same mergeKey are one step of undo. */
    apply: (edit: FillEdit, mergeKey?: string) => void;
    initial: Fill;
    heading: string;
    stop?: GradientStopState;
    chooseImage?: () => void;
  },
): (event?: Event) => FillEdit {
  sectionToggle(fields, set.heading, fill.kind !== "none", () =>
    set.apply((own) => (fill.kind !== "none" ? NONE : own.kind === "none" ? set.initial : own)),
  );
  if (fill.kind === "none") return () => (own) => own;
  const shownKind = fillKindChoice(fill);
  const kindField = fields.select("fillKind", "塗りの種類", set.chooseImage ? FILL_KIND_OPTIONS_WITH_IMAGE : FILL_KIND_OPTIONS, shownKind);
  kindField.closest("label")!.classList.add("pg-field-wide");
  /** Another kind converts the fill. Without one, the fields of the kind that shows make the edit. */
  const orConvert =
    (edit: (event?: Event) => FillEdit) =>
    (event?: Event): FillEdit => {
      const kind = kindField.value as FillKindChoice;
      return kind === shownKind ? edit(event) : (own) => convertFill(own, kind);
    };
  if (set.chooseImage) {
    // 種類を「画像」に変えた時点では文書を変えず、ファイルを選んでから塗りを置き換える。
    const choose = set.chooseImage;
    kindField.addEventListener(
      "change",
      (event) => {
        if (kindField.value !== "image") return;
        event.stopImmediatePropagation();
        kindField.value = shownKind;
        choose();
      },
      { capture: true },
    );
  }
  if (fill.kind === "image") {
    if (set.chooseImage) fields.button("画像を差し替え", set.chooseImage);
    const alpha = fields.input("imageAlpha", "不透明度（%）", (fill.alpha ?? 100000) / 1000, "number");
    alpha.min = "0";
    alpha.max = "100";
    fields.input("imageTile", "画像をタイル状に並べる", !!fill.tile, "checkbox").closest("label")!.classList.add("pg-field-wide");
    const tileFields = detailsBlock(fields.parent, "タイルの設定", "imageTileDetails");
    tileFields.parentElement!.hidden = !fill.tile;
    fields.within(tileFields, () => {
      fields.input("imageTileX", "横の位置（cm）", (fill.tile?.x ?? 0) / EMU_PER_CM, "number").step = "0.01";
      fields.input("imageTileY", "縦の位置（cm）", (fill.tile?.y ?? 0) / EMU_PER_CM, "number").step = "0.01";
      for (const [key, label, value] of [
        ["imageTileScaleX", "横の倍率（%）", fill.tile?.scaleX],
        ["imageTileScaleY", "縦の倍率（%）", fill.tile?.scaleY],
      ] as const) {
        const input = fields.input(key, label, (value ?? 100000) / 1000, "number");
        input.min = "0.001";
        input.step = "0.001";
      }
      fields.select(
        "imageTileAlignment",
        "タイルの基準",
        [
          ["tl", "左上"],
          ["t", "上"],
          ["tr", "右上"],
          ["l", "左"],
          ["ctr", "中央"],
          ["r", "右"],
          ["bl", "左下"],
          ["b", "下"],
          ["br", "右下"],
        ],
        fill.tile?.alignment ?? "tl",
      );
      fields.select(
        "imageTileFlip",
        "タイルの反転",
        [
          ["none", "なし"],
          ["x", "左右"],
          ["y", "上下"],
          ["xy", "左右と上下"],
        ],
        fill.tile?.flip ?? "none",
      );
    });
    return orConvert(() => (own) => {
      if (own.kind !== "image") return own;
      const changed = (key: string) => fields.dirty.has(key);
      const alpha = changed("imageAlpha") ? { alpha: Math.round(fields.number("imageAlpha") * 1000) } : {};
      if (![...fields.dirty].some((key) => key.startsWith("imageTile"))) return { ...own, ...alpha };
      const { tile, ...rest } = own;
      if (!(changed("imageTile") ? fields.checked("imageTile") : tile)) return { ...rest, ...alpha };
      const next = { ...DEFAULT_TILE, ...tile };
      if (changed("imageTileX")) next.x = Math.round(fields.number("imageTileX") * EMU_PER_CM);
      if (changed("imageTileY")) next.y = Math.round(fields.number("imageTileY") * EMU_PER_CM);
      if (changed("imageTileScaleX")) next.scaleX = Math.round(fields.number("imageTileScaleX") * 1000);
      if (changed("imageTileScaleY")) next.scaleY = Math.round(fields.number("imageTileScaleY") * 1000);
      if (changed("imageTileAlignment")) next.alignment = fields.value("imageTileAlignment") as ImageTile["alignment"];
      if (changed("imageTileFlip")) next.flip = fields.value("imageTileFlip") as ImageTile["flip"];
      return { ...rest, ...alpha, tile: next };
    });
  }
  if (fill.kind === "gradient") {
    const ofGradient =
      (edit: GradientEdit): FillEdit =>
      (own, id) =>
        own.kind === "gradient" ? edit(own, id) : own;
    const value = gradientFields(fields, fill, deck, gradients, (edit, mergeKey) => set.apply(ofGradient(edit), mergeKey), set.stop);
    return orConvert((event) => ofGradient(value(event)));
  }
  if (fill.kind === "pattern") {
    const value = patternFields(fields, fill, deck, (c) => rgb(c, deck));
    return orConvert(() => {
      const edit = value();
      return (own) => (own.kind === "pattern" ? edit(own) : own);
    });
  }
  const color = fields.input("fill", `${set.heading}の色`, rgb(fill.color, deck), "color", { caption: "色" });
  enableColorAlpha(color, fill.color);
  return orConvert((event) => {
    const edit = colorEdit(event, color);
    return (own) => (edit ? applyFillEdit(own, edit) : own);
  });
}

/** The position and size of an element, or the ends of a line. */
export function frameProperties(parent: HTMLElement, el: SlideElement, apply: ApplyEdit): void {
  const can = frameCapabilities(el);
  if (el.type === "shape" && can.line) {
    const ends = lineEndpoints(el);
    const fields = new PropertyFields(parent, "始点と終点");
    for (const end of ["start", "end"] as const)
      for (const axis of ["x", "y"] as const) {
        const node = fields.input(
          `${end}:${axis}`,
          `${end === "start" ? "始点" : "終点"}${axis.toUpperCase()}(cm)`,
          ends[end][axis] / EMU_PER_CM,
          "number",
        );
        shortLabel(node, `${end === "start" ? "始" : "終"}${axis.toUpperCase()}`);
      }
    fields.onChange(() =>
      apply(
        elementEdit(el.id, "shape", (line, deck) => {
          const end = [...fields.dirty][0]!.split(":")[0] as "start" | "end";
          const point = { ...lineEndpoints(line)[end] };
          for (const axis of ["x", "y"] as const)
            if (fields.dirty.has(`${end}:${axis}`)) point[axis] = Math.round(fields.number(`${end}:${axis}`) * EMU_PER_CM);
          return moveLineEnd(deck, line.id, end, point);
        }),
        "線の端点の変更",
      ),
    );
    return;
  }
  const fields = new PropertyFields(parent, "位置と大きさ"),
    frame = contentFrame(el);
  for (const [key, label] of [
    ["x", "位置X(cm)"],
    ["y", "位置Y(cm)"],
    ["cx", "横幅(cm)"],
    ["cy", "高さ(cm)"],
  ] as const) {
    const node = fields.input(key, label, frame[key] / EMU_PER_CM, "number");
    shortLabel(node, { x: "X", y: "Y", cx: "W", cy: "H" }[key]);
    if (key === "cx" || key === "cy") {
      node.min = "0.00001";
      if (!can.resize) node.disabled = true;
    }
  }
  if (can.rotate) {
    const rot = fields.input("rot", "回転(度)", Math.round((frame.rot / 60000) * 100) / 100, "number");
    rot.min = "-360";
    rot.max = "360";
    shortLabel(rot, propertyIcon(parent.ownerDocument, "rotate"));
    const flips = parent.ownerDocument.createElement("div");
    flips.className = "pg-icon-row pg-icon-row-inline";
    for (const [key, label, icon] of [
      ["flipH", "左右反転", "flipH"],
      ["flipV", "上下反転", "flipV"],
    ] as const)
      flips.append(iconToggle(fields.input(key, label, frame[key], "checkbox"), propertyIcon(parent.ownerDocument, icon)));
    fields.parent.append(flips);
  }
  fields.onChange(() =>
    apply((deck) => {
      const patch: Partial<Frame> = {};
      for (const key of ["x", "y", "cx", "cy"] as const)
        if (fields.dirty.has(key)) patch[key] = Math.round(fields.number(key) * EMU_PER_CM);
      if (fields.dirty.has("rot")) patch.rot = Math.round(fields.number("rot") * 60000);
      for (const key of ["flipH", "flipV"] as const) if (fields.dirty.has(key)) patch[key] = fields.checked(key);
      return setElementFrame(deck, el.id, patch);
    }, "位置と寸法の変更"),
  );
}

/** 塗り・線・形状。スタイルの欄に置く。 */
export function styleProperties(
  parent: HTMLElement,
  deck: Deck,
  el: SlideElement,
  gradients: DrawingCapabilities["gradients"],
  apply: ApplyEdit,
  stop?: GradientStopState,
  chooseFillImage?: (shape: ShapeElement) => void,
): void {
  if (el.type !== "shape" && el.type !== "image") return;
  const line = el.type === "shape" && isLineGeometry(el.geometry);
  if (el.type === "shape" && !line) {
    const fillSection = new PropertyFields(parent, "塗り");
    const fill = fillFields(fillSection, el.fill, deck, gradients, {
      heading: "塗り",
      initial: DEFAULT_SHAPE_FILL,
      ...(stop ? { stop } : {}),
      ...(chooseFillImage ? { chooseImage: () => chooseFillImage(el) } : {}),
      apply: (edit, mergeKey) => apply(fillEdit([el.id], edit), "塗りの変更", mergeKey),
    });
    fillSection.onChange((event) => apply(fillEdit([el.id], fill(event)), "塗りの変更"));
  }
  const lineSection = new PropertyFields(parent, "線");
  // 線の図形では線を消せない（消すと見えなくなる）ので、追加・削除のボタンは図形の枠線と画像だけに置く。
  const lineValue = lineFields(
    lineSection,
    el.line,
    deck,
    true,
    line ? {} : { fold: "種類と矢印", set: (edit) => apply(lineEdit([el.id], edit), "線の変更") },
  );
  if (el.type === "shape" && el.geometry === "line") {
    lineSection.select(
      "routing",
      "接続線の経路",
      [
        ["straight", "直線"],
        ["elbow", "折れ線"],
        ["auto", "自動折れ線"],
      ],
      el.routing ?? "straight",
    );
  }
  lineSection.onChange((event) =>
    apply(
      lineSection.dirty.has("routing")
        ? () => [
            {
              type: "setElementProps",
              elementId: el.id,
              props: { routing: lineSection.value("routing") as NonNullable<ShapeElement["routing"]> },
            },
          ]
        : lineEdit([el.id], lineValue(event)),
      "線の変更",
    ),
  );
  if (el.type === "shape") {
    const handles = shapeAdjustmentHandles(el).filter((handle) => handle.kind !== "vertex");
    if (handles.length) {
      // 形状はハンドルのドラッグで変えるのが普段の操作なので、数値の入力は詳細に入れる。
      const adjustments = new PropertyFields(parent, "形状");
      adjustments.details("数値で調整", "adjustments");
      const seen = new Set<string>();
      for (const h of handles)
        for (const c of h.controls) {
          if (seen.has(c.name)) continue;
          seen.add(c.name);
          const divisor = c.axis === "angle" ? 60000 : el.customGeometry ? 1 : 1000;
          const axis = { x: "横方向", y: "縦方向", radius: "半径", angle: "角度" }[c.axis];
          const label =
            el.geometry === "roundRect"
              ? "角丸半径(短辺の%)"
              : `${handles.length > 1 ? `調整点${h.index + 1}の` : ""}${axis}(${c.axis === "angle" ? "度" : el.customGeometry ? "値" : "%"})`;
          const input = adjustments.input(c.name, label, Math.max(c.min, Math.min(c.max, c.value)) / divisor, "number");
          input.min = String(c.min / divisor);
          input.max = String(c.max / divisor);
        }
      adjustments.onChange(() =>
        apply(
          elementEdit(el.id, "shape", (shape) => {
            const values: Record<string, number> = {};
            for (const h of handles)
              for (const c of h.controls)
                if (adjustments.dirty.has(c.name))
                  values[c.name] = adjustments.number(c.name) * (c.axis === "angle" ? 60000 : el.customGeometry ? 1 : 1000);
            return setShapeAdjustments(shape, values);
          }),
          "図形の形状変更",
        ),
      );
      if (!el.customGeometry)
        adjustments.button("図形の調整をリセット", () =>
          apply(() => [{ type: "setElementProps", elementId: el.id, props: { adjustments: {} } }], "図形の調整をリセット"),
        );
    }
  }
}

const DEFAULT_LINE: Line = {
  kind: "solid",
  color: { kind: "theme", value: "dk1" },
  width: EMU_PER_POINT,
  dash: "solid",
  headEnd: { type: "none", width: "med", length: "med" },
  tailEnd: { type: "none", width: "med", length: "med" },
};

/** The parts of the lines of several elements that differ. */
type MixedLine = ReadonlySet<"color" | "width" | "dash">;
export function mixedLine(elements: readonly SlideElement[]): MixedLine {
  const lines = elements.flatMap((el) => (el.type === "shape" || el.type === "image" ? [el.line] : []));
  const differs = (part: (line: Extract<Line, { kind: "solid" }>) => unknown) =>
    new Set(lines.map((line) => JSON.stringify(line.kind === "solid" ? part(line) : null))).size > 1;
  return new Set([
    ...(differs((line) => line.color) ? (["color"] as const) : []),
    ...(differs((line) => line.width) ? (["width"] as const) : []),
    ...(differs((line) => line.dash) ? (["dash"] as const) : []),
  ]);
}

export const LINE_DASHES = [
  ["solid", "実線"],
  ["dash", "破線"],
  ["sysDot", "点線"],
  ["sysDash", "短い破線"],
  ["dashDot", "一点鎖線"],
  ["lgDash", "長い破線"],
] as const;
export const LINE_ENDS = [
  ["none", "なし"],
  ["triangle", "三角"],
  ["arrow", "矢印"],
  ["stealth", "くさび"],
  ["diamond", "ひし形"],
  ["oval", "丸"],
] as const;

/** What the changed fields say of a line. The fields that did not change are not in it. */
function linePatch(fields: PropertyFields): LinePatch {
  const patch: LinePatch = {};
  if (fields.dirty.has("lineWidth")) patch.width = points(fields.number("lineWidth"));
  if (fields.dirty.has("dash")) patch.dash = fields.value("dash") as NonNullable<LinePatch["dash"]>;
  for (const key of ["headEnd", "tailEnd"] as const)
    if (fields.dirty.has(key)) patch[key] = fields.value(key) as NonNullable<LinePatch["headEnd"]>;
  return patch;
}

/**
 * The color, width, dash and ends of a line, for the panel and the bubble. What is in mixed shows no value. Returns the
 * edit that a change of a field makes, which changes only what the person changed.
 */
export function lineFields(
  fields: PropertyFields,
  line: Line,
  deck: Deck,
  arrows: boolean,
  {
    mixed,
    fold,
    set,
  }: {
    mixed?: MixedLine;
    /** Puts the dash and the ends into a fold of this name. */
    fold?: string;
    /** Puts a button that adds or removes the line into the heading, instead of the check box. */
    set?: (edit: LineEdit) => void;
  } = {},
): (event?: Event) => LineEdit {
  if (set) {
    sectionToggle(fields, "線", line.kind !== "none", () =>
      set((own) => (line.kind !== "none" ? NONE : own.kind === "none" ? DEFAULT_LINE : own)),
    );
    if (line.kind === "none") return () => (own) => own;
  }
  const color = fields.input("line", "線の色", line.kind === "solid" ? rgb(line.color, deck) : "#000000", "color", { caption: "色" });
  enableColorAlpha(color, line.kind === "solid" ? line.color : undefined);
  if (mixed?.has("color")) markColorMixed(color);
  const width = fields.input("lineWidth", "線の太さ(pt)", line.kind === "solid" ? line.width / EMU_PER_POINT : 1, "number", {
    caption: "太さ(pt)",
  });
  width.min = "0";
  if (mixed?.has("width")) {
    width.value = "";
    width.placeholder = "混在";
  }
  if (!set)
    fields
      .input("lineNone", "線なし", line.kind === "none", "checkbox")
      .closest("label")!
      .classList.add("pg-field-wide");
  if (fold) fields.details(fold, "lineDetails");
  const dash = mixed?.has("dash") ? "" : line.kind === "solid" ? line.dash : "solid";
  fields.line("dash", "線の種類", LINE_DASHES, dash, { caption: "種類" });
  fields.fields.get("dash")!.closest("label")!.classList.add("pg-field-wide");
  if (arrows)
    for (const [key, label] of [
      ["headEnd", "始点の矢印"],
      ["tailEnd", "終点の矢印"],
    ] as const) {
      const end = line.kind === "solid" ? line[key] : undefined;
      fields.line(key, label, LINE_ENDS, end?.type ?? "none");
      if (end && end.type !== "none") {
        const select = fields.select(
          `${key}Size`,
          `${label}の大きさ`,
          lineEndSizes.map((s) => [s.value, s.label] as const),
          `${end.width}-${end.length}`,
        );
        linePicker(select, key, end.type);
      }
    }
  return (event) => {
    const input = fields.fields.get("line") as HTMLInputElement | undefined;
    const edit = input && colorEdit(event, input);
    if (edit) return (own) => applyLineEdit(own, edit);
    if (!set && fields.checked("lineNone") && !["line", "lineWidth", "dash", "headEnd", "tailEnd"].some((key) => fields.dirty.has(key)))
      return () => NONE;
    return (own) => {
      const next = patchLine(own, linePatch(fields));
      for (const key of ["headEnd", "tailEnd"] as const) {
        if (!fields.dirty.has(`${key}Size`)) continue;
        const size = lineEndSizes.find((s) => s.value === fields.value(`${key}Size`));
        if (size) next[key] = { ...next[key], width: size.width, length: size.length };
      }
      return next;
    };
  };
}

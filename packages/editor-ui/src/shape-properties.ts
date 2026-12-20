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
  frameCapabilities,
  isLineGeometry,
  type LinePatch,
  moveLineEnd,
  patchLine,
  resolveColor,
  setElementFrame,
  setSelectionFill,
  setSelectionLine,
} from "@ptica/core/engine";
import { colorEdit, enableColorAlpha } from "./color-picker.ts";
import {
  convertFill,
  FILL_KIND_OPTIONS,
  FILL_KIND_OPTIONS_WITH_IMAGE,
  type FillKindChoice,
  fillKindChoice,
  patternFields,
} from "./fill-kinds.ts";
import { type ApplyFill, type ApplyGradient, type GradientStopState, gradientFields } from "./gradient-fields.ts";
import { iconToggle, propertyIcon, shortLabel } from "./icon-controls.ts";
import { lineEndSizes, linePicker } from "./line-picker.ts";
import { detailsBlock, PropertyFields } from "./property-fields.ts";
import { EMU_PER_CM } from "./units.ts";

const rgb = (color: Color, deck: Deck) => `#${resolveColor(color, deck.theme)}`;

/**
 * 節の見出しの右に、追加（＋）または削除（−）のボタンを置く。Figmaと同じく、色なしのときは欄を出さず、
 * 追加すると既定の色で始める。チェックボックスで「なし」を切り替えるより、今の状態が見出しだけで分かる。
 */
export function sectionToggle(fields: PropertyFields, label: string, present: boolean, run: () => void): HTMLButtonElement {
  const doc = fields.parent.ownerDocument;
  let heading = fields.parent.querySelector<HTMLElement>(":scope > h3");
  if (!heading) {
    heading = doc.createElement("h3");
    heading.textContent = label;
    fields.parent.prepend(heading);
  }
  heading.classList.add("pg-section-head");
  const button = doc.createElement("button");
  button.type = "button";
  button.className = "pg-section-toggle";
  const action = `${label}を${present ? "削除" : "追加"}`;
  button.setAttribute("aria-label", action);
  button.title = action;
  button.append(propertyIcon(doc, present ? "minus" : "plus"));
  button.onclick = run;
  heading.append(button);
  if (!present) fields.parent.classList.add("pg-fields-empty");
  return button;
}

export const DEFAULT_SHAPE_FILL: Fill = { kind: "solid", color: { kind: "theme", value: "accent1" } };
export const DEFAULT_BACKGROUND: Fill = { kind: "solid", color: { kind: "theme", value: "lt1" } };

/**
 * 塗りの色。不透明度は色のパネルで変える。色なしのときは欄を出さず、見出しの＋で既定の色を追加する。
 * set を渡すと見出しに追加・削除のボタンを置く（渡さないときは従来どおり「なし」のチェックボックス）。
 */
export function fillFields(
  fields: PropertyFields,
  fill: Fill,
  deck: Deck,
  label: string,
  gradients: DrawingCapabilities["gradients"],
  set?: {
    apply: ApplyFill;
    initial: Fill;
    heading: string;
    stop?: GradientStopState;
    chooseImage?: () => void;
    /** 複数選択で、グラデーションの変更を要素ごとに適用する。 */
    applyGradient?: ApplyGradient;
  },
): (event?: Event) => Fill {
  if (set) {
    sectionToggle(fields, set.heading, fill.kind !== "none", () => set.apply(fill.kind === "none" ? set.initial : { kind: "none" }));
    if (fill.kind === "none") return () => fill;
  }
  const kindField = fields.select(
    "fillKind",
    "塗りの種類",
    set?.chooseImage ? FILL_KIND_OPTIONS_WITH_IMAGE : FILL_KIND_OPTIONS,
    fillKindChoice(fill),
  );
  kindField.closest("label")!.classList.add("pg-field-wide");
  if (set?.chooseImage) {
    // 種類を「画像」に変えた時点では文書を変えず、ファイルを選んでから塗りを置き換える。
    const choose = set.chooseImage;
    kindField.addEventListener(
      "change",
      (event) => {
        if (kindField.value !== "image") return;
        event.stopImmediatePropagation();
        kindField.value = fillKindChoice(fill);
        choose();
      },
      { capture: true },
    );
  }
  if (fill.kind === "image") {
    if (set?.chooseImage) fields.button("画像を差し替え", set.chooseImage);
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
    if (!set) fields.input("none", `${label}なし`, false, "checkbox");
    return () => {
      if (!set && fields.checked("none")) return { kind: "none" };
      if (fields.value("fillKind") !== "image") return convertFill(fill, fields.value("fillKind") as FillKindChoice);
      const { tile: _tile, ...rest } = fill;
      const result: Extract<Fill, { kind: "image" }> = { ...rest };
      if (fields.dirty.has("imageAlpha")) result.alpha = Math.round(Number(fields.value("imageAlpha")) * 1000);
      if (fields.checked("imageTile"))
        result.tile = {
          x: Math.round(Number(fields.value("imageTileX")) * EMU_PER_CM),
          y: Math.round(Number(fields.value("imageTileY")) * EMU_PER_CM),
          scaleX: Math.round(Number(fields.value("imageTileScaleX")) * 1000),
          scaleY: Math.round(Number(fields.value("imageTileScaleY")) * 1000),
          alignment: fields.value("imageTileAlignment") as NonNullable<typeof result.tile>["alignment"],
          flip: fields.value("imageTileFlip") as NonNullable<typeof result.tile>["flip"],
        };
      return result;
    };
  }
  if (fill.kind === "gradient" || fill.kind === "pattern") {
    const value =
      fill.kind === "gradient"
        ? gradientFields(fields, fill, deck, gradients, set?.apply, set?.stop, set?.applyGradient)
        : patternFields(fields, fill, deck, (c) => rgb(c, deck));
    if (!set) fields.input("none", `${label}なし`, false, "checkbox");
    return (event) => (!set && fields.checked("none") ? { kind: "none" } : value(event));
  }
  enableColorAlpha(
    fields.input("fill", label, fill.kind === "solid" ? rgb(fill.color, deck) : "#FFFFFF", "color"),
    fill.kind === "solid" ? fill.color : undefined,
  );
  if (!set)
    fields
      .input("none", `${label}なし`, fill.kind === "none", "checkbox")
      .closest("label")!
      .classList.add("pg-field-wide");
  let current: Fill = fill;
  return (event) => {
    const kind = fields.value("fillKind") as FillKindChoice;
    if (kind !== "solid") return convertFill(current, kind);
    if (!set && fields.checked("none") && !fields.dirty.has("fill")) return { kind: "none" };
    const edit = colorEdit(event, fields.fields.get("fill") as HTMLInputElement);
    if (edit) current = applyFillEdit(current, edit);
    return current;
  };
}

/** 位置とサイズ（線の図形では始点と終点）。配置の欄に置く。 */
export function frameProperties(
  parent: HTMLElement,
  deck: Deck,
  el: SlideElement,
  apply: (run: () => Operation[], label: string) => void,
): void {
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
      apply(() => {
        const end = [...fields.dirty][0]!.split(":")[0] as "start" | "end";
        return moveLineEnd(deck, el.id, end, {
          x: Math.round(fields.number(`${end}:x`) * EMU_PER_CM),
          y: Math.round(fields.number(`${end}:y`) * EMU_PER_CM),
        });
      }, "線の端点の変更"),
    );
    return;
  }
  const fields = new PropertyFields(parent, "位置とサイズ");
  for (const [key, label] of [
    ["x", "位置X(cm)"],
    ["y", "位置Y(cm)"],
    ["cx", "横幅(cm)"],
    ["cy", "高さ(cm)"],
  ] as const) {
    const node = fields.input(key, label, el.frame[key] / EMU_PER_CM, "number");
    shortLabel(node, { x: "X", y: "Y", cx: "W", cy: "H" }[key]);
    if (key === "cx" || key === "cy") {
      node.min = "0.00001";
      if (!can.resize) node.disabled = true;
    }
  }
  if (can.rotate) {
    const rot = fields.input("rot", "回転(度)", Math.round((el.frame.rot / 60000) * 100) / 100, "number");
    rot.min = "-360";
    rot.max = "360";
    shortLabel(rot, propertyIcon(parent.ownerDocument, "rotate"));
    const flips = parent.ownerDocument.createElement("div");
    flips.className = "pg-icon-row pg-icon-row-inline";
    for (const [key, label, icon] of [
      ["flipH", "左右反転", "flipH"],
      ["flipV", "上下反転", "flipV"],
    ] as const)
      flips.append(iconToggle(fields.input(key, label, el.frame[key], "checkbox"), propertyIcon(parent.ownerDocument, icon)));
    fields.parent.append(flips);
  }
  fields.onChange(() =>
    apply(() => {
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
  apply: (run: () => Operation[], label: string, mergeKey?: string) => void,
  stop?: GradientStopState,
  chooseFillImage?: (shape: ShapeElement) => void,
): void {
  if (el.type !== "shape" && el.type !== "image") return;
  const line = el.type === "shape" && isLineGeometry(el.geometry);
  if (el.type === "shape" && !line) {
    const fillSection = new PropertyFields(parent, "塗り");
    const fill = fillFields(fillSection, el.fill, deck, "図形の塗り", gradients, {
      heading: "塗り",
      initial: DEFAULT_SHAPE_FILL,
      ...(stop ? { stop } : {}),
      ...(chooseFillImage ? { chooseImage: () => chooseFillImage(el) } : {}),
      apply: (next, mergeKey) => apply(() => setSelectionFill(deck, [el.id], next), "塗りの変更", mergeKey),
    });
    fillSection.onChange((event) => apply(() => setSelectionFill(deck, [el.id], fill(event)), "塗りの変更"));
  }
  const lineSection = new PropertyFields(parent, "線");
  // 線の図形では線を消せない（消すと見えなくなる）ので、追加・削除のボタンは図形の枠線と画像だけに置く。
  const lineValue = lineFields(
    lineSection,
    el.line,
    deck,
    true,
    undefined,
    line ? undefined : "線種と矢印",
    line
      ? undefined
      : {
          apply: (next) => apply(() => setSelectionLine(deck, [el.id], next), "線の変更"),
        },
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
    apply(() => {
      if (lineSection.dirty.has("routing"))
        return [
          {
            type: "setElementProps",
            elementId: el.id,
            props: { routing: lineSection.value("routing") as NonNullable<ShapeElement["routing"]> },
          },
        ];
      return setSelectionLine(deck, [el.id], lineValue(event));
    }, "線の変更"),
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
        apply(() => {
          const values: Record<string, number> = {};
          for (const h of handles)
            for (const c of h.controls)
              if (adjustments.dirty.has(c.name))
                values[c.name] = adjustments.number(c.name) * (c.axis === "angle" ? 60000 : el.customGeometry ? 1 : 1000);
          return setShapeAdjustments(el, values);
        }, "図形の形状変更"),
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

/** 変更した欄だけの線の書式。複数選択では要素ごとの線に重ねるので、変更していない項目を含めない。 */
export function linePatch(fields: PropertyFields): LinePatch {
  const patch: LinePatch = {};
  if (fields.dirty.has("lineWidth")) patch.width = points(fields.number("lineWidth"));
  if (fields.dirty.has("dash")) patch.dash = fields.value("dash") as NonNullable<LinePatch["dash"]>;
  for (const key of ["headEnd", "tailEnd"] as const)
    if (fields.dirty.has(key)) patch[key] = fields.value(key) as NonNullable<LinePatch["headEnd"]>;
  return patch;
}

/** 枠線の色・幅・線種・線端の欄。サイドパネルとバブルで同じ解釈にするため、変更した項目だけを元の線に重ねる。 */
export function lineFields(
  fields: PropertyFields,
  line: Line,
  deck: Deck,
  arrows: boolean,
  labels: { color: string | null; width: string; none: string; dash: string; headEnd: string; tailEnd: string } = {
    color: "枠線色",
    width: "枠線幅(pt)",
    none: "枠線なし",
    dash: "線種",
    headEnd: "始点の矢印",
    tailEnd: "終点の矢印",
  },
  /** 指定すると、線種と線端をこの名前の折りたたみに入れる。 */
  detailsLabel?: string,
  /** 指定すると「なし」のチェックボックスの代わりに、節の見出しに追加・削除のボタンを置く。 */
  set?: { apply(line: Line): void },
): (event?: Event) => Line {
  if (set) {
    sectionToggle(fields, "線", line.kind !== "none", () => set.apply(line.kind === "none" ? DEFAULT_LINE : { kind: "none" }));
    if (line.kind === "none") return () => line;
  }
  if (labels.color !== null)
    enableColorAlpha(
      fields.input("line", labels.color, line.kind === "solid" ? rgb(line.color, deck) : "#000000", "color"),
      line.kind === "solid" ? line.color : undefined,
    );
  fields.input("lineWidth", labels.width, line.kind === "solid" ? line.width / EMU_PER_POINT : 1, "number").min = "0";
  if (!set)
    fields
      .input("lineNone", labels.none, line.kind === "none", "checkbox")
      .closest("label")!
      .classList.add("pg-field-wide");
  if (detailsLabel) fields.details(detailsLabel, "lineDetails");
  fields.line("dash", labels.dash, LINE_DASHES, line.kind === "solid" ? line.dash : "solid");
  fields.fields.get("dash")!.closest("label")!.classList.add("pg-field-wide");
  if (arrows)
    for (const key of ["headEnd", "tailEnd"] as const) {
      const end = line.kind === "solid" ? line[key] : undefined;
      fields.line(key, labels[key], LINE_ENDS, end?.type ?? "none");
      if (end && end.type !== "none") {
        const select = fields.select(
          `${key}Size`,
          `${labels[key]}のサイズ`,
          lineEndSizes.map((s) => [s.value, s.label] as const),
          `${end.width}-${end.length}`,
        );
        linePicker(select, key, end.type);
      }
    }
  let current = line;
  return (event) => {
    const input = fields.fields.get("line") as HTMLInputElement | undefined;
    const edit = input && colorEdit(event, input);
    if (edit) {
      current = applyLineEdit(current, edit);
      return current;
    }
    if (!set && fields.checked("lineNone") && !["line", "lineWidth", "dash", "headEnd", "tailEnd"].some((key) => fields.dirty.has(key)))
      return { kind: "none" };
    const next = patchLine(current, linePatch(fields));
    for (const key of ["headEnd", "tailEnd"] as const) {
      if (!fields.dirty.has(`${key}Size`)) continue;
      const size = lineEndSizes.find((s) => s.value === fields.value(`${key}Size`));
      if (size) next[key] = { ...next[key], width: size.width, length: size.length };
    }
    return next;
  };
}

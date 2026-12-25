// Where the selected elements are on the slide, how large they are, and what lies over what.
import { type CanvasKeyName, COMMAND_NAMES } from "@ptica/canvas";
import {
  align,
  contentFrame,
  type Deck,
  distribute,
  type Frame,
  frameCapabilities,
  lineEndpoints,
  locateElement,
  moveLineEnd,
  type Operation,
  reorderElements,
  type ShapeElement,
  type SlideElement,
  setElementFrame,
  slideSpace,
  stepElements,
} from "@ptica/core/engine";
import { iconButton, iconToggle, nameIcon, type PropertyIconName, propertyIcon } from "./icon-controls.ts";
import { type ApplyEdit, elementEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";
import { measure, shownNumber } from "./units.ts";

/** What a person chose for the section and the document does not keep. */
export interface ArrangeChoices {
  /** Several elements line up with the slide in place of each other. */
  toSlide: boolean;
  /** A change of the width or the height keeps their ratio, by the kind of what is selected. Images do from the start. */
  readonly keepRatio: Map<string, boolean>;
}
interface ArrangeTarget {
  readonly kind: string;
  /** The selected elements as they are on the slide, also when a group around them is turned. */
  readonly elements: readonly SlideElement[];
  readonly edit: ApplyEdit;
  readonly choices: ArrangeChoices;
}

const ALIGNMENTS = [
  ["left", "alignLeft"],
  ["center", "alignCenter"],
  ["right", "alignRight"],
  ["top", "alignTop"],
  ["middle", "alignMiddle"],
  ["bottom", "alignBottom"],
] as const;

const isLine = (element: SlideElement): element is ShapeElement => element.type === "shape" && frameCapabilities(element).line;

export function placedElements(deck: Deck, ids: readonly string[]): SlideElement[] {
  const space = slideSpace(deck, ids);
  return ids.flatMap((id) => locateElement(space.deck, id)?.element ?? []);
}

/** What a closed section says: the size, or the length of a line. */
export function arrangeSummary(elements: readonly SlideElement[]): string | undefined {
  if (elements.length === 1 && isLine(elements[0]!)) {
    const { start, end } = lineEndpoints(elements[0]);
    return `長さ ${measure(Math.hypot(end.x - start.x, end.y - start.y), "cm")}`;
  }
  const sizes = elements.map((element) => contentFrame(element)).map(({ cx, cy }) => `${shownNumber(cx, "cm")} × ${measure(cy, "cm")}`);
  return new Set(sizes).size === 1 ? sizes[0] : "混在";
}

export function arrangeFields(parent: HTMLElement, target: ArrangeTarget): void {
  const { elements, edit } = target;
  const doc = parent.ownerDocument;
  const ids = elements.map(({ id }) => id);
  const fields = new PropertyFields(parent);
  /** An edit made where the elements are on the slide. */
  const placed = (run: (deck: Deck) => Operation[], label: string) =>
    edit((deck) => {
      const space = slideSpace(deck, ids);
      return space.operations(run(space.deck));
    }, label);
  const button = (icon: PropertyIconName, label: string, run: (deck: Deck) => Operation[], name = label) => {
    fields.append(iconButton(doc, label, icon, () => edit(run, name)));
  };

  if (elements.length > 1) {
    const choice = fields.select(
      "target",
      "そろえる",
      [
        ["selection", "選んだものどうし"],
        ["slide", "スライド"],
      ],
      target.choices.toSlide ? "slide" : "selection",
      { rebuildOnChange: false },
    );
    choice.addEventListener("change", (event) => {
      event.stopPropagation();
      target.choices.toSlide = choice.value === "slide";
    });
  }
  const aligned = fields.row("", () =>
    fields.joined(() => {
      for (const [edge, icon] of ALIGNMENTS)
        button(
          icon,
          COMMAND_NAMES[`align-${edge}`],
          (deck) => align(deck, ids, edge, ids.length === 1 || target.choices.toSlide ? { x: 0, y: 0, ...deck.slideSize } : undefined),
          "整列",
        );
    }, true),
  );
  aligned.setAttribute("aria-label", "整列");
  if (elements.length > 2)
    fields.row("間隔", () =>
      fields.joined(() => {
        button("distributeH", COMMAND_NAMES["distribute-horizontal"], (deck) => distribute(deck, ids, "horizontal"), "等間隔配置");
        button("distributeV", COMMAND_NAMES["distribute-vertical"], (deck) => distribute(deck, ids, "vertical"), "等間隔配置");
      }),
    );

  if (elements.length === 1 && isLine(elements[0]!)) lineEndPoints(new PropertyFields(parent), elements[0], placed);
  else frameFields(new PropertyFields(parent), target, placed);

  const order = new PropertyFields(parent);
  const row = order.row("", () => {
    for (const [text, id, keys, run] of [
      ["最前面", "order-front", "orderFront", (deck) => reorderElements(deck, ids, "front")],
      ["前へ", "order-forward", "orderForward", (deck) => stepElements(deck, ids, "forward")],
      ["後ろへ", "order-backward", "orderBackward", (deck) => stepElements(deck, ids, "backward")],
      ["最背面", "order-back", "orderBack", (deck) => reorderElements(deck, ids, "back")],
    ] as const satisfies readonly (readonly [string, keyof typeof COMMAND_NAMES, CanvasKeyName, (deck: Deck) => Operation[]])[])
      nameIcon(
        order.button(text, () => edit(run, COMMAND_NAMES[id])),
        COMMAND_NAMES[id],
        keys,
      );
  });
  row.setAttribute("aria-label", "重なり順");
  row.classList.add("pg-row-even");
}

function lineEndPoints(
  fields: PropertyFields,
  line: ShapeElement,
  placed: (run: (deck: Deck) => Operation[], label: string) => void,
): void {
  const points = lineEndpoints(line);
  const ends = [
    ["start", "始点"],
    ["end", "終点"],
  ] as const;
  for (const [end, name] of ends)
    fields.row(name, () => {
      for (const axis of ["x", "y"] as const)
        fields.number(`${end}:${axis}`, `${name}${axis.toUpperCase()}(cm)`, points[end][axis], { unit: "cm", caption: axis.toUpperCase() });
    });
  fields.onChange(() => {
    const [end] = ends.find(([end]) => fields.dirty.has(`${end}:x`) || fields.dirty.has(`${end}:y`)) ?? [];
    if (!end) return;
    placed(
      elementEdit(line.id, "shape", (own, deck) => {
        const point = { ...lineEndpoints(own)[end] };
        for (const axis of ["x", "y"] as const) if (fields.dirty.has(`${end}:${axis}`)) point[axis] = fields.stored(`${end}:${axis}`);
        return moveLineEnd(deck, line.id, end, point);
      }),
      "線の端点の変更",
    );
  });
}

function frameFields(
  fields: PropertyFields,
  { kind, elements, choices }: ArrangeTarget,
  placed: (run: (deck: Deck) => Operation[], label: string) => void,
): void {
  const doc = fields.parent.ownerDocument;
  const frames = elements.map((element) => contentFrame(element));
  const [first] = frames;
  const can = elements.map((element) => frameCapabilities(element));
  /** Values that look the same are, for the person. */
  const mixed = (key: "x" | "y" | "cx" | "cy" | "rot") => {
    const unit = key === "rot" ? "degree" : "cm";
    return frames.some((frame) => shownNumber(frame[key], unit) !== shownNumber(first![key], unit));
  };
  fields.row("位置", () => {
    fields.number("x", "位置X(cm)", first!.x, { unit: "cm", caption: "X", mixed: mixed("x") });
    fields.number("y", "位置Y(cm)", first!.y, { unit: "cm", caption: "Y", mixed: mixed("y") });
  });
  fields.row("大きさ", () => {
    for (const [key, label, caption] of [
      ["cx", "横幅(cm)", "幅"],
      ["cy", "高さ(cm)", "高"],
    ] as const)
      fields.number(key, label, first![key], { unit: "cm", min: 0.01, caption, mixed: mixed(key) });
  });
  const fixedRatio = can.some(({ keepsRatio }) => keepsRatio);
  const keepRatio = () => fixedRatio || (choices.keepRatio.get(kind) ?? kind === "image");
  const ratio = fields.check("ratio", "縦横の比を保つ", keepRatio(), { rebuildOnChange: false });
  ratio.disabled = fixedRatio;
  if (fixedRatio) ratio.closest("label")!.title = "グループの大きさは、いつも縦横の比を保ちます";
  ratio.addEventListener("change", (event) => {
    event.stopPropagation();
    choices.keepRatio.set(kind, ratio.checked);
  });
  if (can.every(({ rotate }) => rotate))
    fields.row("回転・反転", () => {
      fields.number("rot", "回転(度)", first!.rot, { unit: "degree", min: -360, max: 360, mixed: mixed("rot") });
      fields.joined(() => {
        for (const [key, label] of [
          ["flipH", "左右に反転"],
          ["flipV", "上下に反転"],
        ] as const)
          iconToggle(fields.check(key, label, first![key]), propertyIcon(doc, key), {
            mixed: frames.some((frame) => frame[key] !== first![key]),
          });
      });
    });
  fields.onChange(() => {
    const { dirty } = fields;
    const patch: Partial<Frame> = {};
    for (const key of ["x", "y", "cx", "cy", "rot"] as const) if (dirty.has(key)) patch[key] = fields.stored(key);
    for (const key of ["flipH", "flipV"] as const) if (dirty.has(key)) patch[key] = fields.checked(key);
    const keep = keepRatio();
    placed(
      (deck) =>
        elements.flatMap(({ id }) => {
          const element = locateElement(deck, id)?.element;
          if (!element) return [];
          const own = contentFrame(element);
          const next = { ...patch };
          if (keep && next.cx !== undefined && next.cy === undefined && own.cx)
            next.cy = Math.max(1, Math.round((own.cy * next.cx) / own.cx));
          else if (keep && next.cy !== undefined && next.cx === undefined && own.cy)
            next.cx = Math.max(1, Math.round((own.cx * next.cy) / own.cy));
          return setElementFrame(deck, id, next);
        }),
      "位置と寸法の変更",
    );
  });
}

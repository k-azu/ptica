import { OperationError } from "./apply.ts";
import type { Operation, SettableElementProps } from "./drawing-operations.ts";
import type { Deck, MasterLayout, Paragraph, ShapeElement, Slide, SlideElement, SlideMaster, TextBody, TextStyle } from "./drawing-view.ts";
import { copier } from "./element-copy.ts";
import { documentIds, uniqueId, walkElements } from "./element-traits.ts";
import { createFrame, createParagraph, createSlide, createTextBody, createTextBox, createTextStyle, points } from "./factory.ts";
import { sameJson } from "./snapshot.ts";
import { findSurface, isSlide, type Surface, surfaceSource } from "./surface.ts";
import { resolveThemeReferences, slideTheme } from "./theme.ts";

const clone = <T>(value: T): T => JSON.parse(JSON.stringify(value));

export function slideMasterLayout(deck: Deck, slide: Slide): MasterLayout | undefined {
  return deck.masterLayouts?.find((layout) => layout.id === slide.masterLayoutId);
}

/** Whether the layout is for a title slide: it has a place for a subtitle, as PowerPoint's type "title" has. Names do not count. */
export function isTitleLayout({ elements }: MasterLayout): boolean {
  return elements.some(({ role }) => role === "subtitle");
}

/** What a layout has to fill in: the kinds of its placeholders, without the footer, the date and the page number. */
export function layoutContent(layout: MasterLayout): string {
  const kinds = layout.elements.flatMap(({ placeholder, role }) =>
    placeholder && !["footer", "date", "slideNumber"].includes(placeholder.kind) ? [role === "subtitle" ? role : placeholder.kind] : [],
  );
  return kinds.toSorted().join();
}

/**
 * What a slide shows of its layout and master, and a layout of its master, behind its own elements. The placeholders are
 * not among them, since a slide and a layout have their own.
 */
export function masterGraphics(deck: Deck, surface: Surface): SlideElement[] {
  const source = "hideMasterGraphics" in surface && surface.hideMasterGraphics ? undefined : surfaceSource(deck, surface);
  return source ? [...masterGraphics(deck, source), ...source.elements.filter((element) => !element.placeholder)] : [];
}

export type PlaceholderKind = NonNullable<SlideElement["placeholder"]>["kind"];

export function masterPlaceholder(
  id: string,
  kind: PlaceholderKind,
  frame = kind === "slideNumber"
    ? createFrame(points(640), points(370), points(64), points(24))
    : kind === "footer"
      ? createFrame(points(240), points(370), points(240), points(24))
      : kind === "date"
        ? createFrame(points(48), points(370), points(160), points(24))
        : kind === "picture"
          ? createFrame(points(48), points(140), points(300), points(200))
          : kind === "body"
            ? createFrame(points(48), points(140), points(624), points(220))
            : createFrame(points(48), points(40), points(624), points(60)),
): ShapeElement {
  return createTextBox(
    id,
    frame,
    createTextBody([
      createParagraph([], {
        endStyle: createTextStyle({
          size: kind === "title" ? 3200 : kind === "slideNumber" || kind === "footer" || kind === "date" ? 1200 : 1800,
          fonts: {
            latin: { kind: "theme", value: kind === "title" ? "major" : "minor" },
            eastAsian: { kind: "theme", value: kind === "title" ? "major" : "minor" },
          },
        }),
      }),
    ]),
    {
      name: { title: "タイトル枠", body: "本文枠", picture: "画像枠", slideNumber: "スライド番号枠", footer: "フッター枠", date: "日付枠" }[
        kind
      ],
      role: kind === "title" ? "title" : kind === "body" ? "body" : "none",
      placeholder: { kind },
      ...(kind === "slideNumber" ? { pageNumber: { visible: true } } : {}),
    },
  );
}

/** フッターと日付の枠は文書の設定で作る。レイアウトを当てただけでは空の枠を足さない。 */
const isHeaderFooterKind = (kind: string): boolean => kind === "footer" || kind === "date";

function instance(source: SlideElement, owner: string, ids: Set<string>, definition = false): SlideElement {
  if (source.type !== "shape" || !source.placeholder)
    throw new OperationError("master-placeholder", "Define master placeholders as shapes.");
  const id = uniqueId(ids, (n) => `${owner.slice(0, 45)}.${source.id.slice(0, 55)}.${n + 1}`);
  const next = clone(source);
  // The text is the prompt, which a layout takes over from its master. A slide only shows that of its layout.
  if (next.text && !definition)
    next.text.paragraphs = next.text.paragraphs
      .slice(0, 1)
      .map((p) => ({ ...p, endStyle: p.inlines[0]?.style ?? p.endStyle, inlines: [] }));
  return { ...next, id, placeholder: { kind: source.placeholder.kind, sourceId: source.id } };
}

/** Takes a value over from the source, also that the source has none. */
function take<T extends object, K extends keyof T>(to: T, source: Pick<T, K>, key: K): void {
  if (source[key] === undefined) Reflect.deleteProperty(to, key);
  else to[key] = source[key];
}

function syncStyle(actual: TextStyle, old: TextStyle, source: TextStyle, reset: boolean): TextStyle {
  const out = { ...actual };
  for (const key of ["kerning", "caps"] as const) if (reset || sameJson(actual[key], old[key])) take(out, source, key);
  for (const key of Object.keys(source) as (keyof TextStyle)[]) {
    if (reset || sameJson(actual[key], old[key])) Object.assign(out, { [key]: source[key] });
  }
  return out;
}

const words = ({ inlines }: Paragraph) => inlines.map((inline) => (inline.type === "text" ? inline.text : inline.type));

function syncText(actual: TextBody, old: TextBody, source: TextBody, reset: boolean, definition: boolean): TextBody {
  const out = { ...actual };
  for (const key of ["anchor", "wrap", "insets", "autofit", "paragraphSpacingAtEdges", "vertical"] as const)
    if (reset || sameJson(actual[key], old[key])) take(out, source, key);
  out.paragraphs = actual.paragraphs.map((p) => {
    const op = old.paragraphs.find((q) => q.level === p.level) ?? old.paragraphs[0]!,
      sp = source.paragraphs.find((q) => q.level === p.level) ?? source.paragraphs[0]!;
    const os = op.inlines[0]?.style ?? op.endStyle,
      ss = sp.inlines[0]?.style ?? sp.endStyle;
    const next = { ...p };
    for (const key of [
      "align",
      "level",
      "marginLeft",
      "indent",
      "lineSpacing",
      "spaceBefore",
      "spaceAfter",
      "bullet",
      "tabs",
      "defaultTabSize",
      "latinLineBreak",
    ] as const)
      if (reset || sameJson(p[key], op[key])) take(next, sp, key);
    next.endStyle = syncStyle(p.endStyle, os, ss, reset);
    // A layout has the prompt of its master until it gets one of its own.
    const prompted = definition && p.level === op.level && !sameJson(words(op), words(sp)) && sameJson(words(p), words(op));
    next.inlines = prompted
      ? sp.inlines.map((run) => ({ ...run, style: next.endStyle }))
      : p.inlines.map((run) => ({ ...run, style: syncStyle(run.style, os, ss, reset) }));
    return next;
  });
  if (definition)
    for (const p of source.paragraphs)
      if (!old.paragraphs.some((q) => q.level === p.level) && !out.paragraphs.some((q) => q.level === p.level))
        out.paragraphs.push(clone(p));
  return sameJson(out, actual) ? actual : out;
}

function synchronized(actual: SlideElement, old: SlideElement, source: SlideElement, reset = false, definition = false): SlideElement {
  const out = { ...actual };
  if (
    (out.type === "shape" || out.type === "image") &&
    (old.type === "shape" || old.type === "image") &&
    (source.type === "shape" || source.type === "image") &&
    (reset || sameJson(out.shadow, old.shadow))
  ) {
    if (source.shadow) out.shadow = clone(source.shadow);
    else delete out.shadow;
  }
  for (const key of ["frame", "line", "fill", "pageNumber"] as const) {
    if (
      key in source &&
      key in actual &&
      (reset || sameJson((actual as unknown as Record<string, unknown>)[key], (old as unknown as Record<string, unknown>)[key]))
    )
      Object.assign(out, { [key]: (source as unknown as Record<string, unknown>)[key] });
  }
  if (
    actual.type === "shape" &&
    old.type === "shape" &&
    source.type === "shape" &&
    actual.text &&
    old.text &&
    source.text &&
    out.type === "shape"
  )
    out.text = syncText(actual.text, old.text, source.text, reset, definition);
  return sameJson(actual, out) ? actual : out;
}

export function upsertSlideMaster(deck: Deck, master: SlideMaster): Operation[] {
  const current = deck.masters ?? [];
  return [
    {
      type: "setDeckProps",
      props: {
        masters: current.some((m) => m.id === master.id) ? current.map((m) => (m.id === master.id ? master : m)) : [...current, master],
      },
    },
  ];
}

export function upsertMasterLayout(deck: Deck, layout: MasterLayout): Operation[] {
  if (!deck.masters?.some((m) => m.id === layout.masterId)) throw new OperationError("not-found", "Master not found.");
  const current = deck.masterLayouts ?? [];
  return [
    {
      type: "setDeckProps",
      props: {
        masterLayouts: current.some((m) => m.id === layout.id)
          ? current.map((m) => (m.id === layout.id ? layout : m))
          : [...current, layout],
      },
    },
  ];
}

export function createMasterLayout(deck: Deck, masterId: string, id: string, name: string): Operation[] {
  const master = deck.masters?.find((m) => m.id === masterId);
  if (!master) throw new OperationError("not-found", "Master not found.");
  const ids = documentIds(deck);
  return upsertMasterLayout(deck, {
    id,
    name,
    masterId,
    background: clone(master.background),
    elements: master.elements.filter((el) => el.placeholder).map((el) => instance(el, id, ids, true)),
  });
}

/**
 * A body placeholder with a paragraph for each list level from 0 to `last`, which holds the format of the level. The new
 * ones are empty.
 */
export function withBodyLevels(element: ShapeElement, last = 8): ShapeElement {
  if (element.placeholder?.kind !== "body" || !element.text) return element;
  const first = element.text.paragraphs[0]!;
  const paragraphs = [...element.text.paragraphs];
  for (let level = 0; level <= last; level++)
    if (!paragraphs.some((p) => p.level === level))
      paragraphs.push({ ...clone(first), level, marginLeft: first.marginLeft + points(18 * level), inlines: [] });
  return paragraphs.length === element.text.paragraphs.length ? element : { ...element, text: { ...element.text, paragraphs } };
}

/**
 * Adds a placeholder to a layout or master, in its usual place. On a layout it follows the one of its kind on the master.
 * On a master, the placeholders of its kind that follow nothing yet follow it, with the format that they have.
 */
export function addPlaceholder(deck: Deck, surfaceId: string, id: string, kind: PlaceholderKind): Operation[] {
  const surface = findSurface(deck, surfaceId);
  if (!surface || isSlide(surface)) throw new OperationError("not-found", "Layout or master not found.");
  const source = surfaceSource(deck, surface)?.elements.find(({ placeholder }) => placeholder?.kind === kind);
  const standard = masterPlaceholder(id, kind);
  const { cx, cy } = deck.slideSize;
  const [sx, sy] = [cx / points(720), cy / points(405)];
  const frame = {
    ...standard.frame,
    x: Math.round(standard.frame.x * sx),
    y: Math.round(standard.frame.y * sy),
    cx: Math.round(standard.frame.cx * sx),
    cy: Math.round(standard.frame.cy * sy),
  };
  while (surface.elements.some((el) => el.frame.x === frame.x && el.frame.y === frame.y)) {
    frame.x += points(12);
    frame.y += points(12);
  }
  const element = { ...(source ? { ...instance(source, surfaceId, new Set(), true), id } : withBodyLevels(standard)), frame };
  const followers =
    "masterId" in surface || !["title", "body"].includes(kind)
      ? []
      : (deck.masterLayouts ?? [])
          .filter(({ masterId }) => masterId === surfaceId)
          .flatMap(({ elements }) => elements.filter(({ placeholder }) => placeholder?.kind === kind && !placeholder.sourceId));
  return [
    { type: "insertElement", slideId: surfaceId, parentId: null, index: surface.elements.length, element },
    ...followers.map((el): Operation => ({ type: "setElementProps", elementId: el.id, props: { placeholder: { kind, sourceId: id } } })),
  ];
}

/** 既存文書のマスター編集を開始するときに使う。配置・個別書式は保持し、保存は利用側が確定する。 */
export function prepareMasterStyles(deck: Deck): Operation[] {
  const ids = documentIds(deck);
  const levels = (element: SlideElement) => (element.type === "shape" ? withBodyLevels(element) : element);
  const make = (master: SlideMaster, kind: "title" | "body") => {
    const base = `${master.id.slice(0, 70)}.${kind}`;
    return masterPlaceholder(
      uniqueId(ids, (n) => (n ? `${base}.${n}` : base)),
      kind,
    );
  };
  const masters = (deck.masters ?? []).map((master) => {
    const elements = [...master.elements];
    for (const kind of ["title", "body"] as const)
      if (!elements.some((el) => el.placeholder?.kind === kind)) elements.push(make(master, kind));
    return { ...master, elements: elements.map(levels) };
  });
  const masterLayouts = (deck.masterLayouts ?? []).map((layout) => {
    const master = masters.find((m) => m.id === layout.masterId);
    return {
      ...layout,
      elements: layout.elements.map((el) => {
        if (!el.placeholder || el.placeholder.sourceId) return el;
        const source = master?.elements.find((s) => s.placeholder?.kind === el.placeholder!.kind);
        if (!source || !["title", "body"].includes(el.placeholder.kind)) return el;
        return { ...levels(el), placeholder: { ...el.placeholder, sourceId: source.id } };
      }),
    };
  });
  return sameJson(masters, deck.masters ?? []) && sameJson(masterLayouts, deck.masterLayouts ?? [])
    ? []
    : [{ type: "setDeckProps", props: { masters, masterLayouts } }];
}

/** 標準構成も通常の原本として保存し、その後の編集・適用に専用経路を持たせない。 */
export function addStandardMaster(deck: Deck, id: string, name = "標準マスター"): Operation[] {
  const ids = documentIds(deck);
  if (ids.has(id)) throw new OperationError("duplicate-id", "Duplicate master ID.");
  ids.add(id);
  const unique = (base: string) => uniqueId(ids, (n) => (n ? `${base.slice(0, 90)}.${n}` : base.slice(0, 90)));
  const frame = (x: number, y: number, w: number, h: number) =>
    createFrame(
      Math.round(deck.slideSize.cx * x),
      Math.round(deck.slideSize.cy * y),
      Math.round(deck.slideSize.cx * w),
      Math.round(deck.slideSize.cy * h),
    );
  const slot = (kind: "title" | "body" | "picture", x: number, y: number, w: number, h: number) => {
    const element = masterPlaceholder(unique(`${id}.${kind}`), kind, frame(x, y, w, h));
    if (kind === "title" && element.text) element.text.anchor = "middle";
    return element;
  };
  const parentTitle = slot("title", 0.06, 0.06, 0.88, 0.16);
  const parentBody = withBodyLevels(slot("body", 0.06, 0.27, 0.88, 0.65));
  const title = () => slot("title", 0.06, 0.06, 0.88, 0.16);
  const background = createSlide("blank").background;
  const layouts: MasterLayout[] = [
    { name: "タイトルと本文", elements: [title(), slot("body", 0.06, 0.27, 0.88, 0.65)] },
    { name: "左右比較", elements: [title(), slot("body", 0.06, 0.27, 0.41, 0.65), slot("body", 0.53, 0.27, 0.41, 0.65)] },
    { name: "画像と説明", elements: [title(), slot("picture", 0.06, 0.27, 0.53, 0.65), slot("body", 0.64, 0.27, 0.3, 0.65)] },
    { name: "セクション見出し", elements: [slot("title", 0.08, 0.35, 0.84, 0.2), slot("body", 0.08, 0.6, 0.84, 0.2)] },
    { name: "タイトルのみ", elements: [title()] },
    { name: "白紙", elements: [] },
  ].map((layout, i) => ({
    ...layout,
    id: unique(`${id}.layout${i + 1}`),
    masterId: id,
    background,
    elements: layout.elements.map((el) => {
      const parent = el.placeholder?.kind === "title" ? parentTitle : el.placeholder?.kind === "body" ? parentBody : undefined;
      return parent ? { ...withBodyLevels(el), placeholder: { ...el.placeholder!, sourceId: parent.id } } : el;
    }),
  }));
  return [
    {
      type: "setDeckProps",
      props: {
        masters: [...(deck.masters ?? []), { id, name, theme: clone(deck.theme), background, elements: [parentTitle, parentBody] }],
        masterLayouts: [...(deck.masterLayouts ?? []), ...layouts],
        ...(!deck.defaultMasterLayoutId ? { defaultMasterLayoutId: layouts[0]!.id } : {}),
      },
    },
  ];
}

export function deleteMasterLayout(deck: Deck, id: string): Operation[] {
  if (deck.defaultMasterLayoutId === id)
    throw new OperationError("default-layout", "Choose a different default layout before deleting this layout.");
  if (deck.slides.some((s) => s.masterLayoutId === id))
    throw new OperationError("master-in-use", "Assign a different layout to slides using this layout before deleting it.");
  return [
    {
      type: "setDeckProps",
      props: {
        masterLayouts: (deck.masterLayouts ?? []).filter((l) => l.id !== id),
      },
    },
  ];
}

/** 既定値は文書に保存し、既存スライドのレイアウトは変更しない。 */
export function setDefaultMasterLayout(deck: Deck, id: string): Operation[] {
  if (!deck.masterLayouts?.some((layout) => layout.id === id)) throw new OperationError("not-found", "Default layout not found.");
  return [{ type: "setDeckProps", props: { defaultMasterLayoutId: id } }];
}

export function deleteSlideMaster(deck: Deck, id: string): Operation[] {
  const layouts = new Set(deck.masterLayouts?.filter((l) => l.masterId === id).map((l) => l.id));
  if (deck.defaultMasterLayoutId && layouts.has(deck.defaultMasterLayoutId))
    throw new OperationError("default-layout", "Choose a default layout belonging to another master before deleting this master.");
  if (deck.slides.some((s) => s.masterLayoutId && layouts.has(s.masterLayoutId)))
    throw new OperationError("master-in-use", "Assign a layout from another master to slides using this master before deleting it.");
  return [
    {
      type: "setDeckProps",
      props: {
        masters: (deck.masters ?? []).filter((m) => m.id !== id),
        ...(layouts.size ? { masterLayouts: deck.masterLayouts!.filter((l) => !layouts.has(l.id)) } : {}),
      },
    },
  ];
}

export function applyMasterLayout(deck: Deck, slideId: string, layoutId: string): Operation[] {
  const slide = deck.slides.find((s) => s.id === slideId),
    layout = deck.masterLayouts?.find((l) => l.id === layoutId);
  if (!slide || !layout) throw new OperationError("not-found", "Slide or layout not found.");
  const ids = documentIds(deck),
    used = new Set<string>();
  const operations: Operation[] = [{ type: "setSlideProps", slideId, props: { masterLayoutId: layoutId, background: layout.background } }];
  for (const source of layout.elements.filter((el) => el.placeholder)) {
    const kind = source.placeholder!.kind;
    const actual = slide.elements.find(
      (el) =>
        !used.has(el.id) &&
        (el.placeholder?.sourceId === source.id ||
          el.placeholder?.kind === source.placeholder!.kind ||
          (source.placeholder!.kind === "slideNumber" && el.type === "shape" && el.pageNumber)),
    );
    if (actual) {
      used.add(actual.id);
      const next = synchronized(actual, source, source, true);
      operations.push({
        type: "setElementProps",
        elementId: actual.id,
        props: { ...elementPatch(actual, next), placeholder: { kind: source.placeholder!.kind, sourceId: source.id } },
      });
    } else if (!isHeaderFooterKind(kind))
      operations.push({
        type: "insertElement",
        slideId,
        parentId: null,
        index: slide.elements.length + operations.length,
        element: instance(source, slideId, ids),
      });
  }
  for (const el of slide.elements)
    if (el.placeholder && !used.has(el.id))
      operations.push({
        type: "setElementProps",
        elementId: el.id,
        props: { placeholder: isHeaderFooterKind(el.placeholder.kind) ? { kind: el.placeholder.kind } : null },
      });
  return operations;
}

export function resetMasterLayout(deck: Deck, slideId: string): Operation[] {
  const id = deck.slides.find((s) => s.id === slideId)?.masterLayoutId;
  if (!id) throw new OperationError("not-found", "The slide has no layout.");
  return applyMasterLayout(deck, slideId, id);
}

function elementPatch(before: SlideElement, after: SlideElement): SettableElementProps {
  const removed = Object.keys(before).filter((key) => !(key in after));
  return Object.fromEntries([
    ...removed.map((key) => [key, null]),
    ...Object.keys(after)
      .filter(
        (key) =>
          key !== "id" &&
          key !== "type" &&
          !sameJson((before as unknown as Record<string, unknown>)[key], (after as unknown as Record<string, unknown>)[key]),
      )
      .map((key) => [key, (after as unknown as Record<string, unknown>)[key]]),
  ]) as SettableElementProps;
}

/**
 * A placeholder whose source became another kind. It follows when nothing in it is lost by that. Otherwise it becomes an
 * element like any other, so that what a person wrote or put into it stays.
 */
function followKind(element: SlideElement, { role, placeholder, ...source }: SlideElement): SlideElement {
  const { placeholder: _, ...plain } = element;
  if (element.type !== "shape" || source.type !== "shape") return plain;
  // The document fills in the text of a page number itself.
  const { pageNumber, dateField: __, ...shape } = element;
  if (pageNumber && shape.text) shape.text = { ...shape.text, paragraphs: shape.text.paragraphs.map((p) => ({ ...p, inlines: [] })) };
  const isText = (kind = "") => kind === "title" || kind === "body";
  const written = shape.text?.paragraphs.some(({ inlines }) => inlines.length);
  if (written && !(isText(placeholder?.kind) && isText(element.placeholder?.kind))) return plain;
  return {
    ...shape,
    role,
    placeholder: { kind: placeholder!.kind, sourceId: source.id },
    ...(source.pageNumber && { pageNumber: source.pageNumber }),
  };
}

/** Turns a change of masters and layouts into changes of what follows them. What a person changed or deleted there stays. */
export function masterLayoutOperations(before: Deck, after: Deck): Operation[] {
  if (before.masters === after.masters && before.masterLayouts === after.masterLayouts) return [];
  let working = after;
  const operations: Operation[] = [],
    ids = documentIds(after);
  const update = (
    elements: SlideElement[],
    oldSource: SlideElement[],
    newSource: SlideElement[],
    owner: string,
    definition = false,
  ): SlideElement[] => {
    const result = elements.map((el) => {
      if (!el.placeholder?.sourceId) return el;
      const old = oldSource.find((s) => s.id === el.placeholder!.sourceId),
        source = newSource.find((s) => s.id === el.placeholder!.sourceId);
      if (!source?.placeholder) return { ...el, placeholder: { kind: el.placeholder.kind } };
      const own = source.placeholder.kind === el.placeholder.kind ? el : followKind(el, source);
      return old && own.placeholder ? synchronized(own, old, source, false, definition) : own;
    });
    for (const source of definition ? [] : newSource)
      if (
        source.placeholder &&
        !isHeaderFooterKind(source.placeholder.kind) &&
        !oldSource.some((s) => s.id === source.id) &&
        !result.some((el) => el.placeholder?.sourceId === source.id)
      )
        result.push(instance(source, owner, ids, definition));
    return result;
  };
  if (before.masters !== after.masters && after.masterLayouts) {
    const layouts = after.masterLayouts.map((layout) => {
      const old = before.masters?.find((m) => m.id === layout.masterId),
        source = after.masters?.find((m) => m.id === layout.masterId);
      if (!old || !source || old === source) return layout;
      const next = {
        ...layout,
        background: sameJson(layout.background, old.background) ? source.background : layout.background,
        elements: update(layout.elements, old.elements, source.elements, layout.id, true),
      };
      return sameJson(next, layout) ? layout : next;
    });
    if (layouts.some((l, i) => l !== after.masterLayouts![i])) {
      operations.push({ type: "setDeckProps", props: { masterLayouts: layouts } });
      working = { ...after, masterLayouts: layouts };
    }
  }
  for (const slide of working.slides) {
    const old = before.masterLayouts?.find((l) => l.id === slide.masterLayoutId),
      source = slideMasterLayout(working, slide);
    if (!old || !source || sameJson(old, source)) continue;
    if (sameJson(slide.background, old.background) && !sameJson(old.background, source.background))
      operations.push({ type: "setSlideProps", slideId: slide.id, props: { background: source.background } });
    const result = update(slide.elements, old.elements, source.elements, slide.id);
    for (const [index, el] of result.entries()) {
      const previous = slide.elements.find((s) => s.id === el.id);
      if (!previous) operations.push({ type: "insertElement", slideId: slide.id, parentId: null, index, element: el });
      else if (el !== previous) {
        const props = elementPatch(previous, el);
        if (el.placeholder && !el.placeholder.sourceId) props.placeholder = null;
        operations.push({ type: "setElementProps", elementId: el.id, props, preserveLayout: true });
      }
    }
  }
  return operations;
}

/**
 * A slide of one layout on another one. What the person changed of its placeholders stays, and the rest follows the new
 * layout. A placeholder that has no counterpart there becomes an element like any other, or goes when it is empty.
 */
export function moveToLayout(slide: Slide, from: MasterLayout, to: MasterLayout | undefined): Slide {
  const taken = new Set<SlideElement>();
  const counterpart = (old: SlideElement) => {
    const alike = ({ elements }: MasterLayout) => elements.filter((el) => el.placeholder?.kind === old.placeholder!.kind);
    const equal = (layout: MasterLayout) => alike(layout).filter((el) => el.role === old.role);
    const candidates = to ? [equal(to)[equal(from).indexOf(old)], ...equal(to), ...alike(to)] : [];
    const found = candidates.find((el) => el && !taken.has(el));
    if (found) taken.add(found);
    return found;
  };
  const elements = slide.elements.flatMap((el): SlideElement[] => {
    if (!el.placeholder?.sourceId) return [el];
    const { kind, sourceId } = el.placeholder;
    const old = from.elements.find((source) => source.id === sourceId);
    const source = old && counterpart(old);
    if (source) return [{ ...synchronized(el, old, source), placeholder: { kind, sourceId: source.id } }];
    if (isHeaderFooterKind(kind)) return [{ ...el, placeholder: { kind } }];
    if (el.type === "shape" && !el.pageNumber && el.text?.paragraphs.every((paragraph) => !paragraph.inlines.length)) return [];
    const { placeholder: _, ...rest } = el;
    return [rest];
  });
  const { masterLayoutId: _, ...rest } = slide;
  return {
    ...rest,
    ...(to && { masterLayoutId: to.id }),
    background: to && sameJson(slide.background, from.background) ? to.background : slide.background,
    elements,
  };
}

/** 原本への参照を解除し、現在の共通図形を編集可能な通常要素として複製する。 */
export function detachMasterLayout(deck: Deck, slideId: string): Operation[] {
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) throw new OperationError("not-found", "Slide not found.");
  const theme = slideTheme(deck, slide);
  const materialize = <T>(value: T): T => (sameJson(theme, deck.theme) ? value : resolveThemeReferences(value, theme));
  const copy = copier(deck),
    graphics = copy.reconnect(masterGraphics(deck, slide).map((el) => materialize(copy.element(el))));
  const detached: Operation[] = [];
  walkElements(slide.elements, (el) => {
    if (el.type === "group") return;
    const props = elementPatch(el, materialize(el));
    if (el.placeholder) props.placeholder = null;
    if (Object.keys(props).length) detached.push({ type: "setElementProps", elementId: el.id, props, preserveLayout: true });
  });
  return [
    {
      type: "setSlideProps",
      slideId,
      props: { masterLayoutId: null, hideMasterGraphics: null, background: materialize(slide.background) },
    },
    ...detached,
    ...graphics.map((element, index): Operation => ({ type: "insertElement", slideId, parentId: null, index, element })),
  ];
}

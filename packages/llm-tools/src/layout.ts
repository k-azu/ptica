import {
  createFrame,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  createTextStyle,
  type Deck,
  type ExtensionRegistry,
  type FlowLayout,
  Id,
  type ImageAsset,
  JsonValue,
  Line,
  type Operation,
  OperationError,
  points,
  type SlideElement,
  type TextMeasurer,
} from "@ptica/core/app-api";
import { imagePlacement, reflowSlide, resolveFlowLayout, shapeTextRect } from "@ptica/core/engine";
import { ShapeElement, type TextBody } from "@ptica/core/schema";
import { type Static, Type } from "typebox";
import Value from "typebox/value";
import {
  appearanceProps,
  ContentColor,
  ContentFont,
  contentColor,
  contentFonts,
  paragraphProps,
  textPlacement,
  textPlacementProps,
} from "./content-format.ts";
import { type FitText, fitText } from "./fit-text.ts";
import { cropPlacement, ImageCropInput } from "./image-crop.ts";
import { Rotation } from "./unit-format.ts";
import { type UpdateLayout, updateLayout } from "./update-layout.ts";

const object = <T extends Record<string, import("typebox").TSchema>>(properties: T) =>
  Type.Object(properties, { additionalProperties: false });
const pt = Type.Number({ minimum: 0, maximum: 100000, description: "pt" });
const length = Type.Number({ minimum: 0.01, maximum: 100000, description: "pt" });
const position = Type.Number({
  minimum: -100000,
  maximum: 100000,
  description:
    "Coordinates in points, relative to the parent in composeSlide absolute layouts or the slide origin in addContent and updateContent",
});
const dimensions = { x: Type.Optional(position), y: Type.Optional(position), width: Type.Optional(length), height: Type.Optional(length) };
const appearance = {
  fill: Type.Optional(Type.Union([ContentColor, Type.Null()])),
  line: Type.Optional(
    Type.Union([
      object({ color: Type.Optional(ContentColor), width: Type.Optional(pt), dash: Type.Optional(Line.anyOf[1].properties.dash) }),
      Type.Null(),
    ]),
  ),
};
const textStyle = {
  ...textPlacement,
  wrap: Type.Optional(
    Type.Boolean({
      description:
        "Text wrapping (default true). With resizeShape, wrapped text grows in height. Unwrapped text grows in width and height.",
    }),
  ),
  autofit: Type.Optional(
    Type.Union([Type.Literal("resizeShape"), Type.Literal("shrinkText"), Type.Literal("none")], {
      description:
        "addContent defaults to resizeShape when height is omitted, otherwise none. composeSlide layout constraints take precedence.",
    }),
  ),
  lineSpacing: Type.Optional(
    Type.Number({
      exclusiveMinimum: 0,
      maximum: 100000,
      description:
        "Fixed line spacing in points. A value of 1.5 means 1.5 points. Use 30 for 30-point spacing with a 25-point font. Omit for standard 100% spacing on creation or to retain spacing on edit.",
    }),
  ),
  spaceBefore: Type.Optional(pt),
  spaceAfter: Type.Optional(pt),
  style: Type.Optional(Type.Union([Type.Literal("title"), Type.Literal("body"), Type.Literal("caption")])),
  fontSize: Type.Optional(
    Type.Number({
      minimum: 1,
      maximum: 4000,
      description: "Font size in points. Defaults are 32 for title, 20 for body, and 14 for caption.",
    }),
  ),
  fontFamily: Type.Optional(ContentFont),
  bold: Type.Optional(Type.Boolean()),
  color: Type.Optional(ContentColor),
  align: Type.Optional(Type.Union([Type.Literal("left"), Type.Literal("center"), Type.Literal("right")])),
};
const ShapeParagraph = object({
  text: Type.String({ pattern: "^[^\\r\\n]*$", description: "Text of one paragraph. Append array entries for additional paragraphs." }),
  fontSize: textStyle.fontSize,
  bold: textStyle.bold,
  color: textStyle.color,
});
/**
 * LLMが書くSVGに使える要素。静的な図形・文字・塗りの定義に限る。ホストの安全化もこの一覧を使い、
 * 説明・事前検査・安全化で使える範囲を揃える（影やぼかしのfilter、画像、アニメーションは使えない）。
 */
export const SVG_ELEMENTS: readonly string[] = [
  "svg",
  "g",
  "defs",
  "symbol",
  "use",
  "path",
  "rect",
  "circle",
  "ellipse",
  "line",
  "polyline",
  "polygon",
  "text",
  "tspan",
  "textPath",
  "title",
  "desc",
  "linearGradient",
  "radialGradient",
  "stop",
  "clipPath",
  "mask",
  "marker",
  "pattern",
  "style",
];

const CustomContent = object({
  type: Type.Literal("custom"),
  id: Id,
  extension: Type.String({ description: "ID of a creatable extension listed in get_edit_schema under creatable" }),
  input: Type.Optional(JsonValue),
  ...dimensions,
});
export const Content = Type.Union([
  object({ type: Type.Literal("text"), id: Id, text: Type.String(), ...dimensions, ...textStyle, ...appearance }),
  object({
    type: Type.Literal("shape"),
    id: Id,
    geometry: ShapeElement.properties.geometry,
    text: Type.Optional(
      Type.String({
        description:
          "Text inside the shape. Defaults to centered horizontally and vertically, white on dark fills or black on light fills. Newlines separate paragraphs.",
      }),
    ),
    paragraphs: Type.Optional(
      Type.Array(ShapeParagraph, {
        minItems: 1,
        maxItems: 100,
        description:
          "Set size, weight, and color per paragraph within the shape. Use in place of text. Omitted styles inherit from the shape.",
      }),
    ),
    ...dimensions,
    ...textStyle,
    ...appearance,
  }),
  object({
    type: Type.Literal("image"),
    id: Id,
    assetId: Type.Optional({ ...Id, description: "Registered image ID. Supply either this or path." }),
    vectorAssetId: Type.Optional({ ...Id, description: "ID of the original SVG corresponding to the fallback image" }),
    path: Type.Optional(
      Type.String({
        minLength: 1,
        maxLength: 1024,
        description: "Workspace image path (PNG/JPEG/GIF/SVG). Supported hosts import it as part of the proposal.",
      }),
    ),
    ...dimensions,
    crop: Type.Optional(ImageCropInput),
    mode: Type.Optional(
      Type.Union([Type.Literal("contain"), Type.Literal("cover")], {
        description: "Fit when crop is omitted. contain fits the full image (default). cover center-crops to fill the frame.",
      }),
    ),
  }),
  object({
    type: Type.Literal("svg"),
    id: Id,
    svg: Type.String({
      minLength: 1,
      maxLength: 200000,
      description: `Self-contained static SVG for diagrams and icons, starting with <svg xmlns="http://www.w3.org/2000/svg">. Supported elements: ${SVG_ELEMENTS.join(", ")}. Filters, images, animation, external references, and event handlers are unsupported. Use native text for prose and numbers.`,
    }),
    alt: Type.Optional(Type.String({ maxLength: 1000, description: "Alternative text" })),
    ...dimensions,
  }),
  CustomContent,
]);
export type Content = Static<typeof Content>;
export const LayoutNode = Type.Cyclic(
  {
    LayoutNode: Type.Union([
      Content,
      object({
        type: Type.Union([Type.Literal("rows"), Type.Literal("columns"), Type.Literal("grid"), Type.Literal("absolute")]),
        ...dimensions,
        gap: Type.Optional(pt),
        padding: Type.Optional({
          ...pt,
          description:
            "Padding in points. Defaults to 48 at the root and 0 in nested containers. For absolute slide coordinates set root padding:0.",
        }),
        widths: Type.Optional(
          Type.Array(Type.Number({ exclusiveMinimum: 0, maximum: 10000 }), {
            minItems: 1,
            maxItems: 100,
            description: "Relative column widths, e.g. [2,1]",
          }),
        ),
        columns: Type.Optional(Type.Integer({ minimum: 1, maximum: 100, description: "Number of grid columns. Default 2." })),
        children: Type.Array(Type.Ref("LayoutNode"), { minItems: 1, maxItems: 100 }),
      }),
    ]),
  },
  "LayoutNode",
);
export type LayoutNode = Static<typeof LayoutNode>;
export const ComposeSlide = Type.Object(
  {
    type: Type.Literal("composeSlide"),
    id: Type.Optional({ ...Id, description: "ID of a new slide. Use slideId for an existing slide." }),
    slideId: Type.Optional({ ...Id, description: "ID of the existing slide to populate" }),
    withinPlaceholder: Type.Optional({
      ...Id,
      description:
        "On an existing slide, place this layout inside the current frame of an empty placeholder. Use its element ID or a unique kind such as body. The frame is captured at composition. Use updateLayout path [0] to revise the body container.",
    }),
    layout: LayoutNode,
    index: Type.Optional(Type.Integer({ minimum: 0, description: "Insertion position for a new slide. Requires id." })),
  },
  {
    additionalProperties: false,
    description:
      "Arrange structured content on a new slide, a blank slide, or inside an existing template placeholder. Supply exactly one of id and slideId.",
  },
);
export type ComposeSlide = Static<typeof ComposeSlide>;
export const AddContent = object({ type: Type.Literal("addContent"), slideId: Id, content: Content });
export function addCustomContentSchema(extension: string, creation: { schema: import("typebox").TSchema; aspectRatio?: number }) {
  return object({
    ...AddContent.properties,
    content: object({
      ...CustomContent.properties,
      extension: Type.Literal(extension),
      input: Value.Check(creation.schema, {}) ? Type.Optional(creation.schema) : creation.schema,
      width: length,
      height: creation.aspectRatio === undefined ? length : dimensions.height,
    }),
  });
}
export const ReflowSlide = object({ type: Type.Literal("reflowSlide"), slideId: Id });
export const UpdateContent = object({
  type: Type.Literal("updateContent"),
  elementId: Id,
  text: Type.Optional(Type.String()),
  ...dimensions,
  rotation: Type.Optional(Rotation),
  crop: Type.Optional({
    ...ImageCropInput,
    description:
      "Set the visible region in original image pixels. Fit it proportionally in the given frame in points, defaulting to the current frame.",
  }),
  ...textStyle,
  ...appearance,
});
export type LayoutCommand = ComposeSlide | Static<typeof AddContent> | Static<typeof ReflowSlide> | UpdateLayout | FitText;

/** 通常の要素と整数EMUへ解決し、再配置に使う制約を文書に保存する。 */
/** extensions は独自要素（type: "custom"）を作るときに使う。省くと独自要素を含む配置を拒否する。 */
/**
 * SVGの原本と代替画像（PPTXのsvgBlipの代わりに入るPNG）をホストに登録させる。安全化・寸法の取得・
 * ラスタ化はDOMを持つホストの役割で、Coreとllm-toolsは参照するアセットだけを受け取る。
 */
export type SvgPreparer = (svg: string, elementId: string) => { vector: ImageAsset; raster: ImageAsset };

/** DOMなしでも分かる危険な記述を先に拒否する。厳密な安全化はホストのSvgPreparerで行う。 */
function svgProblem(svg: string): string | undefined {
  if (!/^\s*(<\?xml[^>]*>\s*)?<svg[\s>]/iu.test(svg)) return "Supply SVG markup starting with <svg>.";
  if (/<script|<foreignObject|\son[a-z]+\s*=|javascript:/iu.test(svg))
    return "SVG cannot contain script, foreignObject, or event attributes.";
  // ホストの安全化で拒否される要素を先に知らせる（名前空間の接頭辞は外して比べる）。
  const unsupported = [...svg.matchAll(/<([A-Za-z][\w.:-]*)/gu)]
    .map((m) => m[1]!.replace(/^.*:/u, ""))
    .filter((name, i, all) => !SVG_ELEMENTS.includes(name) && all.indexOf(name) === i);
  if (unsupported.length) return `Unsupported SVG elements: ${unsupported.join(", ")}. Supported elements: ${SVG_ELEMENTS.join(", ")}.`;
  if (/(?:href|src)\s*=\s*["']\s*(?!#)/iu.test(svg)) return "Only local #id references are supported in SVG.";
  const withoutLocalUrls = svg.replace(/url\(\s*(["']?)#[\w.:-]+\1\s*\)/giu, "");
  if (/@import|url\(/iu.test(withoutLocalUrls)) return "SVG styles cannot reference external resources.";
  return undefined;
}

/** PowerPointの図形の既定の内側余白（左右7.2pt・上下3.6pt）。 */
const SHAPE_INSETS = { left: 91440, right: 91440, top: 45720, bottom: 45720 };
type TextNode = ParagraphLike & {
  verticalAlign?: TextBody["anchor"];
  insets?: Partial<Record<keyof TextBody["insets"], number>>;
  wrap?: boolean;
  paragraphs?: Static<typeof ShapeParagraph>[];
};
type ParagraphLike = { align?: "left" | "center" | "right"; lineSpacing?: number; spaceBefore?: number; spaceAfter?: number };
function contentTextBody(
  node: TextNode,
  text: string | undefined,
  style: ReturnType<typeof createTextStyle>,
  insets: TextBody["insets"],
  options: { autofit: "resizeShape" | "shrinkText" | "none" },
): TextBody {
  if (text !== undefined && node.paragraphs)
    throw new OperationError("invalid-layout", "Specify either text or paragraphs for shape text.");
  const lines =
    node.paragraphs ??
    (text ?? "")
      .replace(/\r\n?/gu, "\n")
      .split("\n")
      .map((text): Static<typeof ShapeParagraph> => ({ text }));
  return createTextBody(
    lines.map((line) => {
      const runStyle = {
        ...style,
        ...(line.fontSize !== undefined ? { size: Math.round(line.fontSize * 100) } : {}),
        ...(line.bold !== undefined ? { bold: line.bold } : {}),
        ...(line.color !== undefined ? { color: contentColor(line.color) } : {}),
      };
      return createParagraph(line.text ? [createTextRun(line.text, runStyle)] : [], { endStyle: runStyle, ...paragraphProps(node) });
    }),
    { insets, ...textPlacementProps(node, insets), wrap: node.wrap ?? true, autofit: { kind: options.autofit } },
  );
}
/** 塗りが濃いか。既定の塗り（accent1）とテーマのaccent・dkは濃いとみなし、RGBは明度で決める。 */
function darkFill(deck: Deck, fill: { kind: string; color?: { kind: string; value: string } } | undefined): boolean {
  if (fill === undefined) return true;
  if (fill.kind !== "solid" || !fill.color) return false;
  const color = fill.color;
  const hex =
    color.kind === "rgb" ? color.value : color.kind === "theme" ? (deck.theme.colors as Record<string, string>)[color.value] : undefined;
  if (!hex) return true;
  const [r, g, b] = [0, 2, 4].map((i) => Number.parseInt(hex.slice(i, i + 2), 16));
  return 0.299 * r! + 0.587 * g! + 0.114 * b! < 150;
}

export function expandLayout(
  deck: Deck,
  command: LayoutCommand,
  measure?: TextMeasurer,
  extensions?: ExtensionRegistry,
  model?: import("@ptica/core/validation").ModelValidation,
  prepareSvg?: SvgPreparer,
): Operation[] {
  if (command.type === "updateLayout") return updateLayout(deck, command, measure, model);
  if (command.type === "fitText") return fitText(deck, command, measure);
  if (command.type === "reflowSlide") {
    if (!deck.slides.find((s) => s.id === command.slideId)?.layout)
      throw new OperationError("layout-required", "No layout structure to reflow. Create one with composeSlide or setSlideProps.layout.");
    return reflowSlide(deck, command.slideId, measure);
  }
  const elements: SlideElement[] = [];
  const assets: ImageAsset[] = [];
  const contents = new Map<string, Content>();
  let count = 0;
  const convert = (node: LayoutNode, depth = 0): FlowLayout => {
    if (depth > 12 || ++count > 1000) throw new OperationError("invalid-layout", "Limit the layout to 1000 nodes and 12 levels.");
    const dims = Object.fromEntries(
      ["x", "y", "width", "height"].flatMap((key) => {
        const value = node[key as "x" | "y" | "width" | "height"];
        return value === undefined ? [] : [[key, points(value)]];
      }),
    );
    if (node.type === "text" || node.type === "shape" || node.type === "image" || node.type === "svg" || node.type === "custom") {
      if (contents.has(node.id)) throw new OperationError("duplicate-id", "Duplicate element ID.");
      contents.set(node.id, node);
      return { type: "element", elementId: node.id, ...dims, ...(node.type === "image" ? { imageMode: node.mode ?? "contain" } : {}) };
    }
    return {
      type: node.type,
      ...dims,
      padding: points(node.padding ?? (depth === 0 ? 48 : 0)),
      gap: points(node.gap ?? 24),
      ...(node.widths ? { widths: node.widths } : {}),
      ...(node.columns !== undefined ? { columns: node.columns } : {}),
      children: node.children.map((n) => convert(n, depth + 1)),
    };
  };
  const fail = (message: string): never => {
    throw new OperationError("invalid-layout", message);
  };
  const checkLineSpacing = (id: string, extent: ReturnType<TextMeasurer> | undefined) => {
    if (extent?.lineOverlap)
      throw new OperationError(
        "text-line-overlap",
        `Text lines overlap in ${id}. lineSpacing is fixed in points. Omit it for standard spacing (100%) or specify a point value suitable for the font size.`,
      );
  };
  const place = (ref: Extract<FlowLayout, { type: "element" }>, x: number, y: number, width: number, fixedHeight?: number): number => {
    const node = contents.get(ref.elementId)!;
    if (node.type === "text") {
      const title = node.style === "title";
      const style = createTextStyle({
        size: Math.round((node.fontSize ?? (title ? 32 : node.style === "caption" ? 14 : 20)) * 100),
        bold: node.bold ?? false,
        fonts: node.fontFamily
          ? contentFonts(node.fontFamily)
          : { latin: { kind: "theme", value: title ? "major" : "minor" }, eastAsian: { kind: "theme", value: title ? "major" : "minor" } },
        ...(node.color ? { color: contentColor(node.color) } : {}),
      });
      const body = contentTextBody(
        node,
        node.text,
        style,
        { left: 0, right: 0, top: 0, bottom: 0 },
        {
          autofit: node.autofit ?? (command.type === "addContent" && node.height === undefined ? "resizeShape" : "none"),
        },
      );
      let height = fixedHeight;
      const extent = height === undefined || node.lineSpacing !== undefined ? measure?.(body, width) : undefined;
      checkLineSpacing(node.id, extent);
      if (height === undefined) {
        if (!extent)
          throw new OperationError(
            "measurement-required",
            "Automatic height requires text measurement. Provide measureText on the host or specify height in points.",
          );
        if (![extent.width, extent.height].every((n) => Number.isFinite(n) && n >= 0)) fail("Invalid text measurement.");
        height = Math.max(1, Math.ceil(extent.height));
      }
      elements.push(
        createTextBox(node.id, createFrame(x, y, width, height), body, { role: title ? "title" : "body", ...appearanceProps(node) }),
      );
      return height;
    }
    if (node.type === "image") {
      if (node.assetId === undefined)
        fail(
          node.path === undefined
            ? "Supply an image assetId or path."
            : "This host cannot import images by path. Supply a registered assetId.",
        );
      const asset = deck.assets.find((a) => a.id === node.assetId);
      if (!asset) fail(`Unregistered image: ${node.assetId}`);
      const vector = node.vectorAssetId === undefined ? undefined : deck.assets.find((a) => a.id === node.vectorAssetId);
      if (node.vectorAssetId !== undefined && vector?.mimeType !== "image/svg+xml") fail("The original SVG is not registered.");
      const source = vector ?? asset!;
      const props = vector ? { vectorAssetId: vector.id } : {};
      if (node.crop) {
        // 切り抜いた範囲の縦横比で収める。高さを決めない配置では、範囲の縦横比から高さを決める。
        const fit = cropPlacement(source, node.crop, { x, y, width, ...(fixedHeight !== undefined ? { height: fixedHeight } : {}) });
        elements.push(createImage(node.id, asset!.id, fit.frame, { ...props, crop: fit.crop }));
        return fixedHeight ?? fit.frame.cy;
      }
      const height = fixedHeight ?? Math.max(1, Math.round((width * source.pixelHeight) / source.pixelWidth));
      const fit = imagePlacement(createFrame(x, y, width, height), source, node.mode ?? "contain");
      elements.push(createImage(node.id, asset!.id, fit.frame, { ...props, crop: fit.crop }));
      return height;
    }
    if (node.type === "svg") {
      const problem = svgProblem(node.svg);
      if (problem) fail(problem);
      if (!prepareSvg) fail("This host cannot create SVG content.");
      const { vector, raster } = prepareSvg!(node.svg, node.id);
      assets.push(vector, raster);
      const height = fixedHeight ?? Math.max(1, Math.round((width * vector.pixelHeight) / vector.pixelWidth));
      const fit = imagePlacement(createFrame(x, y, width, height), vector, "contain");
      elements.push(createImage(node.id, raster.id, fit.frame, { vectorAssetId: vector.id, description: node.alt ?? "" }));
      return height;
    }
    if (node.type === "shape") {
      if (fixedHeight === undefined) fail("Specify shape height in points.");
      const look = appearanceProps(node);
      const text =
        node.text === undefined && node.paragraphs === undefined
          ? null
          : contentTextBody(
              { align: "center", verticalAlign: "middle", ...node },
              node.text,
              createTextStyle({
                size: Math.round((node.fontSize ?? (node.style === "title" ? 32 : node.style === "caption" ? 14 : 18)) * 100),
                bold: node.bold ?? false,
                fonts: node.fontFamily
                  ? contentFonts(node.fontFamily)
                  : { latin: { kind: "theme", value: "minor" }, eastAsian: { kind: "theme", value: "minor" } },
                color: node.color ? contentColor(node.color) : { kind: "theme", value: darkFill(deck, look.fill) ? "lt1" : "dk1" },
              }),
              SHAPE_INSETS,
              { autofit: node.autofit ?? "none" },
            );
      const shape = createShape(node.id, node.geometry, createFrame(x, y, width, fixedHeight!), { ...look, text });
      if (text && node.lineSpacing !== undefined) checkLineSpacing(node.id, measure?.(text, shapeTextRect(shape).cx));
      elements.push(shape);
      return fixedHeight!;
    }
    if (node.type === "custom") {
      if (!extensions) fail("Register an extension to create a custom element.");
      if (!extensions!.canCreate(node.extension)) fail(`Unknown creatable extension: ${node.extension}. See creatable in get_edit_schema.`);
      const ratio = extensions!.creationAspectRatio(node.extension);
      const height = fixedHeight ?? (ratio === undefined ? undefined : Math.max(1, Math.round(width / ratio)));
      if (height === undefined) fail(`Specify height in points for custom element ${node.extension}.`);
      elements.push(
        extensions!.createElement(node.extension, node.id, node.input === undefined ? {} : node.input, createFrame(x, y, width, height!)),
      );
      return height!;
    }
    return fail("Unsupported element.");
  };
  // SVGの原本と代替画像は、それを参照する要素より先に登録する。
  const registered = (): Operation[] =>
    assets.map((asset, i) => ({ type: "insertAsset", index: deck.assets.length + i, asset }) as Operation);
  if (command.type === "composeSlide") {
    const { id, slideId, index } = command;
    if ((id === undefined) === (slideId === undefined)) fail("Supply exactly one of id for a new page or slideId for an existing slide.");
    const slide = deck.slides.find((entry) => entry.id === slideId);
    const target = command.withinPlaceholder;
    if (target !== undefined && !slideId) fail("withinPlaceholder requires slideId. Use addSlide with masterLayoutId first.");
    if (slideId !== undefined) {
      if (!slide) fail("Slide not found.");
      if (slide!.layout) fail("This slide already has a flow layout. Use updateLayout to revise it.");
      if (slide!.elements.length && target === undefined)
        fail(
          "For an existing slide with elements, select an empty slot using withinPlaceholder or place individual elements with addContent.",
        );
      if (index !== undefined) fail("Specify index only when creating a new slide.");
    }
    const { x, y, ...root } = command.layout;
    if ((x ?? 0) !== 0 || (y ?? 0) !== 0)
      fail("The layout origin is the top-left corner. Set x and y on children inside an absolute container.");
    let layout = convert(root, target === undefined ? 0 : 1);
    let region: SlideElement["frame"] | undefined;
    if (slide && target !== undefined) {
      const exact = slide.elements.find((e) => e.id === target);
      const candidates = exact ? [exact] : slide.elements.filter((e) => e.placeholder?.kind === target);
      if (candidates.length !== 1) fail("Select one placeholder by element ID from read_deck, or supply a unique placeholder kind.");
      const slot = candidates[0]!;
      if (
        slot.type !== "shape" ||
        !slot.placeholder ||
        slot.text?.paragraphs.some((p) => p.inlines.some((i) => i.type !== "text" || i.text.length > 0))
      )
        fail("Select an empty text placeholder. Existing content is preserved.");
      region = slot.frame;
      if (region.rot || region.flipH || region.flipV || !region.cx || !region.cy)
        fail("Select a nonempty, unrotated, unflipped placeholder frame.");
      if (root.width !== undefined || root.height !== undefined)
        fail("Omit root width and height when the placeholder supplies its frame.");
      layout = {
        type: "absolute",
        padding: 0,
        gap: 0,
        children: [{ ...layout, x: region.x, y: region.y, width: region.cx, height: region.cy }],
      };
    }
    resolveFlowLayout(layout, deck.slideSize.cx, place, true);
    if (region)
      for (const { frame } of elements) {
        if (
          frame.x < region.x ||
          frame.y < region.y ||
          frame.x + frame.cx > region.x + region.cx ||
          frame.y + frame.cy > region.y + region.cy
        )
          fail("Content extends beyond the selected placeholder.");
      }
    if (slideId !== undefined)
      return [
        ...registered(),
        ...elements.map(
          (element, i): Operation => ({
            type: "insertElement",
            slideId,
            parentId: null,
            index: (slide?.elements.length ?? 0) + i,
            element,
          }),
        ),
        { type: "setSlideProps", slideId, props: { layout } },
      ];
    return [...registered(), { type: "insertSlide", index: index ?? deck.slides.length, slide: { ...createSlide(id!, elements), layout } }];
  }
  if (command.content.width === undefined) fail("Specify width in points for addContent.");
  const ref = convert(command.content) as Extract<FlowLayout, { type: "element" }>;
  place(ref, ref.x ?? 0, ref.y ?? 0, ref.width!, ref.height);
  return [
    ...registered(),
    ...elements.map(
      (element) =>
        ({
          type: "insertElement",
          slideId: command.slideId,
          parentId: null,
          index: deck.slides.find((s) => s.id === command.slideId)?.elements.length ?? 0,
          element,
        }) as Operation,
    ),
  ];
}

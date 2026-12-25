// 既定値つきで要素を作る関数。既定値はPowerPointの新規作成時の値に合わせる。

import { createFrame } from "@ptica/drawingml";
import { autoConnectorRoute } from "./connector-auto.ts";
import { lineEndpoints } from "./connector-path.ts";
import {
  type Deck,
  type Frame,
  type GroupElement,
  type ImageElement,
  type Inline,
  type LineEnd,
  type Paragraph,
  SCHEMA_VERSION,
  type ShapeElement,
  type Slide,
  type SlideElement,
  type TextBody,
  type TextRun,
  type TextStyle,
  type Theme,
} from "./drawing-view.ts";
import type { CreationSize } from "./extensions.ts";
import { childrenBounds } from "./geometry.ts";
import { isCurvedConnector, isRoutedConnector } from "./preset-geometry.ts";

export { createFrame, degrees, EMU_PER_CM, EMU_PER_INCH, EMU_PER_POINT, EMU_PER_PX, inches, points } from "@ptica/drawingml";

/** 現行PowerPointの16:9（13.333in × 7.5in）。 */
export const DEFAULT_SLIDE_SIZE = { cx: 12192000, cy: 6858000 } as const;

/** PowerPointのテキストボックスの既定の余白（左右0.1in、上下0.05in）。 */
export const DEFAULT_INSETS = { left: 91440, top: 45720, right: 91440, bottom: 45720 } as const;

/** PowerPointの線の既定の太さ（0.75pt）。 */
export const DEFAULT_LINE_WIDTH = 9525;

// 色は現行のOfficeテーマに近い値。フォントは対応フォントの一覧（font-catalog.ts）のうち、WindowsとmacOSの両方のPowerPointで標準で使えるもの。
export const DEFAULT_THEME: Theme = {
  name: "Ptica",
  colors: {
    dk1: "000000",
    lt1: "FFFFFF",
    dk2: "0E2841",
    lt2: "E8E8E8",
    accent1: "156082",
    accent2: "E97132",
    accent3: "196B24",
    accent4: "0F9ED5",
    accent5: "A02B93",
    accent6: "4EA72E",
    hlink: "467886",
    folHlink: "96607D",
  },
  fonts: {
    major: { latin: "Aptos Display", eastAsian: "游ゴシック" },
    minor: { latin: "Aptos", eastAsian: "游ゴシック" },
  },
};

/** ドキュメントのデータ（JSONで表せる値）を複製する。 */
function cloneJson<T>(value: T): T {
  return JSON.parse(JSON.stringify(value)) as T;
}

/** 取り込み・原本投影用の空コンテナ。新しい資料の作成にはcreateDeckを使う。 */
export function createEmptyDeck(): Deck {
  return {
    schemaVersion: SCHEMA_VERSION,
    slideSize: { ...DEFAULT_SLIDE_SIZE },
    theme: cloneJson(DEFAULT_THEME),
    assets: [],
    slides: [],
  };
}

/**
 * The frame of an element inserted without a position, centered on the slide: the default width at the aspect ratio
 * (width ÷ height), shrunk to fit the slide inset by a tenth on each side. Without a default width, the largest frame of
 * the ratio in that area, and without a ratio, the whole area.
 */
export function insertionFrame(slideSize: Deck["slideSize"], size: CreationSize = {}): Frame {
  const { aspectRatio, defaultWidth } = size;
  const width = slideSize.cx * 0.8;
  const height = slideSize.cy * 0.8;
  const cx = aspectRatio === undefined ? width : Math.min(defaultWidth ?? width, width, height * aspectRatio);
  const cy = aspectRatio === undefined ? height : cx / aspectRatio;
  return createFrame(Math.round((slideSize.cx - cx) / 2), Math.round((slideSize.cy - cy) / 2), Math.round(cx), Math.round(cy));
}

export function createSlide(id: string, elements: SlideElement[] = []): Slide {
  return { id, background: { kind: "solid", color: { kind: "theme", value: "lt1" } }, elements, notes: "" };
}

export function createTextStyle(overrides: Partial<TextStyle> = {}): TextStyle {
  return {
    lang: "ja-JP",
    size: 1800,
    bold: false,
    italic: false,
    underline: "none",
    strike: false,
    baseline: 0,
    characterSpacing: 0,
    color: { kind: "theme", value: "dk1" },
    fonts: { latin: { kind: "theme", value: "minor" }, eastAsian: { kind: "theme", value: "minor" } },
    ...overrides,
  };
}

export function createTextRun(text: string, style: Partial<TextStyle> = {}): TextRun {
  return { type: "text", text, style: createTextStyle(style) };
}

/** 段落末の書式は、指定がなければ最後のインライン要素に合わせる。 */
export function createParagraph(inlines: Inline[], overrides: Partial<Paragraph> = {}): Paragraph {
  return {
    align: "left",
    level: 0,
    marginLeft: 0,
    indent: 0,
    lineSpacing: { kind: "percent", value: 100000 },
    spaceBefore: { kind: "points", value: 0 },
    spaceAfter: { kind: "points", value: 0 },
    bullet: { kind: "none" },
    inlines,
    endStyle: cloneJson(inlines.at(-1)?.style ?? createTextStyle()),
    ...overrides,
  };
}

export function createTextBody(paragraphs: Paragraph[], overrides: Partial<TextBody> = {}): TextBody {
  return {
    insets: { ...DEFAULT_INSETS },
    anchor: "top",
    wrap: true,
    autofit: { kind: "none" },
    paragraphs: paragraphs.length ? paragraphs : [createParagraph([])],
    ...overrides,
  };
}

export function createTextBox(id: string, frame: Frame, text: TextBody, overrides: Partial<ShapeElement> = {}): ShapeElement {
  return createShape(id, "rect", frame, {
    name: `TextBox ${id}`,
    textBox: true,
    fill: { kind: "none" },
    line: { kind: "none" },
    text,
    ...overrides,
  });
}

export function createShape(
  id: string,
  geometry: ShapeElement["geometry"],
  frame: Frame,
  overrides: Partial<ShapeElement> = {},
): ShapeElement {
  const shape: ShapeElement = {
    type: "shape",
    id,
    name: `Shape ${id}`,
    role: "none",
    description: "",
    textBox: false,
    geometry,
    adjustments: {},
    frame,
    fill: { kind: "solid", color: { kind: "theme", value: "accent1" } },
    line: { kind: "none" },
    text: null,
    ...overrides,
  };
  if (isRoutedConnector(shape) && shape.routing === "auto" && !shape.connectorPath) {
    const { start, end } = lineEndpoints(shape);
    Object.assign(shape, autoConnectorRoute(start, end, undefined, undefined, isCurvedConnector(shape)));
  }
  return shape;
}

const NO_END: LineEnd = { type: "none", width: "med", length: "med" };

/**
 * 始点から終点への線を作る。
 * 線の向きは frame の反転で表す（flipH: 右から左、flipV: 下から上）。
 */
export function createLine(
  id: string,
  from: { x: number; y: number },
  to: { x: number; y: number },
  options: { arrow?: boolean } & Partial<ShapeElement> = {},
): ShapeElement {
  const { arrow = false, ...overrides } = options;
  const frame: Frame = {
    x: Math.min(from.x, to.x),
    y: Math.min(from.y, to.y),
    cx: Math.abs(to.x - from.x),
    cy: Math.abs(to.y - from.y),
    rot: 0,
    flipH: to.x < from.x,
    flipV: to.y < from.y,
  };
  return createShape(id, "line", frame, {
    name: `Line ${id}`,
    fill: { kind: "none" },
    line: {
      kind: "solid",
      color: { kind: "theme", value: "dk1" },
      width: DEFAULT_LINE_WIDTH,
      dash: "solid",
      headEnd: NO_END,
      tailEnd: arrow ? { type: "triangle", width: "med", length: "med" } : NO_END,
    },
    ...overrides,
  });
}

export function createImage(id: string, assetId: string, frame: Frame, overrides: Partial<ImageElement> = {}): ImageElement {
  return {
    type: "image",
    id,
    name: `Picture ${id}`,
    role: "none",
    description: "",
    assetId,
    frame,
    crop: { left: 0, top: 0, right: 0, bottom: 0 },
    line: { kind: "none" },
    ...overrides,
  };
}

/**
 * グループを作る。frame は子の見た目の外接矩形に合わせる。
 * rot・flipH・flipV を指定すると、その矩形の中心を軸に回転・反転する。
 */
export function createGroup(
  id: string,
  children: SlideElement[],
  overrides: Partial<GroupElement> & Partial<Pick<Frame, "rot" | "flipH" | "flipV">> = {},
): GroupElement {
  const { rot = 0, flipH = false, flipV = false, ...rest } = overrides;
  const group: GroupElement = {
    type: "group",
    id,
    name: `Group ${id}`,
    role: "none",
    description: "",
    frame: { x: 0, y: 0, cx: 0, cy: 0, rot, flipH, flipV },
    children,
    ...rest,
  };
  if (!rest.frame) group.frame = { ...childrenBounds(group), rot, flipH, flipV };
  return group;
}

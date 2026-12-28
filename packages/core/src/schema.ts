// 文書モデル。OOXMLと同じ整数単位を使い、入出力時の変換誤差を避ける。
// テーマ参照を除いて値を解決済みにし、編集時に継承元の暗黙の状態へ依存させない。
// TypeBox で定義し、TypeScript の型と JSON Schema を同じ定義から得る。

import { Angle, Color, Coordinate, Frame, Length, MAX_LENGTH_EMU, strictObject as object, percent, Theme, xmlText } from "@ptica/drawingml";
import { BasicGradientFill, RelativeRect } from "@ptica/drawingml/paint";
import Type, { type Static } from "typebox";

export { Angle, Color, ColorTransform, Coordinate, Frame, Length, Theme, ThemeColorName } from "@ptica/drawingml";

/**
 * The version of the stored format. A document of this definition, with basic values and extension data, is the
 * original for storage, import, export and the SDK.
 * - The drawing form of an extension, such as the Office drawing view of extension-office, is not stored. Its schema
 *   has no version of its own and takes the number of this one (urn:ptica:office:schema:deck:vN). It is published
 *   for hosts that check the drawing form themselves.
 * - The versions of extension data (CustomElementDefinition.version, PropertyExtension.dataVersion) belong to each
 *   extension and change without this version. Each extension's prepare reads its older data.
 * - migrateDeck reads v1 to this version. Before 1.0, a change that breaks compatibility raises this version, and
 *   converting older versions is optional.
 * - The packages publish the JSON Schema of each format at this version only, at a path without the version, such as
 *   @ptica/core/schema/deck.schema.json. Its $id names the version. Older documents go through migrateDeck, which does
 *   not use their schemas, so those are not published.
 * packages/extension-office/src/schema-version.integration.test.ts checks the versions against the generated files.
 *
 * v9: every string that is written to a PPTX part excludes the characters XML 1.0 cannot represent and lone
 * surrogates (xmlText), and an image ID is not "." or "..", which cannot name a file in a .ptica archive.
 */
export const SCHEMA_VERSION = 9;

// ---------------------------------------------------------------------------
export const Id = Type.String({ minLength: 1, maxLength: 128, pattern: "^[A-Za-z0-9._:-]+$" });
/** The ID of an image, which also names its file in a .ptica archive, where "." and ".." are not file names. */
export const AssetId = Type.String({ minLength: 1, maxLength: 128, pattern: "^(?!\\.{1,2}$)[A-Za-z0-9._:-]+$" });

/** 拡張の永続データ。実行コードやDOMを含めないJSON値だけを許す。 */
export const JsonValue = Type.Cyclic(
  {
    JsonValue: Type.Union([
      Type.Null(),
      Type.Boolean(),
      Type.Number(),
      Type.String(),
      Type.Array(Type.Ref("JsonValue")),
      Type.Record(Type.String(), Type.Ref("JsonValue")),
    ]),
  },
  "JsonValue",
);

/** 基本の書式値に付ける拡張。未登録のホストも代替値で編集・保存できる。 */
export const PropertyExtension = object({ extension: Id, dataVersion: Type.Integer({ minimum: 0 }), data: JsonValue });
export type PropertyExtension = Static<typeof PropertyExtension>;
const propertyExtension = Type.Optional(PropertyExtension);

/** 利用側が意味を定義する、名前空間ごとのJSONデータ。 */
export const Metadata = Type.Record(Type.String(), JsonValue);
export type Metadata = Static<typeof Metadata>;
const metadata = Type.Optional(Metadata);

// ---------------------------------------------------------------------------
// 色・塗り・線

/** DrawingMLの柄（ST_PresetPatternVal）。 */
export const PATTERN_PRESETS = [
  "pct5",
  "pct10",
  "pct20",
  "pct25",
  "pct30",
  "pct40",
  "pct50",
  "pct60",
  "pct70",
  "pct75",
  "pct80",
  "pct90",
  "horz",
  "vert",
  "ltHorz",
  "ltVert",
  "dkHorz",
  "dkVert",
  "narHorz",
  "narVert",
  "dashHorz",
  "dashVert",
  "cross",
  "dnDiag",
  "upDiag",
  "ltDnDiag",
  "ltUpDiag",
  "dkDnDiag",
  "dkUpDiag",
  "wdDnDiag",
  "wdUpDiag",
  "dashDnDiag",
  "dashUpDiag",
  "diagCross",
  "smCheck",
  "lgCheck",
  "smGrid",
  "lgGrid",
  "dotGrid",
  "smConfetti",
  "lgConfetti",
  "horzBrick",
  "diagBrick",
  "solidDmnd",
  "openDmnd",
  "dotDmnd",
  "plaid",
  "sphere",
  "weave",
  "divot",
  "shingle",
  "wave",
  "trellis",
  "zigZag",
] as const;
const PatternPreset = Type.Enum(PATTERN_PRESETS);

/** 元画像の上下左右を削る割合。 */
export const ImageCrop = RelativeRect;

const paints = {
  none: object({ kind: Type.Literal("none"), extension: propertyExtension }),
  solid: object({ kind: Type.Literal("solid"), color: Color, extension: propertyExtension }),
  pattern: object({
    extension: propertyExtension,
    kind: Type.Literal("pattern"),
    preset: PatternPreset,
    foreground: Color,
    background: Color,
  }),
  /** 画像を塗りの領域いっぱいに伸ばす。crop は元画像の上下左右を削る割合（負の値で余白）。 */
  image: object({
    extension: propertyExtension,
    kind: Type.Literal("image"),
    assetId: Id,
    crop: ImageCrop,
    alpha: Type.Optional(percent(0, 100000)),
    tile: Type.Optional(
      object({
        x: Coordinate,
        y: Coordinate,
        scaleX: Type.Integer({ minimum: 1, maximum: 2147483647 }),
        scaleY: Type.Integer({ minimum: 1, maximum: 2147483647 }),
        alignment: Type.Union([
          Type.Literal("tl"),
          Type.Literal("t"),
          Type.Literal("tr"),
          Type.Literal("l"),
          Type.Literal("ctr"),
          Type.Literal("r"),
          Type.Literal("bl"),
          Type.Literal("b"),
          Type.Literal("br"),
        ]),
        flip: Type.Union([Type.Literal("none"), Type.Literal("x"), Type.Literal("y"), Type.Literal("xy")]),
      }),
    ),
  }),
};
const basicGradientPaint = object({ ...BasicGradientFill.properties, extension: propertyExtension });
export const Fill = Type.Union([paints.none, paints.solid, basicGradientPaint, paints.pattern, paints.image]);

const EndSize = Type.Union([Type.Literal("sm"), Type.Literal("med"), Type.Literal("lg")]);
export const LineEnd = object({
  type: Type.Union([
    Type.Literal("none"),
    Type.Literal("triangle"),
    Type.Literal("arrow"),
    Type.Literal("stealth"),
    Type.Literal("diamond"),
    Type.Literal("oval"),
  ]),
  width: EndSize,
  length: EndSize,
});

export const Line = Type.Union([
  object({ kind: Type.Literal("none") }),
  object({
    kind: Type.Literal("solid"),
    color: Color,
    width: Type.Integer({ minimum: 0, maximum: 20116800, description: "EMU (0.75 pt = 9525)" }),
    dash: Type.Union([
      Type.Literal("solid"),
      Type.Literal("dash"),
      Type.Literal("sysDot"),
      Type.Literal("sysDash"),
      Type.Literal("dashDot"),
      Type.Literal("lgDash"),
    ]),
    headEnd: LineEnd,
    tailEnd: LineEnd,
  }),
]);

// ---------------------------------------------------------------------------
// テキスト

/** テーマのフォントへの参照、または具体的なフォント名。 */
export const FontRef = Type.Union([
  object({ kind: Type.Literal("theme"), value: Type.Union([Type.Literal("major"), Type.Literal("minor")]) }),
  object({ kind: Type.Literal("name"), value: xmlText({ minLength: 1, maxLength: 128 }) }),
]);

export const TextStyle = object({
  /** カーニングを有効にする最小サイズ（1/100pt）。0は無効、省略時1200。 */
  kerning: Type.Optional(Type.Integer({ minimum: 0, maximum: 400000 })),
  /** BCP 47 の言語タグ。PowerPointの改行・禁則に影響しうる。 */
  lang: xmlText({ minLength: 2, maxLength: 35 }),
  size: Type.Integer({ minimum: 100, maximum: 400000, description: "1/100 pt" }),
  bold: Type.Boolean(),
  italic: Type.Boolean(),
  /** 元の文字列を変えずに大文字・小型大文字で表示する。省略時はnone。 */
  caps: Type.Optional(Type.Union([Type.Literal("none"), Type.Literal("all"), Type.Literal("small")])),
  underline: Type.Union([Type.Literal("none"), Type.Literal("single"), Type.Literal("double")]),
  strike: Type.Boolean(),
  /** 上付き・下付き。0 が通常、正が上付き（例: 30000）、負が下付き（例: -25000）。 */
  baseline: percent(-100000, 100000),
  /** 文字間隔。1/100 pt。 */
  characterSpacing: Type.Integer({ minimum: -400000, maximum: 400000, description: "1/100 pt" }),
  color: Color,
  /** 欧文用と東アジア言語用のフォントを別々に持つ。 */
  fonts: object({ latin: FontRef, eastAsian: FontRef }),
  /** A URL, or a slide of this document, which can be gone. Then the link does nothing. */
  link: Type.Optional(Type.Union([object({ url: xmlText({ minLength: 1, maxLength: 2048 }) }), object({ slideId: Id })])),
});

/** Text without line breaks, the characters XML 1.0 cannot represent, or lone surrogates. Tab is allowed. */
const InlineText = Type.String({ minLength: 1, pattern: "^[^\\u0000-\\u0008\\u000A-\\u001F\\uD800-\\uDFFF\\uFFFE\\uFFFF]+$" });

export const TextRun = object({ type: Type.Literal("text"), text: InlineText, style: TextStyle });
/** 段落内の改行（Shift+Enter）。 */
export const LineBreak = object({ type: Type.Literal("break"), style: TextStyle });
export const Inline = Type.Union([TextRun, LineBreak]);

export const Spacing = Type.Union([
  object({ kind: Type.Literal("percent"), value: percent(0, 13200000) }),
  object({ kind: Type.Literal("points"), value: Type.Integer({ minimum: 0, maximum: 158400, description: "1/100 pt" }) }),
]);

export const Bullet = Type.Union([
  object({ kind: Type.Literal("none") }),
  object({
    kind: Type.Literal("char"),
    char: xmlText({ minLength: 1, maxLength: 2 }),
    /** 省略時は文字と同じフォント。 */
    font: Type.Optional(FontRef),
    /** 省略時は文字と同じ色。 */
    color: Type.Optional(Color),
    /** 文字サイズに対する割合。 */
    size: percent(25000, 400000),
    sizePoints: Type.Optional(Type.Integer({ minimum: 100, maximum: 400000 })),
  }),
  object({
    kind: Type.Literal("number"),
    scheme: Type.Union([
      Type.Literal("arabicPeriod"),
      Type.Literal("arabicParenR"),
      Type.Literal("romanUcPeriod"),
      Type.Literal("romanLcPeriod"),
      Type.Literal("alphaUcPeriod"),
      Type.Literal("alphaLcPeriod"),
      Type.Literal("circleNumDbPlain"),
    ]),
    startAt: Type.Integer({ minimum: 1, maximum: 32767 }),
    /** この段落から番号を振り直す。省略時は同じ階層・形式の連番。 */
    restart: Type.Optional(Type.Boolean()),
    font: Type.Optional(FontRef),
    color: Type.Optional(Color),
    size: Type.Optional(percent(25000, 400000)),
    sizePoints: Type.Optional(Type.Integer({ minimum: 100, maximum: 400000 })),
  }),
  object({
    kind: Type.Literal("image"),
    assetId: Id,
    size: percent(25000, 400000),
    sizePoints: Type.Optional(Type.Integer({ minimum: 100, maximum: 400000 })),
  }),
]);

export const TabStop = object({
  position: Length,
  align: Type.Union([Type.Literal("left"), Type.Literal("center"), Type.Literal("right"), Type.Literal("decimal")]),
});

export const Paragraph = object({
  latinLineBreak: Type.Optional(Type.Boolean()),
  /** How text sits in the height of its line. PowerPoint decides when it is absent, which puts horizontal text on one baseline. */
  fontAlign: Type.Optional(Type.Union([Type.Literal("top"), Type.Literal("middle"), Type.Literal("baseline"), Type.Literal("bottom")])),
  align: Type.Union([Type.Literal("left"), Type.Literal("center"), Type.Literal("right"), Type.Literal("justify")]),
  level: Type.Integer({ minimum: 0, maximum: 8 }),
  /** 左余白（EMU）。 */
  marginLeft: Length,
  /** 1行目の字下げ（EMU）。負の値でぶら下げになる。 */
  indent: Coordinate,
  lineSpacing: Spacing,
  spaceBefore: Spacing,
  spaceAfter: Spacing,
  bullet: Bullet,
  tabs: Type.Optional(Type.Array(TabStop, { maxItems: 32 })),
  defaultTabSize: Type.Optional(Type.Integer({ minimum: 1, maximum: MAX_LENGTH_EMU })),
  inlines: Type.Array(Inline),
  /** 段落末の書式。空の段落の高さを決める。 */
  endStyle: TextStyle,
});

export const Autofit = Type.Union([
  object({ kind: Type.Literal("none") }),
  /** 折り返し時は高さ、折り返さない場合は幅と高さをテキストに合わせる。 */
  object({ kind: Type.Literal("resizeShape") }),
  /** 元の文字書式を保ち、計測済みの縮小率を持つ。省略時は未計測。 */
  object({
    kind: Type.Literal("shrinkText"),
    fontScale: Type.Optional(
      Type.Integer({ minimum: 1, maximum: 100000, description: "Thousandths of a percent. 100000 retains the original font size." }),
    ),
    /** 割合指定の行間から差し引く値。固定のポイント行間は変更しない。単位は1/1000%。 */
    lineSpacingReduction: Type.Optional(percent(0, 2147483647)),
  }),
]);

/** DrawingMLの文字方向。省略時は横書き。 */
export const TEXT_VERTICAL_MODES = ["horz", "vert", "vert270", "eaVert", "wordArtVert", "mongolianVert", "wordArtVertRtl"] as const;
export const TextVertical = Type.Enum(TEXT_VERTICAL_MODES);
export type TextVertical = Static<typeof TextVertical>;
export const TextBody = object({
  insets: object({ left: Length, top: Length, right: Length, bottom: Length }),
  anchor: Type.Union([Type.Literal("top"), Type.Literal("middle"), Type.Literal("bottom")]),
  wrap: Type.Boolean(),
  vertical: Type.Optional(TextVertical),
  autofit: Autofit,
  /** 本文の先頭の段落前・末尾の段落後余白も適用する。省略時はfalse。 */
  paragraphSpacingAtEdges: Type.Optional(Type.Boolean()),
  paragraphs: Type.Array(Paragraph, { minItems: 1 }),
});

// ---------------------------------------------------------------------------
// 要素

/** 要素の役割。PowerPointのプレースホルダーに対応させる。 */
export const Role = Type.Union([Type.Literal("none"), Type.Literal("title"), Type.Literal("subtitle"), Type.Literal("body")]);

/** The text of a placeholder on a layout or master is its prompt, which the empty placeholders of slides show. */
export const Placeholder = object({
  kind: Type.Union([
    Type.Literal("title"),
    Type.Literal("body"),
    Type.Literal("picture"),
    Type.Literal("slideNumber"),
    Type.Literal("footer"),
    Type.Literal("date"),
  ]),
  sourceId: Type.Optional(Id),
});

const elementBase = {
  metadata,
  placeholder: Type.Optional(Placeholder),
  id: Id,
  name: xmlText({ maxLength: 256 }),
  role: Role,
  /** 代替テキスト。アクセシビリティとLLMによる理解の両方に使う。 */
  description: xmlText({ maxLength: 4096 }),
};

/** 基本編集の図形。線とコネクタの端・経路はDrawingMLのまま保持する。 */
export const BASIC_GEOMETRIES = [
  "rect",
  "roundRect",
  "ellipse",
  "triangle",
  "diamond",
  "line",
  "lineInv",
  "straightConnector1",
  "bentConnector2",
  "bentConnector3",
  "bentConnector4",
  "bentConnector5",
  "curvedConnector2",
  "curvedConnector3",
  "curvedConnector4",
  "curvedConnector5",
] as const;
export const PresetGeometry = Type.Enum(BASIC_GEOMETRIES);

export const Connection = object({
  elementId: Id,
  side: Type.Union([Type.Literal("top"), Type.Literal("left"), Type.Literal("bottom"), Type.Literal("right")]),
});
export const Connections = object({ start: Type.Optional(Connection), end: Type.Optional(Connection) });
/**
 * 図形を画像の一部（元画像に対する範囲、1/100000）に結び付ける。画像の移動・拡大縮小・切り抜きの変更に追従して
 * 同じ箇所を囲む。PPTXでは通常の図形として出力する（追従はPticaで編集するときだけ働く）。
 */
const fraction = Type.Integer({ minimum: 0, maximum: 100000 });
export const ImageAttachment = object({
  elementId: Id,
  region: object({
    x: fraction,
    y: fraction,
    width: Type.Integer({ minimum: 1, maximum: 100000 }),
    height: Type.Integer({ minimum: 1, maximum: 100000 }),
  }),
});

export const PageNumbering = object({ enabled: Type.Boolean(), start: Type.Integer({ minimum: 0, maximum: 9999 }) });
export const PageNumber = object({ visible: Type.Boolean() });

/** 日付の表示方法。OOXMLのフィールドの種類（ST_TextFieldのdatetime系）をそのまま持つ。 */
export const DateField = object({ type: Type.String({ pattern: "^datetime(FigureOut|[0-9]{1,2})$" }) });
/** 文書全体のフッターと日付。各スライドの枠の文字は、これを適用した結果として枠が持つ。 */
export const HeaderFooter = object({
  footer: object({ enabled: Type.Boolean(), text: xmlText({ maxLength: 1024 }) }),
  date: object({
    enabled: Type.Boolean(),
    /** auto は表示の時点の日付、fixed は text をそのまま出す。 */
    mode: Type.Union([Type.Literal("auto"), Type.Literal("fixed")]),
    text: xmlText({ maxLength: 256 }),
  }),
});
export type HeaderFooter = Static<typeof HeaderFooter>;

export const OuterShadow = object({
  color: Color,
  blurRadius: Length,
  distance: Length,
  angle: Angle,
  rotateWithShape: Type.Boolean(),
});

/** 折れ線の座標系と頂点。端点を外接矩形の角に限定せず、迂回や折り返しを保持する。 */
export const ConnectorPath = object({
  width: Type.Integer({ minimum: 1, maximum: MAX_LENGTH_EMU }),
  height: Type.Integer({ minimum: 1, maximum: MAX_LENGTH_EMU }),
  /** 最初の線分の向き。長さ0になっても編集方向を失わない。 */
  axis: Type.Union([Type.Literal("x"), Type.Literal("y")]),
  points: Type.Array(object({ x: Coordinate, y: Coordinate }), { minItems: 2, maxItems: 64 }),
});
export const ConnectorRouting = Type.Union([Type.Literal("straight"), Type.Literal("elbow"), Type.Literal("auto")], {
  description: "straight draws a straight line, elbow a fixed elbow, and auto adjusts the bends and direction to the connected sides.",
});
const shapeFields = {
  type: Type.Literal("shape"),
  ...elementBase,
  shadow: Type.Optional(OuterShadow),
  /** PowerPointの「テキストボックス」として扱う。geometry は rect に限る。 */
  textBox: Type.Boolean(),
  pageNumber: Type.Optional(PageNumber),
  /** 自動更新の日付の枠。text は最後に確定した表示文字列（PPTXのフィールドの保存値）。 */
  dateField: Type.Optional(DateField),
  connections: Type.Optional(Connections),
  attachedTo: Type.Optional(ImageAttachment),
  connectorPath: Type.Optional(ConnectorPath),
  routing: Type.Optional(ConnectorRouting),
  /** プリセット図形の調整値（例: roundRect の adj）。空のときは図形の既定値。 */
  adjustments: Type.Record(Type.String({ pattern: "^[a-z][a-zA-Z0-9]*$" }), Type.Integer()),
  frame: Frame,
  line: Line,
  text: Type.Union([TextBody, Type.Null()]),
} as const;
export const ShapeElement = object({ ...shapeFields, geometry: PresetGeometry, geometryExtension: propertyExtension, fill: Fill });

const imageFields = {
  type: Type.Literal("image"),
  ...elementBase,
  shadow: Type.Optional(OuterShadow),
  /** PNG・JPEG・GIFのアセット。vectorAssetId があるときは、その代替画像。 */
  assetId: Id,
  /** SVGのアセット。描画はこれを優先し、PPTXでは assetId を代替画像として svgBlip で埋め込む。 */
  vectorAssetId: Type.Optional(Id),
  frame: Frame,
  crop: ImageCrop,
  /** The opacity of the picture, without its line. Opaque when left out. */
  alpha: Type.Optional(percent(0, 100000)),
  /** 画像を切り抜く形。省略時は rect。線の形は使えない。 */
  geometryExtension: propertyExtension,
  /** 切り抜く形の調整値。省略時は形の既定値。 */
  adjustments: Type.Optional(Type.Record(Type.String({ pattern: "^[a-z][a-zA-Z0-9]*$" }), Type.Integer())),
  line: Line,
} as const;
export const ImageElement = object({ ...imageFields, geometry: Type.Optional(PresetGeometry) });

/** 表の罫線。矢印は扱わない。 */
export const TableBorder = Type.Union([
  object({ kind: Type.Literal("none") }),
  object({
    kind: Type.Literal("solid"),
    color: Color,
    width: Length,
    dash: Type.Union([Type.Literal("solid"), Type.Literal("dash"), Type.Literal("sysDot")]),
  }),
]);
/** Dash styles a table border can use, in the order a border editor lists them. */
export const TABLE_BORDER_DASHES = TableBorder.anyOf[1].properties.dash.anyOf.map((dash) => dash.const);
const cellFields = {
  metadata,
  id: Id,
  row: Type.Integer({ minimum: 0, maximum: 99 }),
  column: Type.Integer({ minimum: 0, maximum: 99 }),
  rowSpan: Type.Integer({ minimum: 1, maximum: 100 }),
  columnSpan: Type.Integer({ minimum: 1, maximum: 100 }),
  text: TextBody,
  borders: object({ left: TableBorder, top: TableBorder, right: TableBorder, bottom: TableBorder }),
} as const;
export const TableCell = object({ ...cellFields, fill: Fill });

const tableFields = {
  type: Type.Literal("table"),
  ...elementBase,
  frame: Frame,
  columns: Type.Array(object({ metadata, id: Id, width: Type.Integer({ minimum: 1, maximum: MAX_LENGTH_EMU }) }), {
    minItems: 1,
    maxItems: 100,
  }),
  // DrawingMLの行高は本文で拡張される下限。0も保持し、必要高は描画側で計測する。
  rows: Type.Array(object({ metadata, id: Id, height: Length }), { minItems: 1, maxItems: 100 }),
  /** 結合セルは左上の1個だけを保持する。すべての格子位置を重複・欠落なく覆う。 */
} as const;
export const TableElement = object({ ...tableFields, cells: Type.Array(TableCell, { minItems: 1, maxItems: 10000 }) });

export const CustomElement = object({
  type: Type.Literal("custom"),
  ...elementBase,
  frame: Frame,
  /** 回転・反転を表現できない出力先を持つ独自要素の枠。 */
  frameConstraint: Type.Optional(Type.Literal("axisAligned")),
  extension: Id,
  dataVersion: Type.Integer({ minimum: 0 }),
  data: JsonValue,
  /** 独自要素の名前付き本文。データと分け、共通の文字操作で編集する。 */
  textSlots: Type.Optional(Type.Record(Id, TextBody)),
  references: object({ assets: Type.Record(Type.String(), Id), elements: Type.Record(Type.String(), Id) }),
});

/** 拡張がグループの子を役割名で参照する。複製時にCoreが参照先を付け替える。 */
export const GroupBinding = object({
  extension: Id,
  dataVersion: Type.Integer({ minimum: 0 }),
  data: JsonValue,
  elements: Type.Record(Type.String(), Id),
});
export type GroupBinding = Static<typeof GroupBinding>;

/**
 * 要素。グループは入れ子にできる。
 * グループの子は、グループを回転・反転する前のスライド上の座標で持つ。
 */
export const SlideElement = Type.Cyclic(
  {
    SlideElement: Type.Union([ShapeElement, ImageElement, TableElement, CustomElement, Type.Ref("GroupElement")]),
    GroupElement: object({
      type: Type.Literal("group"),
      ...elementBase,
      /**
       * グループの位置・大きさ・回転・反転。回転と反転はこの矩形の中心を軸にする。
       * 子を削除・移動しても変わらないので、他の子の見た目の位置は動かない。
       * 子の外接矩形と一致している必要はない（グループは子を切り取らない）。
       */
      frame: Frame,
      children: Type.Array(Type.Ref("SlideElement"), { minItems: 1 }),
      binding: Type.Optional(GroupBinding),
    }),
  },
  "SlideElement",
);

// ---------------------------------------------------------------------------
// スライド・アセット・テーマ・デッキ

/** 自動配置の制約。文字・書式は要素にだけ保持し、寸法はEMU。 */
const layoutDimensions = {
  x: Type.Optional(Coordinate),
  y: Type.Optional(Coordinate),
  width: Type.Optional(Length),
  height: Type.Optional(Length),
};
export const FlowLayout = Type.Cyclic(
  {
    FlowLayout: Type.Union([
      object({
        type: Type.Literal("element"),
        elementId: Id,
        ...layoutDimensions,
        imageMode: Type.Optional(Type.Union([Type.Literal("contain"), Type.Literal("cover")])),
      }),
      object({
        type: Type.Union([Type.Literal("rows"), Type.Literal("columns"), Type.Literal("grid"), Type.Literal("absolute")]),
        ...layoutDimensions,
        gap: Length,
        padding: Length,
        widths: Type.Optional(Type.Array(Type.Number({ exclusiveMinimum: 0, maximum: 10000 }), { minItems: 1, maxItems: 100 })),
        columns: Type.Optional(Type.Integer({ minimum: 1, maximum: 100 })),
        children: Type.Array(Type.Ref("FlowLayout"), { minItems: 1, maxItems: 100 }),
      }),
    ]),
  },
  "FlowLayout",
);
export type FlowLayout = Static<typeof FlowLayout>;

export const Section = object({ metadata, id: Id, name: xmlText({ minLength: 1, maxLength: 120 }), slideIds: Type.Array(Id) });
export type Section = Static<typeof Section>;

const designProperties = {
  id: Id,
  name: xmlText({ minLength: 1, maxLength: 120 }),
  background: Fill,
  elements: Type.Array(SlideElement),
};
export const SlideMaster = object({ ...designProperties, theme: Type.Optional(Theme) });
export const MasterLayout = object({ ...designProperties, masterId: Id, hideMasterGraphics: Type.Optional(Type.Boolean()) });
export type Placeholder = Static<typeof Placeholder>;
export type SlideMaster = Static<typeof SlideMaster>;
export type MasterLayout = Static<typeof MasterLayout>;

export const Slide = object({
  metadata,
  id: Id,
  masterLayoutId: Type.Optional(Id),
  hideMasterGraphics: Type.Optional(Type.Boolean()),
  /** 発表とPDF出力で飛ばす。ページ番号は数える。 */
  hidden: Type.Optional(Type.Boolean()),
  layout: Type.Optional(FlowLayout),
  background: Fill,
  elements: Type.Array(SlideElement),
  /** 発表者ノート（プレーンテキスト）。 */
  notes: xmlText(),
});

export const ImageAsset = object({
  id: AssetId,
  kind: Type.Literal("image"),
  /** image/svg+xml は ImageElement.vectorAssetId からだけ参照できる。 */
  mimeType: Type.Union([Type.Literal("image/png"), Type.Literal("image/jpeg"), Type.Literal("image/gif"), Type.Literal("image/svg+xml")]),
  /** 画像の取得元。解決方法はSDKの利用者が与える。 */
  uri: Type.String({ minLength: 1 }),
  pixelWidth: Type.Integer({ minimum: 1 }),
  pixelHeight: Type.Integer({ minimum: 1 }),
});

export const Deck = object(
  {
    metadata,
    schemaVersion: Type.Literal(SCHEMA_VERSION),
    slideSize: object({
      cx: Type.Integer({ minimum: 914400, maximum: MAX_LENGTH_EMU }),
      cy: Type.Integer({ minimum: 914400, maximum: MAX_LENGTH_EMU }),
    }),
    theme: Theme,
    strictFirstAndLastChars: Type.Optional(Type.Boolean()),
    pageNumbering: Type.Optional(PageNumbering),
    headerFooter: Type.Optional(HeaderFooter),
    sections: Type.Optional(Type.Array(Section)),
    masters: Type.Optional(Type.Array(SlideMaster)),
    masterLayouts: Type.Optional(Type.Array(MasterLayout)),
    defaultMasterLayoutId: Type.Optional(Id),
    assets: Type.Array(ImageAsset),
    slides: Type.Array(Slide),
  },
  { title: "Ptica Basic Slide Deck" },
);

// ---------------------------------------------------------------------------
// TypeScript の型

/** 文書とは別に配布する、テーマと名前付きスライド原本のセット。 */
export const TEMPLATE_SET_VERSION = 2;
export const TemplateSet = object({
  format: Type.Literal("ptica-template-set"),
  version: Type.Literal(TEMPLATE_SET_VERSION),
  name: Type.String({ minLength: 1, maxLength: 120 }),
  deck: Deck,
  layouts: Type.Array(object({ slideId: Id, name: Type.String({ minLength: 1, maxLength: 120 }) }), { minItems: 1, maxItems: 100 }),
});
export type TemplateSet = Static<typeof TemplateSet>;

export type Fill = Static<typeof Fill>;
export type LineEnd = Static<typeof LineEnd>;
export type Line = Static<typeof Line>;
export type FontRef = Static<typeof FontRef>;
export type TextStyle = Static<typeof TextStyle>;
export type TextRun = Static<typeof TextRun>;
export type LineBreak = Static<typeof LineBreak>;
export type Inline = Static<typeof Inline>;
export type Spacing = Static<typeof Spacing>;
export type PatternPreset = Static<typeof PatternPreset>;
export type Bullet = Static<typeof Bullet>;
export type Paragraph = Static<typeof Paragraph>;
export type TabStop = Static<typeof TabStop>;
export type Autofit = Static<typeof Autofit>;
export type TextBody = Static<typeof TextBody>;
export type Role = Static<typeof Role>;
export type PresetGeometry = Static<typeof PresetGeometry>;
export type OuterShadow = Static<typeof OuterShadow>;
export type ShapeElement = Static<typeof ShapeElement>;
export type ImageElement = Static<typeof ImageElement>;
export type SlideElement = Static<typeof SlideElement>;
export type GroupElement = Extract<SlideElement, { type: "group" }>;
export type Slide = Static<typeof Slide>;
export type ImageAsset = Static<typeof ImageAsset>;
export type Deck = Static<typeof Deck>;

export type TableBorder = Static<typeof TableBorder>;
export type TableCell = Static<typeof TableCell>;
export type TableElement = Static<typeof TableElement>;

export type Connection = Static<typeof Connection>;
export type Connections = Static<typeof Connections>;
export type ImageAttachment = Static<typeof ImageAttachment>;

/**
 * D is the type of the data that the extension's schema checks. Stored data is always JSON, so data of the unknown type
 * is a JsonValue: the element given to an untyped definition stays a CustomElement.
 */
export type CustomElement<D = JsonValue> = Omit<Static<typeof CustomElement>, "data"> & { data: unknown extends D ? JsonValue : D };
export type JsonValue = Static<typeof JsonValue>;

export type ConnectorPath = Static<typeof ConnectorPath>;

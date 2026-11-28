// 編集操作（Operation）の定義。人間のUIもLLMも、この操作でドキュメントを変更する。

import { strictObject as object } from "@ptica/drawingml";
import Type, { type Static } from "typebox";
import {
  Autofit,
  Connections,
  ConnectorPath,
  ConnectorRouting,
  CustomFallback,
  DateField,
  Fill,
  FlowLayout,
  Frame,
  GroupBinding,
  HeaderFooter,
  Id,
  ImageAsset,
  ImageAttachment,
  JsonValue,
  Line,
  MasterLayout,
  Metadata,
  OuterShadow,
  PageNumber,
  PageNumbering,
  Paragraph,
  Placeholder,
  PresetGeometry,
  PropertyExtension,
  Role,
  Section,
  Slide,
  SlideElement,
  SlideMaster,
  TableElement,
  TextBody,
  TextStyle,
  TextVertical,
  Theme,
} from "./schema.ts";

const Index = Type.Integer({ minimum: 0, description: "Insertion index. Values beyond the array length append to the end." });
const TextPosition = Type.Integer({
  minimum: 0,
  description: "UTF-16 offset in the complete text. Paragraph separators and line breaks each count as one.",
});
/** 要素を入れる先。parentId が null ならスライドの直下、そうでなければグループの中。 */
const ParentId = Type.Union([Id, Type.Null()]);

export const SettableElementProps = object({
  placeholder: Type.Optional(Type.Union([Placeholder, Type.Null()])),
  binding: Type.Optional(Type.Union([GroupBinding, Type.Null()])),
  children: Type.Optional(Type.Array(SlideElement, { minItems: 1 })),
  name: Type.Optional(Type.String({ maxLength: 256 })),
  role: Type.Optional(Role),
  description: Type.Optional(Type.String({ maxLength: 4096 })),
  // すべての要素（グループでは回転と反転の軸も決める）
  frame: Type.Optional(Frame),
  line: Type.Optional(Line),
  shadow: Type.Optional(Type.Union([OuterShadow, Type.Null()])),
  // nullは接続の解除。文書ではconnectionsプロパティを削除する。
  connections: Type.Optional(Type.Union([Connections, Type.Null()])),
  connectorPath: Type.Optional(Type.Union([ConnectorPath, Type.Null()])),
  // nullは画像への結び付けの解除。
  attachedTo: Type.Optional(Type.Union([ImageAttachment, Type.Null()])),
  routing: Type.Optional(Type.Union([ConnectorRouting, Type.Null()])),
  // 図形
  pageNumber: Type.Optional(Type.Union([PageNumber, Type.Null()])),
  dateField: Type.Optional(Type.Union([DateField, Type.Null()])),
  textBox: Type.Optional(Type.Boolean()),
  // nullは画像の切り抜きを外すときだけ使える。図形には常に形がある。
  geometry: Type.Optional(Type.Union([PresetGeometry, Type.Null()])),
  geometryExtension: Type.Optional(Type.Union([PropertyExtension, Type.Null()])),
  adjustments: Type.Optional(Type.Union([Type.Record(Type.String(), Type.Integer()), Type.Null()])),
  fill: Type.Optional(Fill),
  text: Type.Optional(Type.Union([TextBody, Type.Null()])),
  // 表
  cells: Type.Optional(TableElement.properties.cells),
  columns: Type.Optional(TableElement.properties.columns),
  rows: Type.Optional(TableElement.properties.rows),
  // 画像
  assetId: Type.Optional(Id),
  /** null でSVGの参照を外す。 */
  vectorAssetId: Type.Optional(Type.Union([Id, Type.Null()])),
  crop: Type.Optional(object({ left: Type.Integer(), top: Type.Integer(), right: Type.Integer(), bottom: Type.Integer() })),
});

const ParagraphProps = Type.Partial(
  object({
    ...Type.Omit(Paragraph, ["inlines"]).properties,
    latinLineBreak: Type.Optional(Type.Union([Type.Boolean(), Type.Null()])),
    /** null で段落の設定を外す。 */
    tabs: Type.Optional(Type.Union([Paragraph.properties.tabs, Type.Null()])),
    /** null で段落の設定を外す。 */
    defaultTabSize: Type.Optional(Type.Union([Paragraph.properties.defaultTabSize, Type.Null()])),
  }),
  { additionalProperties: false },
);
const TextBodyProps = Type.Partial(
  object({
    insets: TextBody.properties.insets,
    anchor: TextBody.properties.anchor,
    wrap: Type.Boolean(),
    vertical: Type.Union([TextVertical, Type.Null()]),
    autofit: Autofit,
    paragraphSpacingAtEdges: Type.Union([Type.Boolean(), Type.Null()]),
  }),
  { additionalProperties: false },
);
const StylePatch = object({
  ...Type.Partial(Type.Omit(TextStyle, ["link", "fonts"])).properties,
  fonts: Type.Optional(Type.Partial(TextStyle.properties.fonts, { additionalProperties: false })),
  /** null でリンクを外す。 */
  link: Type.Optional(Type.Union([TextStyle.properties.link, Type.Null()])),
});

export const InsertSlide = object({ type: Type.Literal("insertSlide"), index: Index, slide: Slide });
export const DeleteSlide = object({ type: Type.Literal("deleteSlide"), slideId: Id });
export const MoveSlide = object({ type: Type.Literal("moveSlide"), slideId: Id, index: Index });
export const SetSlideProps = object({
  type: Type.Literal("setSlideProps"),
  slideId: Id,
  props: Type.Partial(
    object({
      masterLayoutId: Type.Union([Id, Type.Null()]),
      hideMasterGraphics: Type.Union([Type.Boolean(), Type.Null()]),
      hidden: Type.Union([Type.Boolean(), Type.Null()]),
      background: Fill,
      notes: Type.String(),
      layout: Type.Union([FlowLayout, Type.Null()]),
    }),
    {
      additionalProperties: false,
    },
  ),
});
export const InsertElement = object({
  type: Type.Literal("insertElement"),
  slideId: Id,
  parentId: ParentId,
  index: Index,
  element: SlideElement,
});
export const DeleteElement = object({ type: Type.Literal("deleteElement"), elementId: Id });
/** 重なり順の変更、別のスライドやグループへの移動。 */
export const MoveElement = object({ type: Type.Literal("moveElement"), elementId: Id, slideId: Id, parentId: ParentId, index: Index });
export const SetElementProps = object({
  type: Type.Literal("setElementProps"),
  elementId: Id,
  props: SettableElementProps,
  preserveLayout: Type.Optional(
    Type.Boolean({ description: "Retain layout constraints when updating frame or crop during layout. Omit for manual movement." }),
  ),
});
/** テキストの [from, to) を段落の配列で置き換える。挿入・削除・段落の分割と結合はすべてこれで表す。 */
export const ReplaceText = object({
  type: Type.Literal("replaceText"),
  elementId: Id,
  cellId: Type.Optional(Id),
  textSlot: Type.Optional(Id),
  from: TextPosition,
  to: TextPosition,
  paragraphs: Type.Array(Paragraph, { minItems: 1 }),
});
export const FormatText = object({
  type: Type.Literal("formatText"),
  elementId: Id,
  cellId: Type.Optional(Id),
  textSlot: Type.Optional(Id),
  from: TextPosition,
  to: TextPosition,
  style: StylePatch,
});
export const SetParagraphProps = object({
  type: Type.Literal("setParagraphProps"),
  elementId: Id,
  cellId: Type.Optional(Id),
  textSlot: Type.Optional(Id),
  index: Type.Integer({ minimum: 0, description: "Paragraph index" }),
  props: ParagraphProps,
});
export const SetTextBodyProps = object({
  type: Type.Literal("setTextBodyProps"),
  elementId: Id,
  cellId: Type.Optional(Id),
  textSlot: Type.Optional(Id),
  props: TextBodyProps,
});
export const SetDeckProps = object({
  type: Type.Literal("setDeckProps"),
  props: Type.Partial(
    object({
      strictFirstAndLastChars: Type.Union([Type.Boolean(), Type.Null()]),
      pageNumbering: Type.Union([PageNumbering, Type.Null()]),
      headerFooter: Type.Union([HeaderFooter, Type.Null()]),
      sections: Type.Union([Type.Array(Section), Type.Null()]),
      masters: Type.Union([Type.Array(SlideMaster), Type.Null()]),
      masterLayouts: Type.Union([Type.Array(MasterLayout), Type.Null()]),
      defaultMasterLayoutId: Type.Union([Id, Type.Null()]),
      theme: Theme,
      slideSize: object({ cx: Type.Integer(), cy: Type.Integer() }),
    }),
    {
      additionalProperties: false,
    },
  ),
});
export const InsertAsset = object({ type: Type.Literal("insertAsset"), index: Index, asset: ImageAsset });
export const DeleteAsset = object({ type: Type.Literal("deleteAsset"), assetId: Id });

/** 操作の種類（type）ごとの定義。検証では type に合う定義だけを見て、分かりやすいエラーを返す。 */
const TableAxis = Type.Union([Type.Literal("row"), Type.Literal("column")]);
export const InsertTableAxis = object({
  type: Type.Literal("insertTableAxis"),
  elementId: Id,
  axis: TableAxis,
  axisId: Id,
  beforeId: Type.Union([Id, Type.Null()]),
  cellIds: Type.Array(Id, { maxItems: 100 }),
  size: Type.Integer({ minimum: 0 }),
});
export const DeleteTableAxis = object({ type: Type.Literal("deleteTableAxis"), elementId: Id, axis: TableAxis, axisId: Id });
export const ResizeTableAxis = object({
  type: Type.Literal("setTableAxisSize"),
  elementId: Id,
  axis: TableAxis,
  axisId: Id,
  size: Type.Integer({ minimum: 0 }),
});

/** 文字範囲ではなく、文書内の構造を安定IDで指定する。 */
export const MetadataTarget = Type.Union([
  object({ kind: Type.Literal("deck") }),
  object({ kind: Type.Literal("slide"), slideId: Id }),
  object({ kind: Type.Literal("section"), sectionId: Id }),
  object({ kind: Type.Literal("element"), elementId: Id }),
  object({ kind: Type.Literal("tableRow"), elementId: Id, rowId: Id }),
  object({ kind: Type.Literal("tableColumn"), elementId: Id, columnId: Id }),
  object({ kind: Type.Literal("tableCell"), elementId: Id, cellId: Id }),
]);
export type MetadataTarget = Static<typeof MetadataTarget>;

/** metadata全体を置き換える。nullはプロパティの削除。 */
export const SetMetadata = object({
  type: Type.Literal("setMetadata"),
  target: MetadataTarget,
  metadata: Type.Union([Metadata, Type.Null()]),
});

export const SetCustomData = object({
  type: Type.Literal("setCustomData"),
  elementId: Id,
  dataVersion: Type.Integer({ minimum: 0 }),
  data: JsonValue,
});

export const SetCustomFallback = object({
  type: Type.Literal("setCustomFallback"),
  elementId: Id,
  fallback: Type.Union([CustomFallback, Type.Null()]),
  assetId: Type.Union([Id, Type.Null()]),
});

export const OPERATIONS = {
  setMetadata: SetMetadata,
  setCustomFallback: SetCustomFallback,
  setCustomData: SetCustomData,
  insertTableAxis: InsertTableAxis,
  deleteTableAxis: DeleteTableAxis,
  setTableAxisSize: ResizeTableAxis,
  insertSlide: InsertSlide,
  deleteSlide: DeleteSlide,
  moveSlide: MoveSlide,
  setSlideProps: SetSlideProps,
  insertElement: InsertElement,
  deleteElement: DeleteElement,
  moveElement: MoveElement,
  setElementProps: SetElementProps,
  replaceText: ReplaceText,
  formatText: FormatText,
  setParagraphProps: SetParagraphProps,
  setTextBodyProps: SetTextBodyProps,
  setDeckProps: SetDeckProps,
  insertAsset: InsertAsset,
  deleteAsset: DeleteAsset,
} as const;

export const Operation = Type.Union([
  SetMetadata,
  SetCustomFallback,
  SetCustomData,
  InsertTableAxis,
  DeleteTableAxis,
  ResizeTableAxis,
  InsertSlide,
  DeleteSlide,
  MoveSlide,
  SetSlideProps,
  InsertElement,
  DeleteElement,
  MoveElement,
  SetElementProps,
  ReplaceText,
  FormatText,
  SetParagraphProps,
  SetTextBodyProps,
  SetDeckProps,
  InsertAsset,
  DeleteAsset,
]);

export type SettableElementProps = Static<typeof SettableElementProps>;
export type Operation = Static<typeof Operation>;
export type OperationType = Operation["type"];
export type OperationOf<T extends OperationType> = Extract<Operation, { type: T }>;

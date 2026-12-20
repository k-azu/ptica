import type { DrawingCapabilities } from "@ptica/core/app-api";
import * as Core from "@ptica/core/schema";
import { commonSchemaNames, createSchemaWriter, type ModelValidation, makeCheckSchemas } from "@ptica/core/validation";
import { geometryGuideValues, geometryOutline, isLineGeometry } from "@ptica/drawingml/geometry";
import * as S from "./schema.ts";
import { schemaChecks } from "./schema-checks.generated.ts";
/** The Office drawing holds every DrawingML gradient and geometry. */
export const capabilities = { gradients: "full", geometries: "full" } as const satisfies DrawingCapabilities;
export const checkSchemas = makeCheckSchemas({ ...S, CustomElement: Core.CustomElement }, S.operations);
export const validation: ModelValidation = {
  schemas: checkSchemas,
  checks: schemaChecks,
  acceptsFocusArea: true,
  commandSchema,
  deck: S.Deck,
  slide: S.Slide,
  checkShape(el, path) {
    if (el.customGeometry) {
      try {
        if (
          el.textBox ||
          isLineGeometry(el.geometry) ||
          el.customGeometry.paths.reduce((sum, path) => sum + path.commands.length, 0) > 16384
        )
          throw new Error("Invalid freeform type or path count.");
        geometryOutline(el.customGeometry, el.frame.cx, el.frame.cy, el.adjustments);
        const value = geometryGuideValues(el.customGeometry, el.frame.cx, el.frame.cy, el.adjustments);
        for (const handle of el.customGeometry.handles) {
          handle.position.forEach(value);
          for (const control of handle.controls) {
            value(control.name);
            value(control.min);
            value(control.max);
            if ((handle.kind === "xy") !== (control.axis === "x" || control.axis === "y"))
              throw new Error("Invalid freeform adjustment axis.");
          }
        }
        for (const connection of el.customGeometry.connections) value(connection[2]);
      } catch (error) {
        return [
          {
            severity: "error",
            code: "invalid-custom-geometry",
            message: `Cannot evaluate the freeform: ${(error as Error).message}`,
            path: [...path, "customGeometry"],
          },
        ];
      }
    }
    return [];
  },
};
const names = ["Slide", "Fill", "PresetGeometry", "ShapeElement", "ImageElement", "TableCell", "TableElement"] as const;
const shapes = {
  BasicSlide: Core.Slide,
  BasicFill: Core.Fill,
  BasicPresetGeometry: Core.PresetGeometry,
  BasicShapeElement: Core.ShapeElement,
  BasicImageElement: Core.ImageElement,
  BasicTableCell: Core.TableCell,
  BasicTableElement: Core.TableElement,
  ...commonSchemaNames,
  Slide: S.Slide,
  Fill: S.Fill,
  PresetGeometry: S.PresetGeometry,
  ShapeElement: S.ShapeElement,
  ImageElement: S.ImageElement,
  TableCell: S.TableCell,
  TableElement: S.TableElement,
  CustomGeometry: S.CustomGeometry,
};
export const jsonSchemaOf = createSchemaWriter(shapes, Object.fromEntries(names.map((key) => [`Basic${key}`, key])));
const commands = new WeakMap<import("typebox").TSchema, import("typebox").TSchema>();
function commandSchema(schema: import("typebox").TSchema): import("typebox").TSchema {
  const cached = commands.get(schema);
  if (cached) return cached;
  const resolved = jsonSchemaOf(schema) as import("typebox").TSchema;
  commands.set(schema, resolved);
  return resolved;
}
/**
 * Office描画ビュー（解決済みの描画用の文書）のスキーマ。保存形式ではなく、保存は core のスキーマで行う。
 * 独立した版を持たず、core の SCHEMA_VERSION に連動する。
 */
export const deckJsonSchema = () => jsonSchemaOf(S.Deck, { id: `urn:ptica:office:schema:deck:v${Core.SCHEMA_VERSION}` });
export const templateSetJsonSchema = () =>
  jsonSchemaOf(S.TemplateSet, { id: `urn:ptica:office:schema:template-set:v${Core.TEMPLATE_SET_VERSION}` });

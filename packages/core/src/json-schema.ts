import type { TSchema } from "typebox";
import * as S from "./schema.ts";

type Json = null | boolean | number | string | Json[] | { [key: string]: Json };

/**
 * スキーマを、言語に依存しない JSON Schema（2020-12）の文書として返す。
 * 共通の型は $defs にまとめ、`#/$defs/<名前>` で参照する。
 */
export function deckJsonSchema(): Record<string, unknown> {
  return jsonSchemaOf(S.Deck, { id: `urn:ptica:schema:deck:v${S.SCHEMA_VERSION}` });
}

export function templateSetJsonSchema(): Record<string, unknown> {
  return jsonSchemaOf(S.TemplateSet, { id: `urn:ptica:schema:template-set:v${S.TEMPLATE_SET_VERSION}` });
}

/** Types collected in $defs and referenced from there. Primitive types stay inline so that the schema reads easily. */
export const commonSchemaNames: Readonly<Record<string, TSchema>> = {
  Metadata: S.Metadata,
  Color: S.Color,
  Fill: S.Fill,
  LineEnd: S.LineEnd,
  Line: S.Line,
  FontRef: S.FontRef,
  TextStyle: S.TextStyle,
  Inline: S.Inline,
  Spacing: S.Spacing,
  Bullet: S.Bullet,
  Paragraph: S.Paragraph,
  Autofit: S.Autofit,
  TextBody: S.TextBody,
  Frame: S.Frame,
  Role: S.Role,
  PresetGeometry: S.PresetGeometry,
  ShapeElement: S.ShapeElement,
  ImageElement: S.ImageElement,
  TableBorder: S.TableBorder,
  TableCell: S.TableCell,
  TableElement: S.TableElement,
  CustomElement: S.CustomElement,
  Slide: S.Slide,
  ImageAsset: S.ImageAsset,
  Theme: S.Theme,
};
/**
 * The JSON Schema writer of a model that replaces core types, such as the drawing form of the Office extension, with the
 * core types that its documents share by name. ModelValidation.commandSchema can use the writer.
 */
export function createSchemaWriter(
  shapes: Readonly<Record<string, TSchema>>,
  basicShapes: Readonly<Record<string, string>> = {},
  extraProps: readonly string[] = [],
  aliases: Readonly<Record<string, string>> = {},
) {
  let sharedCache: { byShape: Map<string, string>; keys: Set<string>; defs: Record<string, Json> } | undefined;
  /** 共通の型の形と、Cyclic から移した定義。スキーマは変わらないので1回だけ作る。呼び出し側は値を書き換えず、新しい値へ置き換える。 */
  function sharedShapes() {
    if (sharedCache) return sharedCache;
    const defs: Record<string, Json> = {};
    const byShape = new Map<string, string>();
    const keys = new Set<string>();
    for (const [name, definition] of Object.entries(shapes)) {
      const shape = hoistCyclicDefs(toJson(definition), defs);
      byShape.set(canonical(shape), name);
      keys.add(shapeKeys(shape as Record<string, Json>));
    }
    sharedCache = { byShape, keys, defs };
    return sharedCache;
  }

  /**
   * 任意の TypeBox のスキーマ（操作や LLM の tool の入力など）を、deckJsonSchema と同じ形の JSON Schema にする。
   * 文書の型（Paragraph・SlideElement など）は $defs にまとめる。
   */
  return function jsonSchemaOf(
    schema: TSchema,
    options: { id?: string; drawingProfile?: "basic" | "office" } = {},
  ): Record<string, unknown> {
    const basic = options.drawingProfile === "basic";
    const shared = sharedShapes();
    const defs: Record<string, Json> = { ...shared.defs };
    const { byShape } = shared;
    // 同じ部分木を親と子で繰り返し文字列化しない。呼び出し間では共有せず、入力の変更も反映する。
    const shapeCache = new WeakMap<object, string>();

    const replace = (node: Json, isDefRoot = false): Json => {
      if (Array.isArray(node)) return node.map((n) => replace(n));
      if (node === null || typeof node !== "object") return node;
      // キー構成が違えば共通型とは一致しない。大きなproperties等を比較用に文字列化しない。
      const original = isDefRoot || !shared.keys.has(shapeKeys(node)) ? undefined : byShape.get(canonical(node, shapeCache));
      const name = original && ((basic ? basicShapes : aliases)[original] ?? original);
      if (name) {
        if (!(name in defs)) {
          defs[name] = {}; // 自己参照に備えて先に登録する
          defs[name] = replace(hoistCyclicDefs(toJson(shapes[name]!), defs), true);
        }
        return { $ref: `#/$defs/${name}` };
      }
      return Object.fromEntries(
        Object.entries(node)
          .filter(([k]) => !basic || !extraProps.includes(k))
          .map(([k, v]) => [k, replace(v)]),
      );
    };

    const root = replace(hoistCyclicDefs(toJson(schema), defs), true) as Record<string, Json>;
    // Also replace shared types inside the definitions hoisted from Cyclic. A root without any reference keeps no
    // definitions, so the converted definitions would all be discarded; skip converting them.
    if (containsRef(root)) {
      for (const [name, def] of Object.entries(defs)) {
        if (!Object.hasOwn(shapes, name)) defs[name] = replace(def, true);
      }
    }
    const used = reachable(root, defs);
    return {
      $schema: "https://json-schema.org/draft/2020-12/schema",
      ...(options.id ? { $id: options.id } : {}),
      ...root,
      $defs: Object.fromEntries(
        Object.entries(defs)
          .filter(([name]) => used.has(name))
          .sort(([a], [b]) => a.localeCompare(b)),
      ),
    };
  };
}
export const jsonSchemaOf = createSchemaWriter(commonSchemaNames);

/** ルートから $ref でたどれる定義の名前。使わない定義を出力に含めないために使う。 */
function reachable(root: Json, defs: Record<string, Json>): Set<string> {
  const seen = new Set<string>();
  const visit = (node: Json): void => {
    if (node === null || typeof node !== "object") return;
    if (Array.isArray(node)) {
      for (const n of node) visit(n);
      return;
    }
    for (const [k, v] of Object.entries(node)) {
      if (k === "$ref" && typeof v === "string" && v.startsWith("#/$defs/")) {
        const name = v.slice("#/$defs/".length);
        if (!seen.has(name) && name in defs) {
          seen.add(name);
          visit(defs[name]!);
        }
      } else visit(v);
    }
  };
  visit(root);
  return seen;
}

function containsRef(node: Json): boolean {
  if (node === null || typeof node !== "object") return false;
  if (Array.isArray(node)) return node.some(containsRef);
  return Object.entries(node).some(([k, v]) => (k === "$ref" && typeof v === "string") || containsRef(v));
}

function toJson(schema: unknown): Json {
  return JSON.parse(JSON.stringify(schema)) as Json;
}

/** TypeBox の Cyclic が作る入れ子の $defs をルートに移し、名前だけの $ref を `#/$defs/` 形式にする。 */
function hoistCyclicDefs(node: Json, defs: Record<string, Json>): Json {
  if (Array.isArray(node)) return node.map((n) => hoistCyclicDefs(n, defs));
  if (node === null || typeof node !== "object") return node;
  const out: Record<string, Json> = {};
  const tuple = node.type === "array" && Array.isArray(node.items);
  for (const [k, v] of Object.entries(node)) {
    if (tuple && k === "items") {
      out.prefixItems = hoistCyclicDefs(v, defs);
      out.items = hoistCyclicDefs(node.additionalItems ?? true, defs);
    } else if (tuple && k === "additionalItems") {
      // TypeBoxのタプルは旧draft形式。公開する2020-12ではitemsへ移す。
    } else if (k === "$defs" && v && typeof v === "object" && !Array.isArray(v)) {
      for (const [name, def] of Object.entries(v)) {
        const { $id: _, ...rest } = hoistCyclicDefs(def, defs) as Record<string, Json>;
        defs[name] = rest;
      }
    } else if (k === "$ref" && typeof v === "string" && !v.startsWith("#")) {
      out[k] = `#/$defs/${v}`;
    } else {
      out[k] = hoistCyclicDefs(v, defs);
    }
  }
  return out;
}

function shapeKeys(node: Record<string, Json>): string {
  return Object.keys(node).sort().join("\0");
}

function canonical(node: Json, cache = new WeakMap<object, string>()): string {
  if (node === null || typeof node !== "object") return JSON.stringify(node);
  const previous = cache.get(node);
  if (previous !== undefined) return previous;
  const result = Array.isArray(node)
    ? `[${node.map((value) => canonical(value, cache)).join(",")}]`
    : `{${Object.keys(node)
        .sort()
        .map((key) => `${JSON.stringify(key)}:${canonical(node[key]!, cache)}`)
        .join(",")}}`;
  cache.set(node, result);
  return result;
}

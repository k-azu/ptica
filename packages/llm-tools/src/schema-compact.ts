// LLMへ見せるJSON Schemaを、検証の意味を変えずに短くする。検証は元のスキーマで行う。
// TypeBoxは列挙を {const} の anyOf で出し、共通の部品を使う箇所ごとに展開するため、そのままでは読む量が多い。

type Schema = Record<string, unknown>;
const isObject = (v: unknown): v is Schema => typeof v === "object" && v !== null && !Array.isArray(v);

/** 入れ子のanyOfを平らにし、文字列の定数だけのanyOfをenumにまとめる。 */
function simplify(node: unknown): unknown {
  if (Array.isArray(node)) return node.map(simplify);
  if (!isObject(node)) return node;
  const out = mapChildren(node, simplify);
  if (!Array.isArray(out.anyOf)) return out;
  const members = (out.anyOf as unknown[]).flatMap((m) =>
    isObject(m) && Array.isArray(m.anyOf) && Object.keys(m).length === 1 ? (m.anyOf as unknown[]) : [m],
  );
  const constant = (m: unknown) =>
    isObject(m) && typeof m.const === "string" && Object.keys(m).every((k) => k === "const" || k === "type" || k === "description");
  // 説明を持つ定数は、まとめると説明が消えるので残す。
  const plain = members.filter((m) => constant(m) && !(m as Schema).description);
  if (plain.length >= 2) {
    const values = plain.map((m) => (m as Schema).const as string);
    const rest = members.filter((m) => !plain.includes(m));
    const enumSchema = { type: "string", enum: values };
    const { anyOf: _, ...props } = out;
    return rest.length ? { ...props, anyOf: [enumSchema, ...rest] } : { ...props, ...enumSchema };
  }
  return { ...out, anyOf: members };
}

// Visit schema positions only. Property maps, enum values and examples are data, even when they look like schemas.
function mapChildren(schema: Schema, map: (child: Schema) => unknown): Schema {
  const child = (value: unknown) => (isObject(value) ? map(value) : value);
  return Object.fromEntries(
    Object.entries(schema).map(([key, value]) => {
      if (["properties", "patternProperties", "$defs", "dependentSchemas"].includes(key) && isObject(value))
        return [key, Object.fromEntries(Object.entries(value).map(([name, sub]) => [name, child(sub)]))];
      if (["anyOf", "oneOf", "allOf", "prefixItems"].includes(key) && Array.isArray(value)) return [key, value.map(child)];
      if (
        [
          "items",
          "additionalProperties",
          "contains",
          "not",
          "if",
          "then",
          "else",
          "propertyNames",
          "unevaluatedProperties",
          "unevaluatedItems",
        ].includes(key)
      )
        return [key, child(value)];
      return [key, value];
    }),
  );
}

// Share repeated subtrees inside recursive definitions too. Keep embedded resources and anchored schemas in their original scope.
function hoist(schema: Schema, minChars: number): Schema {
  const counts = new Map<string, number>();
  let scoped = false;
  function count(node: Schema): Schema {
    if (
      node.$id ||
      node.$anchor ||
      node.$dynamicAnchor ||
      (typeof node.$ref === "string" && node.$ref.startsWith("#/") && !/^#\/\$defs\/[^/]+$/u.test(node.$ref))
    )
      scoped = true;
    const key = JSON.stringify(node);
    if (key.length >= minChars) counts.set(key, (counts.get(key) ?? 0) + 1);
    mapChildren(node, count);
    return node;
  }
  mapChildren(schema, count);
  if (scoped) return schema;
  const shared: Schema = {};
  const names = new Map<string, string>();
  const existing = isObject(schema.$defs) ? schema.$defs : {};
  function replace(node: Schema): Schema {
    const key = JSON.stringify(node);
    const known = names.get(key);
    if (known) return { $ref: `#/$defs/${known}` };
    const compact = mapChildren(node, replace);
    if ((counts.get(key) ?? 0) < 2 || JSON.stringify(compact).length < minChars) return compact;
    let name = `Shared${names.size + 1}`;
    while (name in existing || name in shared) name += "_";
    names.set(key, name);
    shared[name] = compact;
    return { $ref: `#/$defs/${name}` };
  }
  const body = mapChildren(schema, replace);
  return names.size ? { ...body, $defs: { ...(isObject(body.$defs) ? body.$defs : {}), ...shared } } : body;
}

/** get_edit_schemaなどLLMへ見せるスキーマ。hoistは$refを使える場面だけ指定する。 */
export function compactSchema<T>(schema: T, options: { hoist?: boolean } = {}): T {
  const simple = simplify(schema) as Schema;
  return (options.hoist ? hoist(simple, 300) : simple) as T;
}

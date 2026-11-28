// LLMへ見せるJSON Schemaを、検証の意味を変えずに短くする。検証は元のスキーマで行う。
// TypeBoxは列挙を {const} の anyOf で出し、共通の部品を使う箇所ごとに展開するため、そのままでは読む量が多い。

type Schema = Record<string, unknown>;
const isObject = (v: unknown): v is Schema => typeof v === "object" && v !== null && !Array.isArray(v);

/** 入れ子のanyOfを平らにし、文字列の定数だけのanyOfをenumにまとめる。 */
function simplify(node: unknown): unknown {
  if (Array.isArray(node)) return node.map(simplify);
  if (!isObject(node)) return node;
  const out: Schema = Object.fromEntries(Object.entries(node).map(([k, v]) => [k, simplify(v)]));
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

/**
 * 2回以上現れる大きな部分スキーマを$defsへ移して$refで参照する。
 * 説明の文言まで同じものだけを共有するので、意味は変わらない。
 */
function hoist(schema: Schema, minChars: number): Schema {
  const counts = new Map<string, number>();
  const visit = (node: unknown, top: boolean) => {
    if (Array.isArray(node)) {
      for (const n of node) visit(n, false);
      return;
    }
    if (!isObject(node)) return;
    const key = JSON.stringify(node);
    if (!top && key.length >= minChars) counts.set(key, (counts.get(key) ?? 0) + 1);
    for (const [k, v] of Object.entries(node)) if (k !== "$defs") visit(v, false);
  };
  visit(schema, true);
  const shared = [...counts].filter(([, n]) => n >= 2).sort((a, b) => b[0].length - a[0].length);
  if (!shared.length) return schema;
  const defs: Schema = { ...(isObject(schema.$defs) ? schema.$defs : {}) };
  const names = new Map<string, string>();
  for (const [key] of shared) {
    // より大きな共有部品の中に含まれる部品は、外側をまとめれば重複しなくなる。
    if ([...names.keys()].some((outer) => outer.includes(key) && countIn(schema, outer) >= countIn(schema, key))) continue;
    let name = `Shared${names.size + 1}`;
    while (name in defs) name += "_";
    names.set(key, name);
  }
  const replace = (node: unknown, top: boolean): unknown => {
    if (Array.isArray(node)) return node.map((n) => replace(n, false));
    if (!isObject(node)) return node;
    const name = top ? undefined : names.get(JSON.stringify(node));
    if (name) return { $ref: `#/$defs/${name}` };
    return Object.fromEntries(Object.entries(node).map(([k, v]) => [k, k === "$defs" ? v : replace(v, false)]));
  };
  const body = replace(schema, true) as Schema;
  for (const [key, name] of names) defs[name] = replace(JSON.parse(key), true);
  return { ...body, $defs: defs };
}
function countIn(schema: Schema, key: string): number {
  return JSON.stringify(schema).split(key).length - 1;
}

/** get_edit_schemaなどLLMへ見せるスキーマ。hoistは$refを使える場面だけ指定する。 */
export function compactSchema<T>(schema: T, options: { hoist?: boolean } = {}): T {
  const simple = simplify(schema) as Schema;
  return (options.hoist ? hoist(simple, 300) : simple) as T;
}

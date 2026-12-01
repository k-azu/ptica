// Compile schema definitions into TypeScript validators that can run under a restrictive Content Security Policy.
// The schema generator calls schemaCheckCode() during `pnpm gen-schema`.

import { createRequire } from "node:module";
import { checkSchemas } from "../packages/core/src/check-schemas.ts";
import { jsonSchemaOf } from "../packages/core/src/json-schema.ts";

/** TypeBoxの公式コード生成を使い、CSPでevalが禁止されたホストにも同じ検証器を配る。 */
export async function schemaCheckCode(
  schemas: Record<string, (typeof checkSchemas)[string]> = checkSchemas,
  writer = jsonSchemaOf,
): Promise<string> {
  const require = createRequire(new URL("../packages/core/package.json", import.meta.url));
  const { Code } = await import(require.resolve("typebox/compile"));
  // 入口をまとめるとSlideElement・本文・テーマなどの再帰定義を一度だけ生成できる。
  // 生成器の内部の関数番号には依存せず、各入口には呼び出し側が値を1個だけ渡す。
  const result = Code(writer({ type: "object", properties: schemas }));
  const external = result.External.variables.map((value: unknown) => {
    if (!(value instanceof RegExp)) throw new Error("事前生成に未対応の外部検証値があります");
    return value.toString();
  });
  const body = result.Code.replace(/^import .+$/gm, "")
    .replace(/\/\/ @ts-ignore\n/g, "")
    .replace("let External = []", `const External = [${external.join(",")}]`)
    .replace(/^export function SetExternal.+$/gm, "")
    .replace("export function Check", "return function Check");
  const checks = Object.keys(schemas).map((name) => {
    const key = JSON.stringify(name);
    return `${key}: (value) => value !== undefined && check({ [${key}]: value })`;
  });
  return `// @ts-nocheck\n// 自動生成: pnpm gen-schema。手で変更しない。\nimport { Hashing } from "typebox/system";\nimport { Guard } from "typebox/guard";\nconst check = (() => {${body}\n})();\nexport const schemaChecks = {\n${checks.join(",\n")}\n};\n`;
}

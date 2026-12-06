// ホストのツールの入力。TypeBoxのスキーマを1つだけ書き、公開する定義（JSON Schema）と実行時の検査の両方に使う。
// 手書きの検査と公開定義が食い違うと、AIが定義どおりに送った入力を拒否したり、定義にない入力を受け付けたりする。
import { schemaErrors } from "@ptica/core/engine";
import type { Static, TSchema } from "typebox";
import { Value } from "typebox/value";
import { toolError } from "./tool-error.ts";

/** 公開する定義。TypeBoxのスキーマはJSON Schemaなので、内部の印を除いた値をそのまま渡す。 */
export const publicSchema = (schema: TSchema): Record<string, unknown> => JSON.parse(JSON.stringify(schema));

/** スキーマに合わなければ invalid-input の誤りにし、直す場所を diagnostics で示す。 */
export function checkInput<T extends TSchema>(schema: T, input: unknown, message: string): Static<T> {
  if (Value.Check(schema, input)) return input as Static<T>;
  throw toolError("invalid-input", message, { diagnostics: schemaErrors(schema, input, "invalid-input", []) });
}

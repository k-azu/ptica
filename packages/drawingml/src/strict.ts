import Type, { type TObjectOptions, type TProperties } from "typebox";

/**
 * 定義にないプロパティを拒否するオブジェクト。
 * LLM などの外部からの入力の誤り（綴りの違い、許可しない属性）を、適用する前に検出するため。
 * JSON Schema でも additionalProperties: false になり、tool 定義の strict モードにも使える。
 */
export function strictObject<P extends TProperties>(properties: P, options: TObjectOptions = {}) {
  return Type.Object(properties, { additionalProperties: false, ...options });
}

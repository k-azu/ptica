import { type JsonValue, sameJson } from "@ptica/core";
import type { View } from "vega";
import { varName } from "vega-lite";
import { type VegaLiteData, validateVegaLite } from "./index.ts";

type ObjectValue = Record<string, JsonValue>;
interface SignalState {
  signals?: Record<string, unknown>;
  subcontext?: SignalState[];
}
function object(value: unknown): value is ObjectValue {
  return !!value && typeof value === "object" && !Array.isArray(value);
}
function json(value: unknown): JsonValue {
  if (value instanceof Date) return value.getTime();
  if (value === null || typeof value === "string" || typeof value === "boolean") return value;
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (Array.isArray(value)) return value.map(json);
  if (object(value)) return Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, json(entry)]));
  throw new Error("表示状態に保存できない値があります");
}

/** 実行時の参照や画面座標ではなく、再描画できるパラメーターの初期値として保存する。 */
export function captureVegaLiteData(data: VegaLiteData, view: View): VegaLiteData {
  const next = structuredClone(data);
  const signals: SignalState = view.getState({ signals: () => true, data: () => false, recurse: true });
  const values = (name: string): unknown[] => {
    const found: unknown[] = [];
    const visit = (state: typeof signals) => {
      if (state.signals && Object.hasOwn(state.signals, name)) found.push(state.signals[name]);
      for (const child of state.subcontext ?? []) visit(child);
    };
    visit(signals);
    return found;
  };
  const visit = (spec: ObjectValue, repeated = false) => {
    const encoding = object(spec.encoding) ? spec.encoding : {};
    const faceted = repeated || "facet" in spec || "repeat" in spec || ["row", "column", "facet"].some((key) => key in encoding);
    const compound = faceted || ["concat", "hconcat", "vconcat"].some((key) => key in spec);
    if (Array.isArray(spec.params))
      for (const param of spec.params) {
        if (!object(param) || typeof param.name !== "string" || param.expr !== undefined) continue;
        if (["width", "height", "padding", "autosize", "background", "cursor"].includes(param.name)) continue;
        const name = varName(param.name);
        if (param.select === undefined) {
          const current = values(param.name)
            .filter((value) => value !== undefined)
            .map(json);
          if (!current.length) throw new Error(`パラメーターの状態を取得できません: ${param.name}`);
          if (current.some((value) => !sameJson(value, current[0])))
            throw new Error(`ビューごとに異なるパラメーターは保存できません: ${param.name}`);
          param.value = current[0]!;
          continue;
        }
        const selection = object(param.select) ? param.select : { type: param.select };
        // ホバー連動の選択はマウスが離れると変わるため、この保存機能では固定しない。
        if (selection.type === "point" && /(?:mouse|pointer)(?:over|enter|move)/.test(JSON.stringify(selection.on ?? ""))) continue;
        const entries = view.data(`${name}_store`) as {
          unit?: string;
          fields?: { field: string; channel?: string; type: string }[];
          values?: unknown[];
        }[];
        if (!entries.length) {
          // 初期値から推定された投影は、選択を解除しても維持する。
          if (param.value !== undefined && !selection.fields && !selection.encodings) {
            const projection = values(`${name}_tuple_fields`).find(Array.isArray) as { field: string; channel?: string }[] | undefined;
            if (projection?.length) {
              const encodings = [...new Set(projection.flatMap((field) => (field.channel ? [field.channel] : [])))];
              const fields = [...new Set(projection.filter((field) => !field.channel).map((field) => field.field))];
              param.select = { ...selection, ...(encodings.length ? { encodings } : {}), ...(fields.length ? { fields } : {}) };
            }
          }
          delete param.value;
          continue;
        }
        if (compound || new Set(entries.map((entry) => entry.unit)).size > 1)
          throw new Error(`複数ビューにまたがる選択状態は保存できません: ${param.name}`);
        const mapped = entries.map((entry) => {
          if (!entry.fields?.length || !entry.values || entry.fields.length !== entry.values.length)
            throw new Error(`点選択を保存するにはselect.fieldsまたはselect.encodingsを指定してください: ${param.name}`);
          return Object.fromEntries(
            entry.fields.map((field, index) => {
              if (field.field === "_vgsid_" || (selection.type === "point" && field.type !== "E"))
                throw new Error(`この点選択は初期値として保存できません: ${param.name}`);
              return [field.channel ?? field.field, json(entry.values![index])];
            }),
          );
        });
        if (selection.type === "interval") {
          if (mapped.length !== 1) throw new Error(`複数の選択範囲は保存できません: ${param.name}`);
          param.value = mapped[0]!;
        } else {
          // 初期値から投影フィールドが再推定されないよう、明示された投影を要求する。
          if (!selection.fields && !selection.encodings)
            throw new Error(`点選択を保存するにはselect.fieldsまたはselect.encodingsを指定してください: ${param.name}`);
          param.value = mapped;
        }
      }
    for (const key of ["layer", "concat", "hconcat", "vconcat"]) {
      const children = spec[key];
      if (Array.isArray(children)) for (const child of children) if (object(child)) visit(child, faceted);
    }
    if (object(spec.spec)) visit(spec.spec, faceted);
  };
  visit(next.spec);
  const errors = validateVegaLite(next as unknown as JsonValue);
  if (errors.length) throw new Error(errors.join(" / "));
  return next;
}

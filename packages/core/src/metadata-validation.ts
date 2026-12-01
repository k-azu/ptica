import type { Diagnostic } from "./validate.ts";

/** JSONへの保存時に値が変わるインスタンス・循環・疎な配列を拒否する。 */
function isJson(value: unknown, ancestors = new Set<object>(), depth = 0): boolean {
  if (value === null || typeof value === "string" || typeof value === "boolean") return true;
  if (typeof value === "number") return Number.isFinite(value);
  if (typeof value !== "object" || depth > 128 || ancestors.has(value)) return false;
  const array = Array.isArray(value);
  if (!array && Object.getPrototypeOf(value) !== Object.prototype && Object.getPrototypeOf(value) !== null) return false;
  const keys = Reflect.ownKeys(value).filter((key) => !array || key !== "length");
  if (array && (keys.length !== value.length || keys.some((key, i) => key !== String(i)))) return false;
  ancestors.add(value);
  const valid = keys.every((key) => {
    const property = Object.getOwnPropertyDescriptor(value, key)!;
    return typeof key === "string" && property.enumerable && "value" in property && isJson(property.value, ancestors, depth + 1);
  });
  ancestors.delete(value);
  return valid;
}

/** 文書や操作の構造だけをたどる。本文や利用側のキーを文書の構造と解釈しない。 */
export function metadataErrors(input: unknown, prefix: (string | number)[] = []): Diagnostic[] {
  const out: Diagnostic[] = [];
  const visited = new WeakSet<object>();
  const visit = (value: unknown, path: (string | number)[]): void => {
    if (value === null || typeof value !== "object" || visited.has(value)) return;
    visited.add(value);
    if (Array.isArray(value)) {
      value.forEach((item, i) => {
        visit(item, [...path, i]);
      });
      return;
    }
    const record = value as Record<string, unknown>;
    if (Object.hasOwn(record, "metadata") && !isJson(record.metadata))
      out.push({
        severity: "error",
        code: "invalid-metadata",
        message: "Metadata must be JSON with at most 128 levels. Cycles and class instances are unsupported.",
        path: [...path, "metadata"],
      });
    for (const key of ["extension", "geometryExtension"]) {
      const slot = record[key];
      if (slot && typeof slot === "object" && "data" in slot && !isJson(slot.data))
        out.push({
          severity: "error",
          code: "invalid-property-extension",
          message: "Extension data must be serializable as JSON.",
          path: [...path, key, "data"],
        });
    }
    for (const key of [
      "fill",
      "background",
      "slides",
      "sections",
      "elements",
      "children",
      "rows",
      "columns",
      "cells",
      "masters",
      "masterLayouts",
      "props",
      "slide",
      "element",
    ])
      if (Object.hasOwn(record, key)) visit(record[key], [...path, key]);
  };
  visit(input, prefix);
  return out;
}

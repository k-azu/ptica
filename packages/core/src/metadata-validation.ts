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

/**
 * Where a JSON value first contains itself, relative to the value, or undefined. A value that appears in several places
 * without containing itself is not a cycle. `finished` holds the values already searched.
 */
function cycleIn(value: unknown, ancestors = new Set<object>(), finished = new WeakSet<object>()): (string | number)[] | undefined {
  if (value === null || typeof value !== "object") return undefined;
  if (ancestors.has(value)) return [];
  if (finished.has(value)) return undefined;
  ancestors.add(value);
  try {
    if (Array.isArray(value)) {
      for (const [i, item] of value.entries()) {
        const at = cycleIn(item, ancestors, finished);
        if (at) return [i, ...at];
      }
    } else
      for (const [key, item] of Object.entries(value)) {
        const at = cycleIn(item, ancestors, finished);
        if (at) return [key, ...at];
      }
    finished.add(value);
    return undefined;
  } finally {
    ancestors.delete(value);
  }
}

const cyclic = (path: (string | number)[]): Diagnostic => ({
  severity: "error",
  code: "cyclic-reference",
  message: "The value refers to itself. Pass data without cycles, such as data parsed from JSON.",
  path,
});

/**
 * Walk only the structure of a document or of operations, so that text and the keys of hosts are never read as
 * structure. Reports invalid metadata and extension data, and values that contain themselves, before the schema checks
 * recurse into them.
 */
export function metadataErrors(input: unknown, prefix: (string | number)[] = []): Diagnostic[] {
  const out: Diagnostic[] = [];
  const visited = new WeakSet<object>();
  const ancestors = new Set<object>();
  const visit = (value: unknown, path: (string | number)[]): void => {
    if (value === null || typeof value !== "object") return;
    if (ancestors.has(value)) {
      out.push(cyclic(path));
      return;
    }
    if (visited.has(value)) return;
    visited.add(value);
    ancestors.add(value);
    if (Array.isArray(value)) for (const [i, item] of value.entries()) visit(item, [...path, i]);
    else visitRecord(value as Record<string, unknown>, path);
    ancestors.delete(value);
  };
  const visitRecord = (record: Record<string, unknown>, path: (string | number)[]): void => {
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
    // Extension data is JSON of any depth. Find only cycles in it, and leave its shape to the schema.
    const findCycle = (value: unknown, at: (string | number)[]) => {
      const inner = cycleIn(value);
      if (inner) out.push(cyclic([...path, ...at, ...inner]));
    };
    if (record.type === "custom" || record.type === "setCustomData") findCycle(record.data, ["data"]);
    if (record.binding && typeof record.binding === "object") findCycle((record.binding as { data?: unknown }).data, ["binding", "data"]);
    for (const key of [
      "deck",
      "layout",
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

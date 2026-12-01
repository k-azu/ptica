import { PptxImportError } from "./diagnostics.ts";
import { targetPart } from "./paths.ts";
import { elements, NS, requiredAttribute, transitionalName, type XmlNode } from "./xml.ts";

export interface PackageRelationship {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

export function readRelationships(root: XmlNode, source: string): Map<string, PackageRelationship> {
  if (root.namespace !== NS.packageRelationships || root.name !== "Relationships")
    throw new PptxImportError("invalid-relationships", "Invalid relationships root element.", source);
  const result = new Map<string, PackageRelationship>();
  for (const node of elements(root)) {
    if (node.namespace !== NS.packageRelationships || node.name !== "Relationship")
      throw new PptxImportError("invalid-relationships", "Invalid element in a relationships part.", source);
    const id = requiredAttribute(node, "Id", source),
      // Strict形式の関係の種類は、Transitionalの同じ意味の種類へ読み替える。
      type = transitionalName(requiredAttribute(node, "Type", source)) ?? requiredAttribute(node, "Type", source),
      rawTarget = requiredAttribute(node, "Target", source);
    if (result.has(id)) throw new PptxImportError("duplicate-relationship", `Duplicate relationship ID: ${id}`, source);
    const mode = node.attributes.TargetMode ?? "Internal";
    if (mode !== "Internal" && mode !== "External")
      throw new PptxImportError("invalid-relationships", "Invalid relationship TargetMode.", source);
    result.set(id, { id, type, target: mode === "External" ? rawTarget : targetPart(source, rawTarget), external: mode === "External" });
  }
  return result;
}

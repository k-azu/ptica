import { toXmlText } from "@ptica/drawingml";
import { OperationError } from "./apply.ts";
import { type Deck, SCHEMA_VERSION, type ShapeElement } from "./drawing-view.ts";
import { metadataErrors } from "./metadata-validation.ts";
import { copyJson } from "./snapshot.ts";
import { type Diagnostic, validateDeck } from "./validate.ts";

/**
 * Read a document of v1 to the current version into the current schema. Neither the input nor a future version is changed.
 * Saving accepted a shape attached to an image that is not beside it until validation checked attachments, so reading
 * removes such an attachment instead of refusing the document, and passes a warning for each to onRepair.
 */
export function migrateDeck(input: unknown, validate = validateDeck, onRepair?: (warning: Diagnostic) => void): Deck {
  if (
    !input ||
    typeof input !== "object" ||
    !("schemaVersion" in input) ||
    typeof input.schemaVersion !== "number" ||
    ![1, 2, 3, 4, 5, 6, 7, 8, SCHEMA_VERSION].includes(input.schemaVersion)
  )
    throw new OperationError("unsupported-schema-version", "Unsupported document schema version.");
  if (input.schemaVersion === SCHEMA_VERSION) {
    const errors = validate(input).filter((d) => d.severity === "error");
    return errors.length ? repaired(input, errors, onRepair) : copyJson(input as Deck);
  }
  const invalidMetadata = metadataErrors(input);
  if (invalidMetadata.length)
    throw new OperationError("invalid-document", `Invalid document: ${invalidMetadata.map((d) => d.message).join(" / ")}`);
  const next = copyJson(input) as Record<string, unknown>;
  const used = new Set<string>();
  const collect = (value: unknown): void => {
    if (!value || typeof value !== "object") return;
    if ("id" in value && typeof value.id === "string") used.add(value.id);
    for (const [key, child] of Object.entries(value)) if (key !== "metadata") collect(child);
  };
  collect(next);
  const id = (base: string) => {
    let candidate = base,
      n = 0;
    while (used.has(candidate)) candidate = `${base}-${++n}`;
    used.add(candidate);
    return candidate;
  };
  const visit = (value: unknown): void => {
    if (!value || typeof value !== "object") return;
    const item = value as Record<string, unknown>;
    if (Number(input.schemaVersion) < 8 && item.type === "shape" && "attachedTo" in item)
      throw new OperationError("invalid-document", "Legacy documents cannot contain image attachments.");
    if (Number(input.schemaVersion) < 6 && item.type === "shape" && "connectorPath" in item)
      throw new OperationError("invalid-document", "Legacy documents cannot contain polyline vertex paths.");
    if (Number(input.schemaVersion) < 3 && item.type === "custom")
      throw new OperationError("invalid-document", "Legacy documents cannot contain custom elements.");
    if (Number(input.schemaVersion) < 5 && item.type === "custom" && "textSlots" in item)
      throw new OperationError("invalid-document", "Legacy documents cannot contain named text slots.");
    if (input.schemaVersion === 1 && item.type === "table")
      throw new OperationError("invalid-document", "Version 1 cannot contain tables.");
    if (Number(input.schemaVersion) < 3 && item.type === "table") {
      if ("rows" in item || "columns" in item || !Array.isArray(item.rowHeights) || !Array.isArray(item.columnWidths))
        throw new OperationError("invalid-document", "Invalid row or column definition in a legacy table.");
      const prefix = String(item.id).slice(0, 100);
      item.rows = item.rowHeights.map((height, i) => ({ id: id(`${prefix}.row${i}`), height }));
      item.columns = item.columnWidths.map((width, i) => ({ id: id(`${prefix}.col${i}`), width }));
      delete item.rowHeights;
      delete item.columnWidths;
    }
    // 拡張データのJSONは文書構造ではないため、予約語が含まれていても解釈しない。
    if (item.type !== "custom") for (const [key, child] of Object.entries(item)) if (key !== "metadata") visit(child);
  };
  visit(next);
  if (Number(input.schemaVersion) < 9) {
    for (const asset of Array.isArray(next.assets) ? next.assets : [])
      if (asset && typeof asset === "object" && (asset.id === "." || asset.id === ".."))
        throw new OperationError("invalid-document", `Invalid document: the image ID "${asset.id}" cannot name a file.`);
    xmlTexts(next);
  }
  next.schemaVersion = SCHEMA_VERSION;
  const errors = validate(next).filter((d) => d.severity === "error");
  return errors.length ? repaired(next, errors, onRepair) : (next as unknown as Deck);
}

/**
 * Copy a document that validation refused only for attachments, without those attachments. Throw any other error before
 * copying, since an object from code can contain itself.
 */
function repaired(input: object, errors: Diagnostic[], onRepair?: (warning: Diagnostic) => void): Deck {
  if (errors.some((d) => d.code !== "invalid-attachment"))
    throw new OperationError("invalid-document", `Invalid document: ${errors.map((d) => d.message).join(" / ")}`);
  const deck = copyJson(input);
  for (const { code, path } of errors) {
    const shape = path.slice(0, -1).reduce<unknown>((node, key) => (node as Record<string | number, unknown>)[key], deck) as ShapeElement;
    const message = `Removed the attachment to an image not found at the same level: ${shape.attachedTo!.elementId}`;
    onRepair?.({ severity: "warning", code, message, path });
    delete shape.attachedTo;
  }
  return deck as Deck;
}

/**
 * Since v9, the strings of a document exclude the characters XML 1.0 cannot represent and lone surrogates, so replace
 * them with U+FFFD in older documents. Removing them could leave a required name empty. Extension data, metadata and
 * image URIs are not written to PPTX as text and keep theirs.
 */
function xmlTexts(value: unknown): void {
  if (!value || typeof value !== "object") return;
  const item = value as Record<string, unknown>;
  for (const [key, child] of Object.entries(item)) {
    // A custom element names its text slots, so a slot named "metadata" or "uri" holds text like any other.
    if (key === "textSlots" && "dataVersion" in item && child && typeof child === "object") {
      for (const body of Object.values(child)) xmlTexts(body);
      continue;
    }
    if (key === "metadata" || key === "uri" || ("dataVersion" in item && key === "data")) continue;
    if (typeof child === "string") item[key] = toXmlText(child);
    else xmlTexts(child);
  }
}

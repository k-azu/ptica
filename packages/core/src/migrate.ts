import { type Deck, SCHEMA_VERSION } from "./drawing-view.ts";
import { metadataErrors } from "./metadata-validation.ts";
import { copyJson } from "./snapshot.ts";
import { validateDeck } from "./validate.ts";

/** v1/v2の行列へIDを付け、現行スキーマで表現できる文書を読み込む。入力・未来版は書き換えない。 */
export function migrateDeck(input: unknown, validate = validateDeck): Deck {
  if (
    !input ||
    typeof input !== "object" ||
    !("schemaVersion" in input) ||
    ![1, 2, 3, 4, 5, 6, 7, SCHEMA_VERSION].includes(Number(input.schemaVersion))
  )
    throw new Error("Unsupported document schema version.");
  if (typeof input.schemaVersion !== "number") throw new Error("Unsupported document schema version.");
  if (input.schemaVersion === SCHEMA_VERSION) {
    const errors = validate(input).filter((d) => d.severity === "error");
    if (errors.length) throw new Error(`Invalid document: ${errors.map((d) => d.message).join(" / ")}`);
    return copyJson(input as Deck);
  }
  const invalidMetadata = metadataErrors(input);
  if (invalidMetadata.length) throw new Error(`Invalid document: ${invalidMetadata.map((d) => d.message).join(" / ")}`);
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
      throw new Error("Legacy documents cannot contain image attachments.");
    if (Number(input.schemaVersion) < 6 && item.type === "shape" && "connectorPath" in item)
      throw new Error("Legacy documents cannot contain polyline vertex paths.");
    if (Number(input.schemaVersion) < 3 && item.type === "custom") throw new Error("Legacy documents cannot contain custom elements.");
    if (Number(input.schemaVersion) < 5 && item.type === "custom" && "textSlots" in item)
      throw new Error("Legacy documents cannot contain named text slots.");
    if (Number(input.schemaVersion) < 4 && item.type === "custom" && "fallback" in item)
      throw new Error("Legacy documents cannot contain fallback image metadata.");
    if (input.schemaVersion === 1 && item.type === "table") throw new Error("Version 1 cannot contain tables.");
    if (Number(input.schemaVersion) < 3 && item.type === "table") {
      if ("rows" in item || "columns" in item || !Array.isArray(item.rowHeights) || !Array.isArray(item.columnWidths))
        throw new Error("Invalid row or column definition in a legacy table.");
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
  next.schemaVersion = SCHEMA_VERSION;
  const errors = validate(next).filter((d) => d.severity === "error");
  if (errors.length) throw new Error(`Invalid document: ${errors.map((d) => d.message).join(" / ")}`);
  return next as unknown as Deck;
}

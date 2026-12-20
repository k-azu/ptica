import { toXmlText } from "@ptica/drawingml";
import { OperationError } from "./apply.ts";
import { type Deck, SCHEMA_VERSION, type ShapeElement } from "./drawing-view.ts";
import { uniqueId } from "./element-traits.ts";
import { metadataErrors } from "./metadata-validation.ts";
import { copyJson } from "./snapshot.ts";
import { type Diagnostic, validateDeck } from "./validate.ts";

type Item = Record<string, unknown>;

/**
 * What changes from one schema version to the next. `item` runs on each object of a copy of the document, except
 * metadata and the data of custom elements, and refuses what the version could not hold or converts it. `deck` then
 * changes the whole copy.
 */
interface Migration {
  item?: (item: Item, newId: (base: string) => string) => void;
  deck?: (deck: Item) => void;
}

const legacy = (what: string) => new OperationError("invalid-document", `Legacy documents cannot contain ${what}.`);

/**
 * How a document of each earlier schema version is read: the migration to the next version, or "unsupported" when
 * documents of that version and of every version before it no longer open. Raising SCHEMA_VERSION needs an entry for the
 * version before it (migrate.integration.test.ts checks), and a pull request that stops a version from opening says so.
 */
export const MIGRATIONS: Readonly<Record<number, Migration | "unsupported">> = {
  1: {
    item: (item) => {
      if (item.type === "table") throw new OperationError("invalid-document", "Version 1 cannot contain tables.");
    },
  },
  2: {
    item: (item, newId) => {
      if (item.type === "custom") throw legacy("custom elements");
      if (item.type !== "table") return;
      if ("rows" in item || "columns" in item || !Array.isArray(item.rowHeights) || !Array.isArray(item.columnWidths))
        throw new OperationError("invalid-document", "Invalid row or column definition in a legacy table.");
      const prefix = String(item.id).slice(0, 100);
      item.rows = item.rowHeights.map((height, i) => ({ id: newId(`${prefix}.row${i}`), height }));
      item.columns = item.columnWidths.map((width, i) => ({ id: newId(`${prefix}.col${i}`), width }));
      delete item.rowHeights;
      delete item.columnWidths;
    },
  },
  3: {},
  4: {
    item: (item) => {
      if (item.type === "custom" && "textSlots" in item) throw legacy("named text slots");
    },
  },
  5: {
    item: (item) => {
      if (item.type === "shape" && "connectorPath" in item) throw legacy("polyline vertex paths");
    },
  },
  6: {},
  7: {
    item: (item) => {
      if (item.type === "shape" && "attachedTo" in item) throw legacy("image attachments");
    },
  },
  8: {
    deck: (deck) => {
      for (const asset of Array.isArray(deck.assets) ? deck.assets : [])
        if (asset && typeof asset === "object" && (asset.id === "." || asset.id === ".."))
          throw new OperationError("invalid-document", `Invalid document: the image ID "${asset.id}" cannot name a file.`);
      xmlTexts(deck);
    },
  },
};

/** The migrations that bring a document of the version to the current one, in order. Empty for the current version. */
function migrationsFrom(version: unknown): Migration[] {
  const unsupported = () => new OperationError("unsupported-schema-version", "Unsupported document schema version.");
  if (typeof version !== "number" || !Number.isInteger(version) || version < 1 || version > SCHEMA_VERSION) throw unsupported();
  const migrations: Migration[] = [];
  for (let from = version; from < SCHEMA_VERSION; from++) {
    const migration = MIGRATIONS[from];
    if (typeof migration !== "object") throw unsupported();
    migrations.push(migration);
  }
  return migrations;
}

/**
 * Read a document of an earlier version (MIGRATIONS) or the current one into the current schema. Neither the input nor a
 * future version is changed. Saving accepted a shape attached to an image that is not beside it until validation checked
 * attachments, so reading removes such an attachment instead of refusing the document, and passes a warning for each to
 * onRepair.
 */
export function migrateDeck(input: unknown, validate = validateDeck, onRepair?: (warning: Diagnostic) => void): Deck {
  const migrations = migrationsFrom(input && typeof input === "object" && "schemaVersion" in input ? input.schemaVersion : undefined);
  if (!migrations.length) {
    const errors = validate(input).filter((d) => d.severity === "error");
    return errors.length ? repaired(input as object, errors, onRepair) : copyJson(input as Deck);
  }
  const invalidMetadata = metadataErrors(input);
  if (invalidMetadata.length)
    throw new OperationError("invalid-document", `Invalid document: ${invalidMetadata.map((d) => d.message).join(" / ")}`);
  const next = copyJson(input) as Item;
  const used = new Set<string>();
  const collect = (value: unknown): void => {
    if (!value || typeof value !== "object") return;
    if ("id" in value && typeof value.id === "string") used.add(value.id);
    for (const [key, child] of Object.entries(value)) if (key !== "metadata") collect(child);
  };
  collect(next);
  const newId = (base: string) => uniqueId(used, (n) => (n ? `${base}-${n}` : base));
  const items = migrations.flatMap((migration) => migration.item ?? []);
  const visit = (value: unknown): void => {
    if (!value || typeof value !== "object") return;
    const item = value as Item;
    for (const migrate of items) migrate(item, newId);
    // Extension data is JSON, not document structure, so the names in it are not read as such.
    if (item.type !== "custom") for (const [key, child] of Object.entries(item)) if (key !== "metadata") visit(child);
  };
  if (items.length) visit(next);
  for (const migration of migrations) migration.deck?.(next);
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

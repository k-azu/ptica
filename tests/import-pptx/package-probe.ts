import { openPptxPackage } from "../../packages/ooxml/src/import/index.ts";
import { inspect, newInventory } from "./inventory.ts";

export function packageInventory(bytes: Uint8Array) {
  const pkg = openPptxPackage(bytes);
  const app = [...pkg.relationships("").values()].find(
    (rel) => rel.type === "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" && !rel.external,
  );
  const appRoot = app && pkg.archive.has(app.target) ? pkg.xml(app.target) : undefined;
  const inventory = newInventory();
  for (const part of pkg.metadataParts.toSorted()) inspect(pkg.xml(part), part, inventory);
  if (appRoot) inspect(appRoot, app!.target, inventory);
  inventory.xmlBytes = pkg.archive.stats.expandedBytes;
  return inventory;
}

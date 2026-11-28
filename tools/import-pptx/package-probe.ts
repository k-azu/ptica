import { openPptxPackage } from "../../packages/ooxml/src/import/index.ts";
import { inspect, newInventory } from "./inventory.ts";
import type { ProbeResult } from "./probe.ts";

export function packageProbe(bytes: Uint8Array): ProbeResult {
  const start = performance.now();
  const pkg = openPptxPackage(bytes);
  const app = [...pkg.relationships("").values()].find(
    (rel) => rel.type === "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" && !rel.external,
  );
  const appRoot = app && pkg.archive.has(app.target) ? pkg.xml(app.target) : undefined;
  const loaded = performance.now();
  const inventory = newInventory();
  for (const part of pkg.metadataParts.toSorted()) inspect(pkg.xml(part), part, inventory);
  if (appRoot) inspect(appRoot, app!.target, inventory);
  inventory.xmlBytes = pkg.archive.stats.expandedBytes;
  return {
    mode: "package",
    inventory,
    archive: {
      files: pkg.archive.stats.entries,
      expandedBytes: pkg.archive.stats.declaredBytes,
      selectedBytes: pkg.archive.stats.expandedBytes,
      selectedFiles: pkg.archive.stats.reads,
    },
    timing: { packageMs: loaded - start, inspectMs: performance.now() - loaded, totalMs: performance.now() - start },
    packageStats: { ...pkg.stats, metadataParts: pkg.metadataParts.length, diagnostics: pkg.diagnostics.items.length },
  };
}

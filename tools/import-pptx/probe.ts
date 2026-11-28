import { strFromU8, unzipSync } from "fflate";
import { type Inventory, inspect, newInventory } from "./inventory.ts";
import { packageProbe } from "./package-probe.ts";
import { parseCompact, parseSaxes, parseXml } from "./xml.ts";

export const LIMITS = {
  compressedBytes: 100 * 1024 * 1024,
  expandedBytes: 256 * 1024 * 1024,
  xmlPartBytes: 16 * 1024 * 1024,
  files: 10000,
};
export const MODES = ["all-saxes", "xml-saxes", "xml-ordered", "xml-compact", "package"] as const;
export type Mode = (typeof MODES)[number];
export const isXml = (name: string) => name.endsWith(".xml") || name.endsWith(".rels");

/** 固定した評価資料専用。実際の展開量で中断するP1の入力防御を代替しない。 */
export function extract(bytes: Uint8Array, xmlOnly: boolean, limits = LIMITS) {
  if (bytes.length > limits.compressedBytes) throw new Error("圧縮サイズの上限を超えています");
  const names = new Set<string>();
  let expandedBytes = 0;
  let selectedBytes = 0;
  const parts = unzipSync(bytes, {
    filter(file) {
      if (names.has(file.name)) throw new Error(`ZIP内のパスが重複しています: ${file.name}`);
      names.add(file.name);
      expandedBytes += file.originalSize;
      if (names.size > limits.files || expandedBytes > limits.expandedBytes) throw new Error("ZIPの宣言サイズ・件数が上限を超えています");
      if (isXml(file.name) && file.originalSize > limits.xmlPartBytes) throw new Error("XML部品のサイズが上限を超えています");
      const selected = !xmlOnly || isXml(file.name);
      if (selected) selectedBytes += file.originalSize;
      return selected;
    },
  });
  return { parts, files: names.size, expandedBytes, selectedBytes, selectedFiles: Object.keys(parts).length };
}

export type { Inventory } from "./inventory.ts";
export interface ProbeResult {
  mode: Mode;
  inventory: Inventory | null;
  archive: { files: number; expandedBytes: number; selectedBytes: number; selectedFiles: number };
  timing: Record<string, number>;
  packageStats?: { xmlParses: number; relationshipParses: number; metadataParts: number; diagnostics: number };
}

export function probe(bytes: Uint8Array, mode: Mode = "xml-saxes"): ProbeResult {
  if (mode === "package") return packageProbe(bytes);
  const start = performance.now();
  const archive = extract(bytes, mode !== "all-saxes");
  const extracted = performance.now();
  const inventory = newInventory();
  let parseMs = 0;
  let inspectMs = 0;
  for (const name of Object.keys(archive.parts).sort()) {
    if (!isXml(name)) continue;
    const xml = strFromU8(archive.parts[name]!);
    inventory.xmlBytes += archive.parts[name]!.length;
    const before = performance.now();
    if (mode === "xml-compact") {
      parseCompact(xml);
      parseMs += performance.now() - before;
      continue;
    }
    const root = mode.endsWith("saxes") ? parseSaxes(xml) : parseXml(xml);
    parseMs += performance.now() - before;
    const inspectStart = performance.now();
    inspect(root, name, inventory);
    inspectMs += performance.now() - inspectStart;
  }
  return {
    mode,
    inventory: mode === "xml-compact" ? null : inventory,
    archive: {
      files: archive.files,
      expandedBytes: archive.expandedBytes,
      selectedBytes: archive.selectedBytes,
      selectedFiles: archive.selectedFiles,
    },
    timing: { extractMs: extracted - start, parseMs, inspectMs, totalMs: performance.now() - start },
  };
}

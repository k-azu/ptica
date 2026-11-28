import { strFromU8, unzipSync } from "fflate";
import { inspect, newInventory } from "./inventory.ts";

export { packageInventory } from "./package-probe.ts";

import { parseSaxes } from "./xml.ts";

export const LIMITS = {
  compressedBytes: 100 * 1024 * 1024,
  expandedBytes: 256 * 1024 * 1024,
  xmlPartBytes: 16 * 1024 * 1024,
  files: 10000,
};
export const isXml = (name: string) => name.endsWith(".xml") || name.endsWith(".rels");

/** 固定した評価資料専用。実際の展開量で中断するP1の入力防御を代替しない。 */
export function extract(bytes: Uint8Array, limits = LIMITS) {
  if (bytes.length > limits.compressedBytes) throw new Error("圧縮サイズの上限を超えています");
  const names = new Set<string>();
  let expandedBytes = 0;
  const parts = unzipSync(bytes, {
    filter(file) {
      if (names.has(file.name)) throw new Error(`ZIP内のパスが重複しています: ${file.name}`);
      names.add(file.name);
      expandedBytes += file.originalSize;
      if (names.size > limits.files || expandedBytes > limits.expandedBytes) throw new Error("ZIPの宣言サイズ・件数が上限を超えています");
      if (isXml(file.name) && file.originalSize > limits.xmlPartBytes) throw new Error("XML部品のサイズが上限を超えています");
      return isXml(file.name);
    },
  });
  return parts;
}

export function sourceInventory(bytes: Uint8Array) {
  const parts = extract(bytes);
  const inventory = newInventory();
  for (const name of Object.keys(parts).sort()) {
    const part = parts[name]!;
    inventory.xmlBytes += part.length;
    inspect(parseSaxes(strFromU8(part)), name, inventory);
  }
  return inventory;
}

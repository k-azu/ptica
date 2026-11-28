import { strToU8, type Zippable, zipSync } from "fflate";

export function zipFixture(parts: Iterable<[string, string | Uint8Array]>): Uint8Array {
  const files: Zippable = {};
  // ZIP stores local calendar fields without an offset. Fix those fields in every time zone.
  const mtime = new Date(1980, 0, 1);
  for (const [name, data] of parts) files[name] = [typeof data === "string" ? strToU8(data) : data, { mtime }];
  return zipSync(files, { level: 6 });
}

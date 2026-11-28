// フォントファイル（TTF・OTF・TTC）から、行の配置に関わる寸法を読む。
// PowerPoint（Windows）が使う OS/2 の usWin の値と、ブラウザが使いうる sTypo・hhea の値を並べて、
// ブラウザが報告する寸法（Canvas の fontBoundingBox）がどれに当たるかを確かめるために使う。
//
// usage: node tools/visual/font-tables.ts <font files...>   → 標準出力に JSON
import { readFileSync } from "node:fs";
import { basename } from "node:path";

export interface FaceMetrics {
  file: string;
  /** 名前テーブルのファミリー名（nameID 1 と 16、全言語）。 */
  families: string[];
  subfamily: string;
  unitsPerEm: number;
  /** em 単位（unitsPerEm で割った値）。descent は正の値。 */
  win: { ascent: number; descent: number };
  typo: { ascent: number; descent: number; lineGap: number; useTypoMetrics: boolean };
  hhea: { ascent: number; descent: number; lineGap: number };
}

export function readFontFile(path: string): FaceMetrics[] {
  const data = readFileSync(path);
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const tag = (offset: number) => String.fromCharCode(...data.subarray(offset, offset + 4));
  const offsets = tag(0) === "ttcf" ? Array.from({ length: view.getUint32(8) }, (_, i) => view.getUint32(12 + i * 4)) : [0];
  return offsets.map((base) => readFace(view, data, base, basename(path)));
}

function readFace(view: DataView, data: Uint8Array, base: number, file: string): FaceMetrics {
  const tables = new Map<string, number>();
  const count = view.getUint16(base + 4);
  for (let i = 0; i < count; i++) {
    const record = base + 12 + i * 16;
    tables.set(String.fromCharCode(...data.subarray(record, record + 4)), view.getUint32(record + 8));
  }
  const table = (name: string) => {
    const offset = tables.get(name);
    if (offset === undefined) throw new Error(`${file}: ${name} テーブルがありません`);
    return offset;
  };
  const head = table("head");
  const os2 = table("OS/2");
  const hhea = table("hhea");
  const em = view.getUint16(head + 18);
  const unit = (v: number) => v / em;
  const names = readNames(view, data, table("name"));
  return {
    file,
    families: [...new Set([...(names.get(16) ?? []), ...(names.get(1) ?? [])])],
    subfamily: (names.get(17) ?? names.get(2) ?? [""])[0]!,
    unitsPerEm: em,
    win: { ascent: unit(view.getUint16(os2 + 74)), descent: unit(view.getUint16(os2 + 76)) },
    typo: {
      ascent: unit(view.getInt16(os2 + 68)),
      descent: unit(-view.getInt16(os2 + 70)),
      lineGap: unit(view.getInt16(os2 + 72)),
      useTypoMetrics: (view.getUint16(os2 + 62) & 0x80) !== 0,
    },
    hhea: { ascent: unit(view.getInt16(hhea + 4)), descent: unit(-view.getInt16(hhea + 6)), lineGap: unit(view.getInt16(hhea + 8)) },
  };
}

/** Windows（platformID 3）の名前を、nameID ごとに全言語分集める。 */
function readNames(view: DataView, data: Uint8Array, offset: number): Map<number, string[]> {
  const count = view.getUint16(offset + 2);
  const strings = offset + view.getUint16(offset + 4);
  const out = new Map<number, string[]>();
  for (let i = 0; i < count; i++) {
    const r = offset + 6 + i * 12;
    if (view.getUint16(r) !== 3) continue;
    const id = view.getUint16(r + 6);
    const length = view.getUint16(r + 8);
    const start = strings + view.getUint16(r + 10);
    let text = "";
    for (let j = 0; j < length; j += 2) text += String.fromCharCode((data[start + j]! << 8) | data[start + j + 1]!);
    out.set(id, [...new Set([...(out.get(id) ?? []), text])]);
  }
  return out;
}

if (import.meta.main) {
  const faces = process.argv.slice(2).flatMap(readFontFile);
  process.stdout.write(`${JSON.stringify(faces, null, 2)}\n`);
}

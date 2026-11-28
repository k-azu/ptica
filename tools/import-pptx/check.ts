import { mkdir, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { parseArgs } from "node:util";
import { load, manifest, prepare, ROOT, verifyInventory } from "./fixtures.ts";
import { probe } from "./probe.ts";

const { values } = parseArgs({
  options: {
    prepare: { type: "boolean" },
    fetch: { type: "boolean" },
    package: { type: "boolean" },
    inheritance: { type: "boolean" },
    layout: { type: "boolean" },
  },
});
const fixtures = await manifest(
  values.inheritance && values.layout ? "all" : values.layout ? "layout" : values.inheritance ? "inheritance" : undefined,
);
if (values.prepare) await prepare(fixtures, values.fetch ?? false);
const reports = [];
for (const fixture of fixtures) {
  const bytes = await load(fixture);
  const result = probe(bytes, values.package ? "package" : "xml-saxes");
  verifyInventory(
    values.package ? { ...fixture, expected: { ...fixture.expected, ...fixture.packageExpected } } : fixture,
    result.inventory!,
  );
  reports.push({
    id: fixture.id,
    sha256: fixture.sha256,
    compressedBytes: bytes.length,
    media: fixture.media,
    ...result,
    referencePdf: fixture.referencePdf,
  });
  console.log(`${fixture.id}: ${result.inventory!.slides}枚、${result.inventory!.characters}文字、XML ${result.inventory!.xmlBytes} bytes`);
}
const out = resolve(ROOT, "out/import-pptx");
await mkdir(out, { recursive: true });
await writeFile(
  resolve(out, values.package ? "package-inventory.json" : "inventory.json"),
  `${JSON.stringify({ stage: values.package ? "P1" : "P0", importStatus: "この測定にはDeck変換を含めない", reports }, null, 2)}\n`,
);
console.log(`${values.package ? "P1" : "P0"}の資料読み取りを確認しました。文書変換は import-pptx-convert-check で検証します。`);

// PowerPoint（for the web を含む）で開いて確認するためのサンプルを out/basic.pptx に出力する。
// usage: pnpm example
import { mkdirSync, writeFileSync } from "node:fs";
import { exportPptx } from "@ptica/ooxml";
import { deck, images } from "./sample-deck.ts";

const { data, diagnostics } = exportPptx(deck, {
  properties: { title: "cupptx basic example" },
  resolveAsset: (asset) => images[asset.id]!,
});
for (const d of diagnostics) console.warn(`${d.severity}: ${d.code} ${d.message} (${d.path.join(".")})`);
mkdirSync("out", { recursive: true });
writeFileSync("out/basic.pptx", data);
console.log("wrote out/basic.pptx");

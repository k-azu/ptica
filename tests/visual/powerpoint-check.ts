// 一部のコーパスで不一致があっても他の比較を続ける。参照PDFの欠落・実行エラーは参考でも失敗とする。
import { spawnSync } from "node:child_process";
import { existsSync } from "node:fs";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import { referencePolicy } from "./reference-policy.ts";

const { values } = parseArgs({ options: { reference: { type: "string", default: "desktop" } } });
const policy = referencePolicy(values.reference);
if (policy.kind !== "desktop" && policy.kind !== "web") throw new Error("Choose desktop or web for the PowerPoint suite.");
const root = fileURLToPath(new URL("../../", import.meta.url));
let failed = false;
// 新しいフォントの参照はデスクトップ版を必須にする。Web版は既存の2コーパスを参考として維持する。
for (const name of policy.kind === "desktop" ? ["fidelity", "punctuation", "fonts"] : ["fidelity", "punctuation"]) {
  const output = `out/visual-${policy.kind}/${name}`;
  const deck = `tests/visual/${name}-deck.ts`;
  // デスクトップ版はPowerPointをCOMで操作して参照を毎回出力する。Web版はCOMを使えないため保存済みのPDFと比べる。
  let args = ["tests/visual/run.ts", "powerpoint", deck, output];
  if (policy.kind === "web") {
    const pdf = `out/${name}.pdf`;
    if (!existsSync(resolve(root, pdf))) {
      console.error(
        `参照PDFがありません: ${pdf}。out/${name}.pptx をPowerPoint Web版でPDF化して保存してください。未検証のため失敗とします。`,
      );
      failed = true;
      continue;
    }
    args = ["tests/visual/run.ts", "compare", deck, pdf, output, "--reference", "web"];
  }
  const result = spawnSync(process.execPath, args, { cwd: root, stdio: "inherit" });
  if (result.error) console.error(result.error.message);
  if (result.status !== 0) failed = true;
}
process.exitCode = failed ? 1 : 0;

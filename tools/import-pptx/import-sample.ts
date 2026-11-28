import { readFileSync } from "node:fs";
import { importPptx } from "../../packages/extension-office/src/pptx.ts";

const bytes = readFileSync(process.argv[2]!);
const measure = () => {
  const start = performance.now(),
    r = importPptx(bytes);
  return { ms: performance.now() - start, slides: r.deck.slides.length, assets: r.deck.assets.length, diagnostics: r.diagnostics };
};
const cold = measure(),
  warm = measure();
console.log(JSON.stringify({ cold, warm, peakRssMiB: process.resourceUsage().maxRSS / 1024 }));

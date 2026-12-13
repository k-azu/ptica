// @vitest-environment happy-dom
// 参考実装（editor-ui）を通らず、SDKとCanvasだけで組むホストの最小構成。Office拡張の有無の両方で確かめる。

import { resolve } from "node:path";
import { SlideCanvas } from "@ptica/canvas";
import { createEmptyDeck, createSlide, type Deck } from "@ptica/core";
import { officeExtension } from "@ptica/extension-office";
import { createOfficeRenderers } from "@ptica/extension-office/renderer";
import { createSlideSdk } from "@ptica/sdk";
import { build } from "esbuild";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { TEXT_CARD_ID, textCardExtension } from "../packages/example-text-card/src/index.ts";
import { createTextCardRenderers } from "../packages/example-text-card/src/renderer.ts";
import { textCardPlugin } from "../packages/example-text-card/src/ui.ts";
import { workspacePackages } from "../tools/dependency-policy.ts";

// happy-dom の環境では import.meta.url が file: ではないので、Vitest の作業ディレクトリ（リポジトリ）を使う。
const root = process.cwd();

const textCard = { ...textCardExtension, renderers: createTextCardRenderers() };
const hosts = {
  基本: () => createSlideSdk(textCard),
  Office拡張あり: () => createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }, textCard),
};

describe.each(Object.entries(hosts))("SDKとCanvasだけのホスト（%s）", (_, createSdk) => {
  it("拡張要素を挿入・編集し、Undo/RedoとPPTX出力に反映する", async () => {
    const sdk = createSdk();
    const deck: Deck = { ...createEmptyDeck(), slides: [createSlide("s")] };
    const editor = sdk.createEditor(deck);
    const root = document.createElement("div");
    document.body.append(root);
    const canvas = new SlideCanvas(root, {
      editor,
      customRenderers: sdk.customRenderers,
      plugins: [textCardPlugin],
      writeClipboard: async () => {},
    });
    const card = () => editor.deck.slides[0]!.elements.find((el) => el.id === "card");
    const node = () => root.querySelector<HTMLElement>('.cx-element[data-element-id="card"]');
    const xml = async () => strFromU8(unzipSync((await sdk.exportPptx(editor.deck, canvas.images.store)).data)["ppt/slides/slide1.xml"]!);
    try {
      expect(canvas.executeCommand("example.textCard.insert", { slideId: "s", id: "card", title: "最小ホスト", body: "本文" })).toBe(true);
      expect(card()).toMatchObject({ type: "custom", extension: TEXT_CARD_ID, data: { color: "E8F0FF" } });
      expect(node()).toBeTruthy();
      expect(node()!.textContent).toContain("最小ホスト");

      expect(
        editor.transact({ operations: [{ type: "setCustomData", elementId: "card", dataVersion: 1, data: { color: "FFE8E8" } }] }).ok,
      ).toBe(true);
      expect(card()).toMatchObject({ data: { color: "FFE8E8" } });
      // 拡張の toNative で、PowerPointで編集できる図形と文字として書き出す。
      const edited = await xml();
      expect(edited).toContain("最小ホスト");
      expect(edited).toContain('<a:srgbClr val="FFE8E8">');

      canvas.undo();
      expect(card()).toMatchObject({ data: { color: "E8F0FF" } });
      expect(await xml()).toContain('<a:srgbClr val="E8F0FF">');
      canvas.undo();
      expect(card()).toBeUndefined();
      expect(node()).toBeNull();
      canvas.redo();
      canvas.redo();
      expect(card()).toMatchObject({ data: { color: "FFE8E8" } });
      expect(node()).toBeTruthy();
      expect(await xml()).toBe(edited);
    } finally {
      canvas.dispose();
      root.remove();
    }
  });
});

it("SDKとCanvasだけのホストは、参考実装と未登録の拡張をバンドルに含めない", async () => {
  const result = await build({
    stdin: {
      resolveDir: process.cwd(),
      contents: `
        import { SlideCanvas } from "@ptica/canvas";
        import { createSlideSdk } from "@ptica/sdk";
        import { textCardExtension } from "./packages/example-text-card/src/index.ts";
        import { createTextCardRenderers } from "./packages/example-text-card/src/renderer.ts";
        import { textCardPlugin } from "./packages/example-text-card/src/ui.ts";
        export { SlideCanvas, createSlideSdk, textCardExtension, createTextCardRenderers, textCardPlugin };
      `,
    },
    bundle: true,
    format: "esm",
    platform: "browser",
    metafile: true,
    write: false,
    logLevel: "silent",
  });
  const forbidden = Object.keys(result.metafile.inputs).filter((path) => /(?:^|\/)packages\/(?:editor-ui|extension-[^/]+)\//.test(path));
  expect(forbidden).toEqual([]);
});

it("拡張の ui 以外の入口は、参考実装を含めずにバンドルできる", async () => {
  const packages = workspacePackages(root).filter((pkg) => /^@ptica\/(?:extension|example)-/.test(pkg.name));
  const entries = packages.flatMap((pkg) =>
    [...pkg.exports]
      .filter(([path, file]) => path !== "./ui" && !path.startsWith("./ui/") && file.endsWith(".ts"))
      .map(([path, file]) => ({ name: `${pkg.name}${path.slice(1)}`, file })),
  );
  expect(entries.map((entry) => entry.name)).toEqual(
    expect.arrayContaining(["@ptica/example-kpi/renderer", "@ptica/extension-vega-lite/renderer"]),
  );
  for (const entry of entries) {
    const result = await build({
      entryPoints: [resolve(root, entry.file)],
      bundle: true,
      format: "esm",
      platform: "browser",
      metafile: true,
      write: false,
      logLevel: "silent",
    });
    const reference = Object.keys(result.metafile.inputs).filter((path) => /(?:^|\/)packages\/editor-ui\//.test(path));
    expect(reference, entry.name).toEqual([]);
  }
}, 120000);

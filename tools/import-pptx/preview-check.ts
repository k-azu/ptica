import { strict as assert } from "node:assert";
import { mkdir, readFile } from "node:fs/promises";
import { resolve } from "node:path";
import { loadDocument } from "../../packages/document/src/index.ts";
import { exportPptx } from "../../packages/extension-office/src/pptx.ts";
import { deck, images } from "../../packages/ooxml/examples/sample-deck.ts";
import { tableDeck } from "../../packages/ooxml/examples/table-deck.ts";
import { measurementFonts, serverURL, test } from "../browser/fixtures.ts";
import { ROOT } from "./fixtures.ts";
import type { ImportPage } from "./import-page.ts";

test.use({
  viewport: { width: 1400, height: 1050 },
  launchOptions: measurementFonts,
});

test("import-pptx-preview-check", async ({ context }) => {
  const url = serverURL("preview");

  const page = await context.newPage();
  const requests: string[] = [];
  page.on("request", (r) => {
    if (r.method() !== "GET") requests.push(r.url());
  });
  await page.goto(url);
  const input = page.locator("#file");
  await input.setInputFiles({
    name: "表.pptx",
    mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    buffer: Buffer.from(exportPptx(tableDeck()).data),
  });
  await page.waitForFunction(() => document.querySelector("#status")?.textContent?.includes("表示まで"));
  assert.equal(await page.locator("#slide option").count(), 4);
  assert.ok((await page.locator(".cx-cell").count()) > 0);
  const before = await page.locator("main").innerHTML();
  await page.locator("#next").click();
  assert.equal(await page.locator("#slide").inputValue(), "1");
  assert.notEqual(await page.locator("main").innerHTML(), before);
  await page.locator(".cx-cell .cx-text").first().dblclick();
  await page.keyboard.insertText("試用画面で編集");
  const changed = await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.getDeck());
  assert.ok(JSON.stringify(changed).includes("試用画面で編集"));
  await page.locator("#undo").click();
  assert.ok(
    !JSON.stringify(await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.getDeck())).includes(
      "試用画面で編集",
    ),
  );
  await page.locator("#redo").click();
  const download = page.waitForEvent("download");
  await page.locator("#save").click();
  const saved = await download;
  assert.equal(saved.suggestedFilename(), "表.cupptx");
  assert.deepEqual(loadDocument(new Uint8Array(await readFile((await saved.path())!))).deck, changed);
  await page.locator("#previous").click();
  assert.equal(await page.locator("#slide").inputValue(), "0");
  await input.setInputFiles({ name: "破損.pptx", mimeType: "application/octet-stream", buffer: Buffer.from("破損") });
  await page.waitForFunction(() => document.querySelector("#status")?.textContent?.includes("Error"));
  assert.equal(await page.locator("#slide option").count(), 4);
  assert.ok((await page.locator(".cx-cell").count()) > 0);
  await input.setInputFiles({
    name: "画像.pptx",
    mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    buffer: Buffer.from(exportPptx(deck, { resolveAsset: (asset) => images[asset.id]! }).data),
  });
  await page.waitForFunction(() => document.querySelector("#status")?.textContent?.includes("画像.pptx —"));
  await page.locator("#slide").selectOption("1");
  await page.waitForFunction(() => [...document.querySelectorAll("main img")].some((img) => (img as HTMLImageElement).naturalWidth > 0));
  if (process.argv[2]) {
    await input.setInputFiles(resolve(process.argv[2]));
    await page.waitForFunction(() => document.querySelector("#status")?.textContent?.includes("表示まで"));
  }
  await mkdir(resolve(ROOT, "out/import-pptx/preview"), { recursive: true });
  await page.screenshot({ path: resolve(ROOT, "out/import-pptx/preview/screenshot.png"), fullPage: true });
  assert.deepEqual(requests, []);
  console.log("ファイル選択・表と画像の表示・ページ切替・セル編集・Undo/Redo・保存・破損時の文書維持を確認しました");
  console.log(await page.locator("#status").textContent());
});

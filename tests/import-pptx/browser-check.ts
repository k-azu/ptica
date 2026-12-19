import { strict as assert } from "node:assert";
import { mkdir, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { build } from "esbuild";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { loadDocument } from "../../packages/document/src/index.ts";
import { images, deck as sampleDeck } from "../../packages/ooxml/examples/sample-deck.ts";
import { tableDeck } from "../../packages/ooxml/examples/table-deck.ts";
import { exportPptx } from "../fixtures/office-sdk.ts";
import { measurementFonts, test } from "../playwright/fixtures.ts";
import { ROOT } from "./fixtures.ts";
import { generate } from "./generate.ts";
import type { ImportPage } from "./import-page.ts";
import { tableStyleCase } from "./table-style-case.ts";

test.use({
  viewport: { width: 1280, height: 800 },
  launchOptions: measurementFonts,
});

test("import-pptx-browser-check", async ({ context }) => {
  const { data: bytes } = await exportPptx(sampleDeck, { resolveAsset: (asset) => images[asset.id]! });
  const brokenParts = unzipSync(bytes);
  const imagePart = Object.keys(brokenParts).find((name) => name.startsWith("ppt/media/") && name.endsWith(".png"))!;
  brokenParts[imagePart] = brokenParts[imagePart]!.slice(0, 33);
  // 画像のある2枚目を先に表示し、Worker成功後の画素復号失敗を再現する。
  brokenParts["ppt/presentation.xml"] = strToU8(
    strFromU8(brokenParts["ppt/presentation.xml"]!).replace(/(<p:sldId\s[^>]*\/>)(<p:sldId\s[^>]*\/>)/, "$2$1"),
  );
  const undecodable = zipSync(brokenParts);
  const tables = (await exportPptx(tableDeck())).data;
  const styled = await tableStyleCase(20);
  const large = await generate({ slides: 100, media: "shared", table: false });
  const bundled = await build({
    entryPoints: ["tests/import-pptx/import-page.ts", "tests/import-pptx/import-worker.ts"],
    outdir: "out/import-pptx/browser",
    write: false,
    bundle: true,
    platform: "browser",
    format: "esm",
    logLevel: "error",
  });

  const page = await context.newPage();
  const writes: string[] = [];
  page.on("request", (request) => {
    if (request.method() !== "GET") writes.push(request.url());
  });
  await page.route("http://ptica.local/**", (route) => {
    const path = new URL(route.request().url()).pathname;
    if (path === "/fixture.pptx") return route.fulfill({ body: Buffer.from(bytes), contentType: "application/octet-stream" });
    if (path === "/styled.pptx") return route.fulfill({ body: Buffer.from(styled), contentType: "application/octet-stream" });
    if (path === "/tables.pptx") return route.fulfill({ body: Buffer.from(tables), contentType: "application/octet-stream" });
    if (path === "/large.pptx") return route.fulfill({ body: Buffer.from(large), contentType: "application/octet-stream" });
    if (path === "/undecodable.pptx") return route.fulfill({ body: Buffer.from(undecodable), contentType: "application/octet-stream" });
    const file = bundled.outputFiles.find((f) => f.path.endsWith(path));
    return file
      ? route.fulfill({ body: file.text, contentType: "text/javascript" })
      : route.fulfill({
          body: '<!doctype html><meta charset="utf-8"><script type="module" src="/import-page.js"></script>',
          contentType: "text/html",
        });
  });
  await page.goto("http://ptica.local/");
  await page.waitForFunction(() => "importTest" in window);
  await page.evaluate(() => {
    const OriginalWorker = window.Worker;
    const state = Object.assign(window, { activeWorkers: 0 });
    window.Worker = class extends OriginalWorker {
      private ended = false;
      constructor(url: string | URL, options?: WorkerOptions) {
        super(url, options);
        state.activeWorkers++;
        this.addEventListener("message", (event) => {
          if (event.data.type === "start") Object.assign(window, { importedDeck: new WeakRef(event.data.result.deck) });
        });
      }
      override terminate() {
        if (!this.ended) {
          this.ended = true;
          state.activeWorkers--;
        }
        super.terminate();
      }
    };
  });
  const result = await page.evaluate(async () => {
    const api = (window as unknown as { importTest: ImportPage }).importTest;
    return api.run(new Uint8Array(await (await fetch("/fixture.pptx")).arrayBuffer()));
  });
  assert.equal(result.slides, 2);
  assert.equal(result.assets, 1);
  assert.deepEqual(result.diagnostics, []);
  await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.selectSlide(1));
  await page.waitForFunction(() =>
    [...document.querySelectorAll("main img")].some((image) => (image as HTMLImageElement).naturalWidth > 0),
  );
  await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.selectSlide(0));
  const session = await page.context().newCDPSession(page);
  // 性能測定ではGCを強制せず、この検査だけで不要な入力文書の保持を調べる。
  await session.send("HeapProfiler.collectGarbage");
  const inputReleased = await page.evaluate(
    () => (window as unknown as { importedDeck: WeakRef<object> }).importedDeck.deref() === undefined,
  );
  assert.equal(inputReleased, true, "描画準備後は変換直後の文書を保持しません");
  const original = await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.getDeck());
  await page.locator(`[data-element-id="${result.firstTextId}"] .cx-text`).dblclick();
  await page.keyboard.insertText("編集確認");
  const edited = await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.getDeck());
  assert.notDeepEqual(edited, original);
  assert.ok(JSON.stringify(edited).includes("編集確認"));
  assert.equal((await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.undo()))?.ok, true);
  assert.deepEqual(await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.getDeck()), original);
  assert.equal((await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.redo()))?.ok, true);
  const saved = await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.save());
  assert.deepEqual(loadDocument(new Uint8Array(saved)).deck, edited);
  const canceled = await page.evaluate(async () => {
    const api = (window as unknown as { importTest: ImportPage }).importTest,
      bytes = new Uint8Array(await (await fetch("/fixture.pptx")).arrayBuffer());
    const before = JSON.stringify(api.getDeck()),
      running = api.run(bytes).then(
        () => false,
        () => true,
      );
    api.cancel();
    return { canceled: await running, unchanged: before === JSON.stringify(api.getDeck()) };
  });
  assert.deepEqual(canceled, { canceled: true, unchanged: true });
  const invalid = await page.evaluate(async () => {
    const api = (window as unknown as { importTest: ImportPage }).importTest,
      before = JSON.stringify(api.getDeck());
    try {
      await api.run(new Uint8Array([1, 2, 3]));
      return false;
    } catch {
      return before === JSON.stringify(api.getDeck());
    }
  });
  assert.equal(invalid, true);
  const duringInitialization = await page.evaluate(async () => {
    const api = (window as unknown as { importTest: ImportPage }).importTest;
    const bytes = new Uint8Array(await (await fetch("/large.pptx")).arrayBuffer());
    const before = JSON.stringify(api.getDeck());
    let failure = "";
    const running = api.run(bytes).then(
      () => false,
      (error) => {
        failure = String(error);
        return true;
      },
    );
    const deadline = performance.now() + 10000;
    while (api.getPhase() !== "initializing") {
      if (failure || performance.now() > deadline) throw new Error(`初期化が始まりません: ${api.getPhase()} ${failure}`);
      await new Promise((resolve) => setTimeout(resolve, 0));
    }
    const workerStopped = (window as unknown as { activeWorkers: number }).activeWorkers === 0;
    api.cancel();
    return { canceled: await running, unchanged: before === JSON.stringify(api.getDeck()), workerStopped };
  });
  assert.deepEqual(duringInitialization, { canceled: true, unchanged: true, workerStopped: true });
  const overlapping = await page.evaluate(async () => {
    const api = (window as unknown as { importTest: ImportPage }).importTest;
    const bytes = new Uint8Array(await (await fetch("/large.pptx")).arrayBuffer()),
      copy = bytes.slice();
    const before = JSON.stringify(api.getDeck());
    const first = api.run(bytes).then(
      () => false,
      () => true,
    );
    const deadline = performance.now() + 10000;
    while (api.getPhase() !== "initializing") {
      if (performance.now() > deadline) throw new Error("初期化が始まりません");
      await new Promise((resolve) => setTimeout(resolve, 0));
    }
    const second = api.run(copy).then(
      () => false,
      () => true,
    );
    const firstCanceled = await first;
    api.cancel();
    return { firstCanceled, secondCanceled: await second, unchanged: before === JSON.stringify(api.getDeck()) };
  });
  assert.deepEqual(overlapping, { firstCanceled: true, secondCanceled: true, unchanged: true });
  const decodeFailure = await page.evaluate(async () => {
    const api = (window as unknown as { importTest: ImportPage }).importTest;
    const bytes = new Uint8Array(await (await fetch("/undecodable.pptx")).arrayBuffer());
    const before = JSON.stringify(api.getDeck());
    try {
      await api.run(bytes);
      return { unchanged: false, error: "" };
    } catch (error) {
      return { unchanged: before === JSON.stringify(api.getDeck()), error: String(error) };
    }
  });
  assert.equal(decodeFailure.unchanged, true);
  assert.match(decodeFailure.error, /EncodingError/);
  assert.match((await page.locator("main").textContent()) ?? "", /編集確認/);
  const out = resolve(ROOT, "out/import-pptx/browser-check");
  await mkdir(out, { recursive: true });
  await page.screenshot({ path: resolve(out, "edited.png") });
  await page.evaluate(async () => {
    const api = (window as unknown as { importTest: ImportPage }).importTest;
    Object.assign(window, { previousDeck: new WeakRef(api.getDeck()!) });
    await api.run(new Uint8Array(await (await fetch("/large.pptx")).arrayBuffer()));
  });
  await session.send("HeapProfiler.collectGarbage");
  const released = await page.evaluate(() => {
    const state = window as unknown as { importedDeck: WeakRef<object>; previousDeck: WeakRef<object>; importTest: ImportPage };
    return {
      largeInput: state.importedDeck.deref() === undefined,
      previousDeck: state.previousDeck.deref() === undefined,
      slides: state.importTest.getDeck()!.slides.length,
    };
  });
  assert.deepEqual(released, { largeInput: true, previousDeck: true, slides: 100 });
  const tableResult = await page.evaluate(async () => {
    const api = (window as unknown as { importTest: ImportPage }).importTest;
    return api.run(new Uint8Array(await (await fetch("/tables.pptx")).arrayBuffer()));
  });
  assert.deepEqual(tableResult.diagnostics, []);
  const beforeTableEdit = await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.getDeck());
  const table = beforeTableEdit!.slides[0]!.elements[0]!;
  assert.equal(table.type, "table");
  if (table.type !== "table") throw new Error("Table not found.");
  assert.equal(await page.locator("[data-cell-id]").count(), table.cells.length);
  await page.locator(`[data-cell-id="${table.cells[0]!.id}"] .cx-text`).dblclick();
  await page.keyboard.insertText("セル編集確認");
  const editedTable = await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.getDeck());
  assert.ok(JSON.stringify(editedTable).includes("セル編集確認"));
  assert.equal((await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.undo()))?.ok, true);
  assert.deepEqual(await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.getDeck()), beforeTableEdit);
  assert.equal((await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.redo()))?.ok, true);
  const savedTable = await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.save());
  assert.deepEqual(loadDocument(new Uint8Array(savedTable)).deck, editedTable);
  await page.screenshot({ path: resolve(out, "table-edited.png") });
  const styledResult = await page.evaluate(async () => {
    const api = (window as unknown as { importTest: ImportPage }).importTest;
    return api.run(new Uint8Array(await (await fetch("/styled.pptx")).arrayBuffer()));
  });
  assert.deepEqual(styledResult.diagnostics, []);
  const styledCells = page.locator(".cx-cell");
  assert.equal(await styledCells.count(), 50);
  assert.equal(await styledCells.first().evaluate((el) => getComputedStyle(el).backgroundColor), "rgb(21, 96, 130)");
  assert.equal(await styledCells.nth(5).evaluate((el) => getComputedStyle(el).backgroundColor), "rgb(232, 238, 244)");
  assert.deepEqual(
    await styledCells
      .first()
      .locator(".cx-run")
      .first()
      .evaluate((el) => ({ color: getComputedStyle(el).color, weight: getComputedStyle(el).fontWeight })),
    { color: "rgb(255, 255, 255)", weight: "700" },
  );
  const beforeStyleEdit = await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.getDeck());
  await styledCells.first().locator(".cx-text").dblclick();
  await page.keyboard.insertText("書式保持");
  const afterStyleEdit = await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.getDeck());
  assert.ok(JSON.stringify(afterStyleEdit).includes("書式保持"));
  assert.equal((await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.undo()))?.ok, true);
  assert.deepEqual(await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.getDeck()), beforeStyleEdit);
  assert.equal((await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.redo()))?.ok, true);
  const styleSaved = await page.evaluate(() => (window as unknown as { importTest: ImportPage }).importTest.save());
  assert.deepEqual(loadDocument(new Uint8Array(styleSaved)).deck, afterStyleEdit);
  await page.screenshot({ path: resolve(out, "table-style-edited.png") });
  assert.deepEqual(writes, []);
  await writeFile(
    resolve(out, "report.json"),
    JSON.stringify(
      {
        passed: true,
        inputReleased,
        tableResult,
        styledResult,
        released,
        scope:
          "Worker変換・実際の文字入力・Undo/Redo・保存・Workerと初期化中のキャンセル・競合・画像復号失敗後の文書維持・不要な入力と旧文書の解放",
        result,
        canceled,
        duringInitialization,
        overlapping,
        decodeFailure,
      },
      null,
      2,
    ),
  );
  console.log("Worker変換、本文・表セル編集、Undo/Redo、保存、初期化中のキャンセル・競合・画像復号失敗を確認しました");
});

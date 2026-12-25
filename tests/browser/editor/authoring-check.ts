import assert from "node:assert/strict";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { clickEditorButton, panelField, pressOnSlide, setColorOpacity, setEditorProperty } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1800, height: 1400 } });

test("authoring-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  await page.goto(url);
  const click = (name: string) => clickEditorButton(page, name);
  const deck = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const select = async (ids: string[]) => page.evaluate((ids) => window.playground.canvas.select(ids), ids);
  await click("スライドを追加");
  const slideIndex = await page.evaluate(() => window.playground.canvas.state.slideIndex);
  await page.locator('summary[aria-label="図形"]').click();
  await click("四角形を挿入");
  await setEditorProperty(page, "塗りの色", "#112233");
  await setColorOpacity(page, "塗りの色", "40");
  // 線のない図形では、見出しの＋で線を追加してから色と太さを決める。
  if (await page.getByLabel("線を追加", { exact: true }).count()) await (await panelField(page, "線を追加")).click();
  await setEditorProperty(page, "線の色", "#445566");
  await setEditorProperty(page, "線の太さ(pt)", "2");
  const styled = (await deck()).slides[slideIndex]!.elements[0]!;
  assert.equal(styled.type, "shape");
  if (styled.type !== "shape") throw new Error("図形がありません");
  assert.deepEqual(styled.fill, { kind: "solid", color: { kind: "rgb", value: "112233", alpha: 40000 } });
  assert.equal(styled.line.kind, "solid");
  await click("元に戻す");
  const revertedLine = ((await deck()).slides[slideIndex]!.elements[0] as typeof styled).line;
  assert.ok(revertedLine.kind === "solid" && revertedLine.width === 12700, "自動適用した最後の項目だけをUndoする");
  await click("やり直す");
  await setEditorProperty(page, "位置X(cm)", "2");
  await setEditorProperty(page, "横幅(cm)", "8");
  assert.equal((await deck()).slides[slideIndex]!.elements[0]!.frame.x, 720000);
  assert.equal((await deck()).slides[slideIndex]!.elements[0]!.frame.cx, 2880000);
  await pressOnSlide(page, "Control+d");
  const ids = (await deck()).slides[slideIndex]!.elements.map((e) => e.id);
  await select(ids);
  await click("左端に揃える");
  assert.equal(new Set((await deck()).slides[slideIndex]!.elements.map((e) => e.frame.x)).size, 1);
  await (await panelField(page, "整列の基準")).selectOption("slide");
  await click("左端に揃える");
  assert.ok(
    (await deck()).slides[slideIndex]!.elements.every((e) => e.frame.x === 0),
    "複数選択もスライドの端に揃えられる",
  );
  await click("元に戻す");
  await click("図形を矢印で接続");
  assert.ok((await deck()).slides[slideIndex]!.elements.some((e) => e.type === "shape" && e.connections));
  await click("元に戻す");
  await select([]);
  await setEditorProperty(page, "背景の色", "#EEEEEE");
  assert.deepEqual((await deck()).slides[slideIndex]!.background, { kind: "solid", color: { kind: "rgb", value: "EEEEEE" } });
  await click("テキストを挿入");
  const textId = await page.evaluate(() => window.playground.canvas.state.selection[0]!);
  await page.locator(`.pg-canvas .cx-element[data-element-id="${textId}"]`).dblclick();
  await page.keyboard.insertText("This is a long sentence that needs several lines in a small box. More words for measuring.");
  await page.keyboard.press("Escape");
  await (await panelField(page, "テキストの自動調整")).selectOption("none");
  await (await panelField(page, "図形内でテキストを折り返す")).check();
  await setEditorProperty(page, "横幅(cm)", "4");
  await setEditorProperty(page, "高さ(cm)", "1.6");
  // はみ出しは書式パネルの先頭の問題の通知に出す。
  assert.ok(await page.locator(".pg-issue").getByText("text overflows the frame", { exact: true }).count());
  await (await panelField(page, "テキストの自動調整")).selectOption("resizeShape");
  await page.waitForFunction((id) => {
    const pg = window.playground;
    return pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.elements.find((e) => e.id === id)!.frame.cy > 576000;
  }, textId);
  await page.locator(".pg-issue").getByText("text overflows the frame", { exact: true }).waitFor({ state: "hidden" });
  await click("元に戻す");
  await (await panelField(page, "テキストの自動調整")).selectOption("shrinkText");
  await page.waitForFunction(() => !document.querySelector('.pg-issue[data-severity="error"]'));
  const imageCount = (await deck()).assets.length;
  const chooser = page.waitForEvent("filechooser");
  await click("画像を挿入");
  await (await chooser).setFiles({
    name: "sample.png",
    mimeType: "image/png",
    buffer: Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==", "base64"),
  });
  await page.waitForFunction((count) => window.playground.canvas.editor.deck.assets.length > count, imageCount);
  const groupIds = (await deck()).slides[slideIndex]!.elements.filter((e) => e.id !== textId).map((e) => e.id);
  await select(groupIds);
  await click("グループ化");
  const grouped = (await deck()).slides[slideIndex]!.elements.find((e) => e.type === "group")!;
  assert.ok(grouped);
  await pressOnSlide(page, "Control+c");
  await click("スライドを追加");
  await pressOnSlide(page, "Control+v");
  const targetIndex = await page.evaluate(() => window.playground.canvas.state.slideIndex);
  const pasted = (await deck()).slides[targetIndex]!.elements[0]!;
  assert.equal(pasted.type, "group");
  assert.notEqual(pasted.id, grouped.id);
  await click("グループ解除");
  assert.equal((await deck()).slides[targetIndex]!.elements.length, 3);
  assert.equal((await deck()).assets.length, imageCount + 2);
  await click("元に戻す");
  assert.equal((await deck()).slides[targetIndex]!.elements[0]!.type, "group");
  await select([]);
  await click("マスター編集");
  await page.getByRole("dialog", { name: "マスター編集", exact: true }).getByText("追加・取り込み", { exact: true }).click();
  await page.getByRole("button", { name: "マスターを追加", exact: true }).click();
  // 原本編集の配色・フォントは、範囲の階層の「テーマ」で開く。スライドの設定にも同じ欄があるため、マスター編集の画面に絞る。
  const editing = page.getByRole("dialog", { name: "マスター編集", exact: true });
  await editing.locator('.pg-scope-bar button[data-scope="document"]').click();
  await editing.getByLabel("アクセント 1", { exact: true }).fill("#662244");
  await editing.getByLabel("アクセント 1", { exact: true }).press("Tab");
  await editing.getByLabel("見出し 欧文フォント", { exact: true }).selectOption("Arial");
  await page.getByRole("button", { name: "変更を保存して終了", exact: true }).click();
  assert.equal((await deck()).masters!.at(-1)!.theme!.colors.accent1, "662244");
  await click("マスター編集");
  const masterEdit = page.getByRole("dialog", { name: "マスター編集", exact: true });
  await masterEdit.getByText("追加・取り込み", { exact: true }).click();
  await masterEdit.getByRole("button", { name: "標準マスターを追加", exact: true }).click();
  await masterEdit.getByRole("button", { name: "変更を保存して終了", exact: true }).click();
  await click("レイアウトから追加");
  const layouts = page.getByRole("dialog", { name: "レイアウトから追加", exact: true });
  await layouts.getByRole("button", { name: "追加: 標準マスター / 左右比較", exact: true }).click();
  const layoutIndex = await page.evaluate(() => window.playground.canvas.state.slideIndex);
  assert.equal((await deck()).slides[layoutIndex]!.elements.length, 3);
  const connectionTargets = (await deck()).slides[layoutIndex]!.elements.slice(1).map((e) => e.id);
  await select(connectionTargets);
  await click("図形を矢印で接続");
  const connector = (await deck()).slides[layoutIndex]!.elements.at(-1)!;
  assert.equal(connector.type, "shape");
  await select([connectionTargets[1]!]);
  await setEditorProperty(page, "位置Y(cm)", "6");
  assert.notDeepEqual((await deck()).slides[layoutIndex]!.elements.at(-1)!.frame, connector.frame);
  await select([connector.id]);
  const handle = page.getByRole("button", { name: "線の終点", exact: true });
  await handle.scrollIntoViewIfNeeded();
  const bounds = (await handle.boundingBox())!;
  await page.mouse.move(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2);
  await page.mouse.down();
  await page.mouse.move(bounds.x + 100, bounds.y + 80);
  await page.mouse.up();
  const free = (await deck()).slides[layoutIndex]!.elements.at(-1)!;
  assert.equal(free.type, "shape");
  if (free.type === "shape") assert.equal(free.connections?.end, undefined);
  await click("元に戻す");
  await page.getByRole("tab", { name: "ノート", exact: true }).click();
  await setEditorProperty(page, "発表者ノート本文", "説明 & <確認>\n2行目");
  assert.equal((await deck()).slides[layoutIndex]!.notes, "説明 & <確認>\n2行目");
  await click("発表");
  const presentation = page.getByRole("dialog", { name: "スライド発表", exact: true });
  assert.ok(await presentation.isVisible());
  const beforePresent = await deck();
  const forwarded = await presentation.evaluate((node) => {
    const keys: string[] = [];
    const hostKey = (event: KeyboardEvent) => {
      keys.push(event.key);
      event.preventDefault();
    };
    window.addEventListener("keydown", hostKey);
    try {
      for (const key of ["b", "i", "u", "d", "z", "y", "s", "PageDown"])
        node.dispatchEvent(new KeyboardEvent("keydown", { key, ctrlKey: true, bubbles: true, cancelable: true }));
    } finally {
      window.removeEventListener("keydown", hostKey);
    }
    return keys;
  });
  assert.deepEqual(forwarded, ["b", "i", "u", "d", "z", "y", "s", "PageDown"]);
  assert.deepEqual(await deck(), beforePresent, "発表中の未処理キーで背後の文書を変更しない");
  await page.keyboard.press("Home");
  assert.equal(await presentation.locator(".cx-slide").getAttribute("data-slide-id"), beforePresent.slides[0]!.id);
  await page.keyboard.press("ArrowRight");
  assert.equal(await presentation.locator(".cx-slide").getAttribute("data-slide-id"), beforePresent.slides[1]!.id);
  await page.keyboard.press("Escape");
  assert.equal(await presentation.count(), 0);
  assert.deepEqual(await deck(), beforePresent);
  const saved = await page.evaluate(() => Array.from(window.playground.save()));
  const before = await deck();
  await page.evaluate(async (data) => window.playground.open(new Uint8Array(data)), saved);
  assert.deepEqual(await deck(), before);
  const downloading = page.waitForEvent("download");
  await click("PowerPoint（.pptx）");
  const data = readFileSync((await (await downloading).path())!);
  mkdirSync("out", { recursive: true });
  writeFileSync("out/authoring.pptx", data);
  const parts = unzipSync(data),
    xml = strFromU8(parts[`ppt/slides/slide${slideIndex + 1}.xml`]!);
  assert.ok(strFromU8(parts[`ppt/notesSlides/notesSlide${layoutIndex + 1}.xml`]!).includes("説明 &amp; &lt;確認&gt;"));
  const connectorXml = strFromU8(parts[`ppt/slides/slide${layoutIndex + 1}.xml`]!);
  assert.ok(connectorXml.includes("<p:cxnSp>"));
  assert.ok(connectorXml.includes("<a:stCxn"));
  assert.ok(connectorXml.includes("<a:endCxn"));
  assert.ok(xml.includes('val="112233"'));
  assert.ok(xml.includes('val="40000"'));
  assert.ok(xml.includes('val="EEEEEE"'));
  console.log(
    "作成機能7項目: 配置・書式・テキスト調整・コピーとグループ・テーマとレイアウト・接続・ノートと発表表示、保存・Undo・PPTXが合格",
  );
});

import assert from "node:assert/strict";
import { mkdirSync, writeFileSync } from "node:fs";
import { getTextBody } from "@ptica/extension-office/app-api";
import { createParagraph, createTextRun, points } from "@ptica/extension-office/model";
import { bulletDeck } from "../../../packages/ooxml/examples/bullet-deck.ts";
import { images } from "../../../packages/ooxml/examples/sample-deck.ts";
import { exportPptx } from "../../fixtures/office-sdk.ts";
import { openFields, panelField } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1440, height: 1000 } });

test("bullet-options-check", async ({ context }) => {
  const deck = bulletDeck();
  const text = getTextBody(deck, "t");
  text.paragraphs = ["left", "center", "right", "decimal"].map((align) =>
    createParagraph([createTextRun("X\t12.3", { size: 2000 })], {
      tabs: [{ position: points(180), align: align as "left" }],
      defaultTabSize: points(36),
    }),
  );
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(url);
  await page.evaluate(
    ({ deck, images }) => {
      const pg = window.playground;
      pg.replaceDocument(deck, Object.fromEntries(Object.entries(images).map(([id, bytes]) => [id, new Uint8Array(bytes)])));
      pg.canvas.select(["t"]);
    },
    { deck, images: Object.fromEntries(Object.entries(images).map(([id, bytes]) => [id, [...bytes]])) },
  );
  await page.evaluate(() => document.fonts.ready);
  const positions = await page.locator('.pg-canvas [data-element-id="t"] .cx-p').evaluateAll((paragraphs) =>
    paragraphs.map((p) => {
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
      let node: Node | null = walker.nextNode();
      while (node && node.textContent !== "12.3") node = walker.nextNode();
      if (!node) throw new Error("タブの後の本文がありません");
      const range = document.createRange();
      range.selectNodeContents(node);
      const rect = range.getBoundingClientRect(),
        origin = p.getBoundingClientRect();
      const scale = origin.width / parseFloat((p as HTMLElement).style.width);
      const dot = document.createRange();
      dot.setStart(node, 2);
      dot.setEnd(node, 3);
      return {
        target: JSON.parse((p as HTMLElement).dataset.tabs!).stops[0].position,
        left: (rect.left - origin.left) / scale,
        center: ((rect.left + rect.right) / 2 - origin.left) / scale,
        right: (rect.right - origin.left) / scale,
        dot: (dot.getBoundingClientRect().left - origin.left) / scale,
      };
    }),
  );
  for (const [index, key] of (["left", "center", "right", "dot"] as const).entries())
    assert.ok(Math.abs(positions[index]![key] - positions[index]!.target) < 1, JSON.stringify(positions));
  await page.evaluate(() => window.playground.canvas.startEditing("t"));
  await page.keyboard.press("Control+Home");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("ArrowRight");
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "漢字", selectionStart: 2, selectionEnd: 2 });
  assert.equal(await page.locator('.pg-canvas [data-element-id="t"] [data-tab]').first().textContent(), "\t");
  await cdp.send("Input.insertText", { text: "漢字" });
  await page.waitForFunction(() => {
    const pg = window.playground;
    const el = pg.canvas.editor.deck.slides[0]!.elements[0]!;
    return el.type === "shape" && el.text!.paragraphs[0]!.inlines.some((i) => i.type === "text" && i.text.includes("漢字"));
  });
  await cdp.detach();
  await page.evaluate(() => {
    const pg = window.playground;
    pg.canvas.editor.undo();
    pg.canvas.exitMode("text");
    pg.canvas.select(["t"]);
  });
  const state = () => page.evaluate(() => window.playground.canvas.editor.deck);
  const change = async (label: string, value: string) => {
    const input = await panelField(page, label);
    await input.fill(value);
    await input.press("Enter");
    // Lets the panel apply the value that Enter commits before the check reads the canvas.
    await page.waitForTimeout(60);
  };
  await page.locator(".pg-properties").getByRole("radio", { name: "番号の箇条書き", exact: true }).click();
  const choices = await openFields(page, "記号と番号を選ぶ");
  await choices.getByRole("radio", { name: "i.", exact: true }).click();
  await change("始めの番号", "4");
  assert.deepEqual(await page.locator('.pg-canvas [data-element-id="t"] .cx-bullet').allTextContents(), ["iv.", "v.", "vi.", "vii."]);
  await change("箇条書きの大きさ", "75");
  assert.equal((getTextBody(await state(), "t").paragraphs[0]!.bullet as { size: number }).size, 75000);
  await page.keyboard.press("Escape");
  await change("2行目からの位置(cm)", "1.2");
  await change("1行目の位置(cm)", "0.5");
  await change("段落前の間隔", "6");
  assert.equal(getTextBody(await state(), "t").paragraphs[0]!.indent, -252000);
  await page.locator(".pg-properties").getByRole("radio", { name: "記号の箇条書き", exact: true }).click();
  await openFields(page, "記号と番号を選ぶ");
  await choices.getByRole("radio", { name: "✓", exact: true }).click();
  assert.deepEqual(await page.locator('.pg-canvas [data-element-id="t"] .cx-bullet').allTextContents(), ["✓", "✓", "✓", "✓"]);
  const picker = page.waitForEvent("filechooser");
  await choices.getByRole("radio", { name: "画像", exact: true }).click();
  await choices.getByRole("button", { name: "画像を選ぶ", exact: true }).click();
  await (await picker).setFiles({ name: "bullet.png", mimeType: "image/png", buffer: Buffer.from(images.gradient!) });
  await page.waitForFunction(
    () =>
      [...document.querySelectorAll<HTMLImageElement>('.pg-canvas [data-element-id="t"] .cx-bullet img')].filter(
        (i) => i.complete && i.naturalWidth === 64,
      ).length === 4,
  );
  assert.equal(getTextBody(await state(), "t").paragraphs[0]!.bullet.kind, "image");
  const after = await state();
  await page.evaluate(() => window.playground.canvas.editor.undo());
  assert.equal(getTextBody(await state(), "t").paragraphs[0]!.bullet.kind, "char");
  await page.evaluate(() => window.playground.canvas.editor.redo());
  assert.deepEqual(await state(), after);
  assert.deepEqual(errors, []);
  mkdirSync("out", { recursive: true });
  writeFileSync("out/bullet-options.pptx", (await exportPptx(bulletDeck(), { resolveAsset: (a) => images[a.id]! })).data);
  await page.screenshot({ path: "out/bullet-options.png" });
  console.log("箇条書き設定: 4種類のタブ揃え、番号、記号、独立サイズ、位置・間隔、画像選択、Undo/Redo: OK");
});

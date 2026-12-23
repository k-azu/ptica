import assert from "node:assert/strict";
import { readFileSync, writeFileSync } from "node:fs";
import { sampleVegaLiteSpec } from "@ptica/extension-vega-lite";
import { strFromU8, unzipSync } from "fflate";
import { PNG } from "pngjs";
import { clickEditorButton } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1800, height: 1200 } });

test("llm-check", async ({ context }) => {
  // Without a real model API, this checks the path from a tool call to the canvas, undo, saving and PPTX.

  const png = new PNG({ width: 80, height: 40 });
  png.data.fill(255);
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  const chooser = page.waitForEvent("filechooser");
  await clickEditorButton(page, "画像を挿入");
  await (await chooser).setFiles({ name: "photo.png", mimeType: "image/png", buffer: PNG.sync.write(png) });
  await page.waitForFunction(() => window.playground.canvas.editor.deck.assets.some((a) => a.uri.startsWith("asset:")));
  const tableRect = { x: 28, y: 28, width: 354, height: 16 };
  const edited = await page.evaluate((rect) => {
    const pg = window.playground;
    const before = pg.canvas.editor.deck;
    const read = JSON.parse(pg.tools.execute("read_deck", {}).content);
    const result = pg.tools.execute("edit_deck", {
      baseVersion: read.version,
      title: "表・画像・書式",
      edits: [
        { type: "addSlide", id: "llm-slide" },
        { type: "addTable", slideId: "llm-slide", id: "llm-table", rect, rows: 2, columns: 2 },
        { type: "pasteTableTsv", elementId: "llm-table", row: 0, column: 0, text: "LLMの見出し\t\n項目\t本文" },
        { type: "mergeTableCells", elementId: "llm-table", range: { row: 0, column: 0, rowSpan: 1, columnSpan: 2 } },
        { type: "setTextStyle", target: { elementId: "llm-table", cellId: "llm-table.r0c0" }, style: { bold: true, fontSize: 24 } },
        { type: "setParagraphStyle", target: { elementId: "llm-table", cellId: "llm-table.r0c0" }, props: { align: "center" } },
        {
          type: "addImage",
          slideId: "llm-slide",
          id: "llm-image",
          assetId: read.assets.at(-1).id,
          rect: { x: 472, y: 28, width: 236, height: 236 },
          mode: "cover",
        },
      ],
    });
    return { error: result.isError, content: result.content, before, after: pg.canvas.editor.deck };
  }, tableRect);
  assert.equal(edited.error, false, edited.content);
  const table = edited.after.slides.at(-1)!.elements.find((e) => e.type === "table")!;
  assert.ok(table.frame.cy > tableRect.height * 12700, "The rows grow to fit their text");
  const current = () => page.evaluate(() => window.playground.canvas.editor.deck);
  await page.evaluate(() => {
    const pg = window.playground;
    pg.canvas.selectSlide(pg.canvas.editor.deck.slides.length - 1);
  });
  assert.equal(await page.locator('.pg-canvas [data-element-id="llm-table"] .cx-cell').count(), 3);
  assert.equal(await page.locator('.pg-canvas [data-element-id="llm-image"] img').count(), 1);
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual(await current(), edited.before);
  await page.evaluate(() => window.playground.canvas.redo());
  assert.deepEqual(await current(), edited.after);
  await page.evaluate(async () => {
    const pg = window.playground;
    await pg.open(pg.save());
  });
  assert.deepEqual(await current(), edited.after);
  const layoutCheck = await page.evaluate(async () => {
    const pg = window.playground;
    await document.fonts.ready;
    const before = pg.canvas.editor.deck;
    const input = {
      baseVersion: pg.canvas.editor.version,
      title: "実測レイアウト",
      edits: [
        {
          type: "composeSlide",
          id: "composed",
          layout: {
            type: "rows",
            gap: 20,
            children: [
              { type: "text", id: "heading", text: "宣言型レイアウト", style: "title" },
              {
                type: "columns",
                widths: [2, 1],
                gap: 24,
                children: [
                  {
                    type: "text",
                    id: "description",
                    text: "幅に合わせて本文を折り返し、その実測高さに続けて次の要素を配置します。".repeat(2),
                    fontFamily: "メイリオ",
                  },
                  { type: "text", id: "aside", text: "補足\nMeiryo UI", fontFamily: "Meiryo UI" },
                ],
              },
              { type: "text", id: "footer", text: "次の行", style: "caption" },
            ],
          },
        },
      ],
    };
    const composed = pg.tools.execute("edit_deck", input);
    if (composed.isError) throw new Error(composed.content);
    const { changeId } = JSON.parse(composed.content);
    const elements = pg.canvas.editor.deck.slides.at(-1)!.elements;
    const description = elements.find((e) => e.id === "description")!,
      footer = elements.find((e) => e.id === "footer")!;
    const revise = pg.tools.execute("edit_deck", {
      baseVersion: pg.canvas.editor.version,
      changeId,
      title: "部分修正",
      edits: [
        { type: "updateContent", elementId: "heading", text: "実測済み", fontSize: 32 },
        {
          type: "updateContent",
          elementId: "description",
          text:
            "幅に合わせて本文を折り返し、その実測高さに続けて次の要素を配置します。".repeat(2) +
            "\n追加した段落1。\n追加した段落2。\n追加した段落3。\n追加した段落4。",
          fontSize: 20,
          color: "334455",
        },
      ],
    });
    if (revise.isError) throw new Error(revise.content);
    const readBack = pg.tools.execute("read_deck", { includeModel: true, slideId: "composed" });
    if (readBack.isError) throw new Error(readBack.content);
    const readSlide = JSON.parse(readBack.content).slide;
    const changedBody = readSlide.elements.find((e: { id: string }) => e.id === "description"),
      changedFooter = readSlide.elements.find((e: { id: string }) => e.id === "footer");
    if (changedFooter.frame.y <= footer.frame.y || changedFooter.frame.y < changedBody.frame.y + changedBody.frame.cy + 20 * 12700)
      throw new Error("本文の追記に後続要素が追従していません");
    const after = JSON.stringify(pg.canvas.editor.deck);
    pg.tools.changes.revert(changeId);
    if (JSON.stringify(pg.canvas.editor.deck) !== JSON.stringify(before))
      throw new Error("Taking the change back leaves a trace of the layout");
    pg.canvas.undo();
    if (JSON.stringify(pg.canvas.editor.deck) !== after) throw new Error("Undo does not bring the measured layout back");
    const report = await pg.canvas.output.inspectSlide("composed");
    return { description: description.frame, footer: footer.frame, report };
  });
  assert.ok(layoutCheck.description.cy > 40 * 12700, "日本語の折り返しを実測する");
  assert.ok(layoutCheck.footer.y >= layoutCheck.description.y + layoutCheck.description.cy, "本文と後続の行が重ならない");
  assert.deepEqual(layoutCheck.report.issues, [], JSON.stringify(layoutCheck.report));
  await page.evaluate(async () => {
    const pg = window.playground;
    const before = JSON.stringify(pg.canvas.editor.deck);
    const edit = (edits: unknown[]) => {
      const result = pg.tools.execute("edit_deck", {
        baseVersion: pg.canvas.editor.version,
        title: "自由配置の追従",
        edits,
      });
      if (result.isError) throw new Error(result.content);
    };
    edit([
      { type: "addSlide", id: "free-autofit" },
      {
        type: "addContent",
        slideId: "free-autofit",
        content: { type: "text", id: "page-number", text: "1", x: 40, y: 40, width: 100, fontSize: 14 },
      },
    ]);
    const old = JSON.parse(pg.tools.execute("read_deck", { includeModel: true, slideId: "free-autofit" }).content).slide.elements[0].frame;
    edit([
      {
        type: "updateContent",
        elementId: "page-number",
        fontSize: 16,
        fill: "EEEEEE",
        line: { color: "334455", width: 0.75 },
        spaceAfter: 4,
      },
    ]);
    const result = pg.tools.execute("read_deck", {
      includeModel: true,
      slideId: "free-autofit",
      includePt: true,
    });
    if (result.isError) throw new Error(result.content);
    const read = JSON.parse(result.content);
    if (read.slide.elements[0].frame.cy <= old.cy || read.slide.elements[0].frame.cx !== old.cx)
      throw new Error("14pt→16ptで自由配置テキストの高さが追従しません");
    if (read.pt.slides[0].elements[0].fontSize !== 16) throw new Error("ptの読み取りが編集後の書式と一致しません");
    const report = await pg.canvas.output.inspectSlide("free-autofit");
    if (report.issues.length) throw new Error(JSON.stringify(report));
    const after = JSON.stringify(pg.canvas.editor.deck);
    pg.canvas.undo();
    pg.canvas.undo();
    if (JSON.stringify(pg.canvas.editor.deck) !== before) throw new Error("自由配置の自動調整をUndoできません");
    pg.canvas.redo();
    pg.canvas.redo();
    if (JSON.stringify(pg.canvas.editor.deck) !== after) throw new Error("自由配置の自動調整をRedoできません");
  });
  const headingId = await page.evaluate(async () => {
    const pg = window.playground;
    const background = { kind: "solid", color: { kind: "theme", value: "lt1" } };
    const result = pg.tools.execute("edit_deck", {
      baseVersion: pg.canvas.editor.version,
      title: "マスターの見出しと標準表",
      edits: [
        { type: "upsertSlideMaster", master: { id: "aligned-master", name: "見出しの確認", background, elements: [] } },
        {
          type: "addDesignContent",
          designId: "aligned-master",
          content: { type: "shape", id: "heading-icon", geometry: "rect", x: 30, y: 30, width: 40, height: 60, fill: "accent1" },
        },
        {
          type: "upsertMasterLayout",
          layout: { id: "aligned-layout", masterId: "aligned-master", name: "表のページ", background, elements: [] },
        },
        {
          type: "addDesignContent",
          designId: "aligned-layout",
          placeholder: "title",
          content: {
            type: "text",
            id: "aligned-title",
            text: "",
            x: 90,
            y: 30,
            width: 500,
            height: 60,
            fontSize: 24,
            verticalAlign: "middle",
            insets: { top: 4, bottom: 4, left: 8, right: 8 },
          },
        },
        { type: "updateDesignContent", designId: "aligned-layout", elementId: "aligned-title", insets: { top: 0, bottom: 0 } },
        { type: "addSlide", id: "aligned-slide", masterLayoutId: "aligned-layout" },
        {
          type: "addTable",
          slideId: "aligned-slide",
          id: "results-table",
          rect: { x: 40, y: 120, width: 600, height: 160 },
          values: [
            ["業務", "回答数", "平均", "削減率"],
            ["課題特定", 69, "52.5 → 37.5分", "28.6%"],
          ],
          columnWidths: [150, 70, 260, 120],
          preset: "header",
          fontSize: 17,
          verticalAlign: "middle",
          insets: { top: 4, right: 8, bottom: 4, left: 8 },
        },
      ],
    });
    if (result.isError) throw new Error(result.content);
    const { changeId } = JSON.parse(result.content);
    const first = JSON.parse(pg.tools.execute("read_deck", { includeModel: true, slideId: "aligned-slide" }).content);
    const titleId = first.slide.elements.find((el: { placeholder?: { kind: string } }) => el.placeholder?.kind === "title").id as string;
    const revised = pg.tools.execute("edit_deck", {
      baseVersion: pg.canvas.editor.version,
      changeId,
      title: "入力枠の本文",
      edits: [{ type: "updateContent", elementId: titleId, text: "業務改善の結果" }],
    });
    if (revised.isError) throw new Error(revised.content);
    pg.canvas.selectSlide(pg.canvas.editor.deck.slides.findIndex((slide) => slide.id === "aligned-slide"));
    await document.fonts.ready;
    const report = await pg.canvas.output.inspectSlide("aligned-slide");
    if (report.issues.length) throw new Error(JSON.stringify(report));
    return titleId;
  });
  await page.locator(`.pg-canvas [data-element-id="${headingId}"] .cx-p`).waitFor();
  const alignment = await page.evaluate((id) => {
    const title = document.querySelector(`.pg-canvas [data-element-id="${id}"] .cx-p`)!.getBoundingClientRect();
    const icon = document.querySelector('.pg-canvas [data-element-id="heading-icon"]')!.getBoundingClientRect();
    return { title: title.y + title.height / 2, icon: icon.y + icon.height / 2 };
  }, headingId);
  assert.ok(Math.abs(alignment.title - alignment.icon) < 1, "文字の段落とマスターのアイコンの上下中央が揃う");
  assert.equal(await page.locator('.pg-canvas [data-element-id="results-table"] .cx-cell').count(), 8);
  writeFileSync(
    "out/llm-aligned-table.png",
    new Uint8Array(await page.evaluate(async () => Array.from(await window.playground.canvas.output.renderSlidePng("aligned-slide")))),
  );
  const layoutDeck = await current();
  await page.evaluate(async () => {
    const pg = window.playground;
    await pg.open(pg.save());
  });
  assert.deepEqual(await current(), layoutDeck);
  await page.evaluate(() => {
    const pg = window.playground;
    pg.canvas.selectSlide(pg.canvas.editor.deck.slides.findIndex((s) => s.id === "composed"));
    pg.canvas.startEditing("description");
    pg.canvas.text.setSelection(0, 10000);
  });
  await page.keyboard.insertText("短くした本文");
  await page.keyboard.press("Escape");
  const shorter = (await current()).slides.find((s) => s.id === "composed")!;
  assert.ok(
    shorter.elements.find((e) => e.id === "footer")!.frame.y <
      layoutDeck.slides.find((s) => s.id === "composed")!.elements.find((e) => e.id === "footer")!.frame.y,
    "再読込後の手入力でも後続行が追従する",
  );
  assert.deepEqual(shorter.layout, layoutDeck.slides.find((s) => s.id === "composed")!.layout, "手入力で配置構造を失わない");
  writeFileSync(
    "out/ai-layout.png",
    new Uint8Array(await page.evaluate(async () => Array.from(await window.playground.canvas.output.renderSlidePng("composed")))),
  );
  const download = page.waitForEvent("download");
  await clickEditorButton(page, "PPTX をダウンロード");
  const bytes = readFileSync((await (await download).path())!);
  writeFileSync("out/llm.pptx", bytes);
  const parts = unzipSync(bytes),
    xml = Object.entries(parts)
      .filter(([name]) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
      .map(([, bytes]) => strFromU8(bytes))
      .join("");
  assert.ok(xml.includes("LLMの見出し") && xml.includes("<a:tbl>") && xml.includes('gridSpan="2"') && xml.includes("<p:pic>"));
  assert.ok(
    xml.includes("課題特定") && xml.includes("52.5 → 37.5分") && xml.includes('anchor="ctr"'),
    "一括作成した標準表と上下揃えをPPTXに保持する",
  );
  assert.ok(xml.includes("実測済み"), "自動配置の文字も編集可能なPPTXテキストにする");
  // One edit makes a slide with text next to a Vega-Lite chart. The chart is drawn at its placed width.
  const chartSlide = await page.evaluate((spec) => {
    const pg = window.playground;
    const creatable = JSON.parse(pg.tools.execute("get_extensions", {}).content).creatable as { extension: string }[];
    const versions = pg.canvas.editor.version;
    const result = pg.tools.execute("edit_deck", {
      baseVersion: pg.canvas.editor.version,
      title: "グラフ入りのスライド",
      edits: [
        {
          type: "composeSlide",
          id: "llm-chart-slide",
          layout: {
            type: "columns",
            padding: 40,
            gap: 24,
            children: [
              { type: "text", id: "llm-chart-caption", text: "グラフの説明" },
              { type: "custom", id: "llm-chart", extension: "ptica:vega-lite", input: { spec } },
            ],
          },
        },
      ],
    });
    if (result.isError) throw new Error(result.content);
    pg.canvas.selectSlide(pg.canvas.editor.deck.slides.findIndex((s) => s.id === "llm-chart-slide"));
    const slide = pg.canvas.editor.deck.slides.find((s) => s.id === "llm-chart-slide")!;
    return {
      creatable: creatable.map((c) => c.extension),
      versions: pg.canvas.editor.version - versions,
      types: slide.elements.map((el) => el.type),
      layout: JSON.stringify(slide.layout),
    };
  }, sampleVegaLiteSpec);
  assert.ok(chartSlide.creatable.includes("ptica:vega-lite"));
  assert.equal(chartSlide.versions, 1, "One write, of one version");
  assert.deepEqual(chartSlide.types, ["shape", "custom"]);
  assert.ok(chartSlide.layout.includes('"elementId":"llm-chart"'), "グラフも配置構造に含める");
  await page.locator('.pg-canvas [data-element-id="llm-chart"] [data-vega-ready="true"]').waitFor();
  assert.deepEqual(errors, []);
  console.log(
    "LLM: 表・画像・実測レイアウト・部分修正・元に戻す・Undo/Redo・保存再読込・PNG・PPTXが合格（out/llm.pptx、out/ai-layout.png）",
  );
});

test("an edit of the agent lands while the person edits masters in a dialog, and both stay", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await clickEditorButton(page, "マスター編集");
  const editor = page.getByRole("dialog", { name: "マスター編集", exact: true });
  await editor.waitFor();
  await editor.locator(".pg-master-manage > summary").click();
  await editor.getByRole("button", { name: "マスターを追加", exact: true }).click();
  const state = () =>
    page.evaluate(() => {
      const { editor } = window.playground.canvas;
      return {
        masters: editor.deck.masters?.length ?? 0,
        text: editor.deck.slides.flatMap((slide) => slide.elements).some((element) => element.id === "by-agent"),
      };
    });
  const before = await state();
  const result = await page.evaluate(() => {
    const { canvas, callTool } = window.playground;
    const slideId = canvas.editor.deck.slides[canvas.state.slideIndex]!.id;
    const rect = { x: 28, y: 28, width: 200, height: 40 };
    const edits = [{ type: "addTextBox", slideId, id: "by-agent", rect, text: "By the agent" }];
    return callTool("edit_deck", { baseVersion: canvas.editor.version, title: "Text", edits });
  });
  assert.equal(result.isError, false, result.content);
  assert.deepEqual(await state(), { ...before, text: true });
  await editor.getByRole("button", { name: "変更を保存して終了", exact: true }).click();
  await editor.waitFor({ state: "hidden" });
  assert.deepEqual(await state(), { masters: before.masters + 1, text: true });
  assert.deepEqual(errors, []);
});

test("the dots, the outlines and the switch of a change stay visible in the colors that the person chose", async ({ page }) => {
  await page.emulateMedia({ forcedColors: "active" });
  await page.goto(serverURL("playground"));
  await page.evaluate(async () => {
    const { canvas, callTool } = window.playground;
    const { slides } = canvas.editor.deck;
    const text = (slideId: string) => ({
      type: "addTextBox",
      slideId,
      id: `by-agent-${slideId}`,
      rect: { x: 28, y: 28, width: 200, height: 40 },
      text: "By the agent",
    });
    // The first section holds the slide on screen, and the other one the slides that the agent also wrote to.
    const sections = [
      { id: "first", name: "First", slideIds: [slides[0]!.id] },
      { id: "rest", name: "Rest", slideIds: slides.slice(1).map((slide) => slide.id) },
    ];
    canvas.execute([{ type: "setDeckProps", props: { sections } }]);
    const edits = slides.slice(0, 2).map((slide) => text(slide.id));
    await callTool("edit_deck", { baseVersion: canvas.editor.version, title: "Text", edits });
  });
  /** The color of a node or its pseudo-element, and of what lies behind it. */
  const colors = (selector: string, pseudo?: string) =>
    page
      .locator(selector)
      .first()
      .evaluate((node, pseudo) => {
        let behind = node.parentElement;
        const clear = (color: string) => color === "transparent" || color === "rgba(0, 0, 0, 0)";
        while (behind && clear(getComputedStyle(behind).backgroundColor)) behind = behind.parentElement;
        return [getComputedStyle(node, pseudo).backgroundColor, getComputedStyle(behind!).backgroundColor];
      }, pseudo);
  const visible = async (selector: string, pseudo?: string) => {
    const [color, behind] = await colors(selector, pseudo);
    assert.notEqual(color, behind, `${selector}${pseudo ?? ""}`);
  };
  await visible(".pg-thumb[data-unseen]", "::before");
  await page.locator('.pg-section-header[data-section-id="rest"] .pg-section-toggle').click();
  await visible(".pg-section-header[data-unseen]", "::before");
  const header = (await page.locator(".pg-section-header[data-unseen]").boundingBox())!;
  const list = (await page.locator(".pg-slides").boundingBox())!;
  assert.ok(header.x - 12 >= list.x, "The dot of a section stays inside the list");
  await page.locator(".pg-notice").getByRole("button", { name: "確認する" }).click();
  await page.locator(".pg-compare-changed").first().waitFor();
  const outline = () =>
    page
      .locator(".pg-compare-changed")
      .first()
      .evaluate((node) => getComputedStyle(node).outlineStyle);
  assert.equal(await outline(), "solid");
  await visible(".pg-compare-track");
  await visible(".pg-compare-knob");
  const [on] = await colors(".pg-compare-track");
  await page.locator(".pg-compare-switch").click();
  assert.equal(await outline(), "none");
  const [off] = await colors(".pg-compare-track");
  assert.notEqual(on, off, "The switch shows whether it is on");
  await visible(".pg-compare-knob");
  await page.emulateMedia({ forcedColors: "none" });
});

test("the person sees what the agent changed, takes a part back and zooms, in a wide and a narrow window", async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 800 });
  await page.goto(serverURL("playground"));
  await page.evaluate(async () => {
    const { canvas, callTool } = window.playground;
    const slides = canvas.editor.deck.slides.slice(0, 2).map((slide) => slide.id);
    const edits = slides.map((slideId, i) => ({
      type: "addTextBox",
      slideId,
      id: `by-agent-${i}`,
      rect: { x: 28, y: 28, width: 200, height: 40 },
      text: "By the agent",
    }));
    const about = { title: "Text", request: "Add a text", summary: "Added it to two slides." };
    await callTool("edit_deck", { baseVersion: canvas.editor.version, ...about, edits });
  });
  const inside = async (selector: string) => {
    const box = await page.locator(selector).boundingBox();
    const { width, height } = page.viewportSize()!;
    assert.ok(
      box && box.x >= 0 && box.y >= 0 && box.x + box.width <= width && box.y + box.height <= height,
      `${selector} ${JSON.stringify(box)}`,
    );
    return box;
  };
  // The zoom ends the footer, which sits below the slide alone.
  const footer = await inside(".pg-footer");
  const zoom = await inside(".pg-footer .pg-zoom");
  assert.ok(footer.x + footer.width - (zoom.x + zoom.width) <= 24);
  assert.equal(await page.locator(".pg-thumb[data-unseen]").count(), 1, "The slide on screen gets no dot");
  await page.locator(".pg-notice").getByRole("button", { name: "確認する" }).click();
  await page.locator(".pg-compare-card").nth(1).waitFor();
  assert.equal(await page.locator(".pg-thumb[data-unseen]").count(), 0, "Every card on screen shows its slide");
  const pane = await inside(".pg-compare-pane");
  assert.equal(Math.round(pane.y + pane.height), 800, "The comparison covers the footer");
  const outline = page.locator(".pg-compare-changed").first();
  assert.notEqual(await outline.evaluate((node) => getComputedStyle(node).boxShadow), "none");
  // One slide: a bar in one line, and the footer of the editor with the same zoom.
  await page.locator(".pg-compare-open").nth(1).click();
  const bar = await inside(".pg-compare-bar");
  assert.ok(bar.height <= 50, `The bar takes one line: ${bar.height}`);
  await inside(".pg-compare-footer .pg-zoom");
  const slideWidth = async () => (await page.locator(".pg-compare-page").boundingBox())!.width;
  const fitted = await slideWidth();
  await page.getByRole("button", { name: "変更箇所へ", exact: true }).click();
  assert.ok((await slideWidth()) > fitted, "The view zooms to the change");
  await page.keyboard.press("0");
  assert.equal(await slideWidth(), fitted);
  await page.keyboard.press("Escape");
  // Too narrow for the right panel: the buttons move below the cards.
  await page.setViewportSize({ width: 336, height: 737 });
  await page.locator(".pg-compare-bottom .pg-compare-details").waitFor();
  await inside(".pg-compare-bottom");
  // The one-slide view keeps the zoom, the way back and the buttons of the change within reach too.
  await page.locator(".pg-compare-open").nth(1).click();
  const [slide, zoomBar, buttons] = [
    await inside(".pg-compare-viewport"),
    await inside(".pg-compare-footer .pg-zoom"),
    await inside(".pg-compare-bottom"),
  ];
  assert.ok(
    slide.y + slide.height <= zoomBar.y && zoomBar.y + zoomBar.height <= buttons.y,
    "The slide, the footer and the buttons follow one another",
  );
  assert.ok((await inside(".pg-compare-bar")).height <= 80, "The bar takes two lines");
  await page.locator(".pg-compare-back").click();
  assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth));
  await page.locator(".pg-compare-card").first().getByRole("button", { name: "このスライドを元に戻す" }).click();
  await page.locator(".pg-compare-card").first().getByText("元に戻した", { exact: true }).waitFor();
  await page.getByRole("button", { name: "すべて元に戻す", exact: true }).click();
  await page.getByRole("button", { name: "閉じる", exact: true }).click();
  await page.locator(".pg-compare-pane").waitFor({ state: "hidden" });
  const left = await page.evaluate(() => JSON.stringify(window.playground.canvas.editor.deck).includes("by-agent"));
  assert.equal(left, false);
  await inside(".pg-footer .pg-zoom");
  // The right panel lies over the slide, from the header down to the footer.
  await page.setViewportSize({ width: 420, height: 737 });
  await page.getByRole("button", { name: "プロパティの表示切替", exact: true }).click();
  const [header, panel, bottom] = [await inside(".pg-header"), await inside(".pg-inspector"), await inside(".pg-footer")];
  assert.deepEqual([panel.y, panel.y + panel.height].map(Math.round), [header.y + header.height, bottom.y].map(Math.round));
});

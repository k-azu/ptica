import assert from "node:assert/strict";
import { readFileSync, writeFileSync } from "node:fs";
import { sampleVegaLiteSpec } from "@ptica/extension-vega-lite";
import { strFromU8, unzipSync } from "fflate";
import { PNG } from "pngjs";
import { clickEditorButton } from "../../playwright/editor-controls.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1800, height: 1200 } });

test("llm-check", async ({ context }) => {
  // Without a real model API, this checks the path from a tool call to the preview, the accept, saving and PPTX.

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
  const proposed = await page.evaluate((rect) => {
    const pg = window.playground;
    const before = pg.canvas.editor.deck;
    const read = JSON.parse(pg.proposals.tools.execute("read_deck", {}).content);
    const result = pg.proposals.tools.execute("propose_edits", {
      baseVersion: read.version,
      label: "表・画像・書式",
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
    const pending = pg.proposals.tools.pending()[0];
    return {
      error: result.isError,
      content: result.content,
      unchanged: before === pg.canvas.editor.deck,
      proposalId: pending?.id,
      preview: pending?.proposal.preview,
      before,
    };
  }, tableRect);
  assert.equal(proposed.error, false, proposed.content);
  assert.ok(proposed.unchanged);
  const table = proposed.preview!.slides.at(-1)!.elements.find((e) => e.type === "table")!;
  assert.ok(table.frame.cy > tableRect.height * 12700, "プレビューにも行高の自動拡張を適用する");
  await page.evaluate((id) => window.playground.proposals.accept(id!), proposed.proposalId);
  const current = () => page.evaluate(() => window.playground.canvas.editor.deck);
  assert.deepEqual(await current(), proposed.preview);
  await page.evaluate(() => {
    const pg = window.playground;
    pg.canvas.selectSlide(pg.canvas.editor.deck.slides.length - 1);
  });
  assert.equal(await page.locator('.pg-canvas [data-element-id="llm-table"] .cx-cell').count(), 3);
  assert.equal(await page.locator('.pg-canvas [data-element-id="llm-image"] img').count(), 1);
  await page.evaluate(() => window.playground.canvas.undo());
  assert.deepEqual(await current(), proposed.before);
  await page.evaluate(() => window.playground.canvas.redo());
  assert.deepEqual(await current(), proposed.preview);
  await page.evaluate(async () => {
    const pg = window.playground;
    await pg.open(pg.save());
  });
  assert.deepEqual(await current(), proposed.preview);
  const layoutCheck = await page.evaluate(async () => {
    const pg = window.playground;
    await document.fonts.ready;
    const before = pg.canvas.editor.deck;
    const input = {
      baseVersion: pg.canvas.editor.version,
      label: "実測レイアウト",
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
    const proposed = pg.proposals.tools.execute("propose_edits", input);
    if (proposed.isError) throw new Error(proposed.content);
    const proposalId = JSON.parse(proposed.content).proposalId;
    const pending = pg.proposals.tools.pending().find((p) => p.id === proposalId)!;
    const elements = pending.proposal.preview!.slides.at(-1)!.elements;
    const description = elements.find((e) => e.id === "description")!,
      footer = elements.find((e) => e.id === "footer")!;
    const unchanged = before === pg.canvas.editor.deck;
    const revise = pg.proposals.tools.execute("propose_edits", {
      baseVersion: pg.canvas.editor.version,
      proposalId,
      label: "部分修正",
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
    const nextId = JSON.parse(revise.content).proposalId;
    const pendingRead = pg.proposals.tools.execute("read_deck", { includeModel: true, proposalId: nextId, slideId: "composed" });
    if (pendingRead.isError) throw new Error(pendingRead.content);
    const readSlide = JSON.parse(pendingRead.content).slide;
    const changedBody = readSlide.elements.find((e: { id: string }) => e.id === "description"),
      changedFooter = readSlide.elements.find((e: { id: string }) => e.id === "footer");
    if (changedFooter.frame.y <= footer.frame.y || changedFooter.frame.y < changedBody.frame.y + changedBody.frame.cy + 20 * 12700)
      throw new Error("本文の追記に後続要素が追従していません");
    pg.proposals.accept(nextId);
    const accepted = JSON.stringify(pg.canvas.editor.deck);
    pg.canvas.undo();
    if (JSON.stringify(pg.canvas.editor.deck) !== JSON.stringify(before)) throw new Error("再配置を含む提案が一度のUndoで戻りません");
    pg.canvas.redo();
    if (JSON.stringify(pg.canvas.editor.deck) !== accepted) throw new Error("Redoで計測済み配置を復元できません");
    const report = await pg.canvas.output.inspectSlide("composed");
    return { unchanged, description: description.frame, footer: footer.frame, report };
  });
  assert.equal(layoutCheck.unchanged, true);
  assert.ok(layoutCheck.description.cy > 40 * 12700, "日本語の折り返しを実測する");
  assert.ok(layoutCheck.footer.y >= layoutCheck.description.y + layoutCheck.description.cy, "本文と後続の行が重ならない");
  assert.deepEqual(layoutCheck.report.issues, [], JSON.stringify(layoutCheck.report));
  await page.evaluate(async () => {
    const pg = window.playground;
    const before = JSON.stringify(pg.canvas.editor.deck);
    const propose = (edits: unknown[], proposalId?: string) => {
      const result = pg.proposals.tools.execute("propose_edits", {
        baseVersion: pg.canvas.editor.version,
        label: "自由配置の追従",
        edits,
        ...(proposalId ? { proposalId } : {}),
      });
      if (result.isError) throw new Error(result.content);
      return JSON.parse(result.content).proposalId as string;
    };
    const first = propose([
      { type: "addSlide", id: "free-autofit" },
      {
        type: "addContent",
        slideId: "free-autofit",
        content: { type: "text", id: "page-number", text: "1", x: 40, y: 40, width: 100, fontSize: 14 },
      },
    ]);
    const old = JSON.parse(
      pg.proposals.tools.execute("read_deck", { includeModel: true, proposalId: first, slideId: "free-autofit" }).content,
    ).slide.elements[0].frame;
    const next = propose(
      [
        {
          type: "updateContent",
          elementId: "page-number",
          fontSize: 16,
          fill: "EEEEEE",
          line: { color: "334455", width: 0.75 },
          spaceAfter: 4,
        },
      ],
      first,
    );
    const result = pg.proposals.tools.execute("read_deck", {
      includeModel: true,
      proposalId: next,
      slideId: "free-autofit",
      includePt: true,
    });
    if (result.isError) throw new Error(result.content);
    const read = JSON.parse(result.content);
    if (read.slide.elements[0].frame.cy <= old.cy || read.slide.elements[0].frame.cx !== old.cx)
      throw new Error("14pt→16ptで自由配置テキストの高さが追従しません");
    if (read.pt.slides[0].elements[0].fontSize !== 16) throw new Error("ptの読み取りが編集後の書式と一致しません");
    pg.proposals.accept(next);
    const report = await pg.canvas.output.inspectSlide("free-autofit");
    if (report.issues.length) throw new Error(JSON.stringify(report));
    const accepted = JSON.stringify(pg.canvas.editor.deck);
    pg.canvas.undo();
    if (JSON.stringify(pg.canvas.editor.deck) !== before) throw new Error("自由配置の自動調整をUndoできません");
    pg.canvas.redo();
    if (JSON.stringify(pg.canvas.editor.deck) !== accepted) throw new Error("自由配置の自動調整をRedoできません");
  });
  const headingId = await page.evaluate(async () => {
    const pg = window.playground;
    const background = { kind: "solid", color: { kind: "theme", value: "lt1" } };
    const result = pg.proposals.tools.execute("propose_edits", {
      baseVersion: pg.canvas.editor.version,
      label: "マスターの見出しと標準表",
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
    const proposalId = JSON.parse(result.content).proposalId;
    const first = JSON.parse(pg.proposals.tools.execute("read_deck", { includeModel: true, slideId: "aligned-slide", proposalId }).content);
    const titleId = first.slide.elements.find((el: { placeholder?: { kind: string } }) => el.placeholder?.kind === "title").id as string;
    const revised = pg.proposals.tools.execute("propose_edits", {
      baseVersion: pg.canvas.editor.version,
      proposalId,
      label: "入力枠の本文",
      edits: [{ type: "updateContent", elementId: titleId, text: "業務改善の結果" }],
    });
    if (revised.isError) throw new Error(revised.content);
    pg.proposals.accept(JSON.parse(revised.content).proposalId);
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
  // One proposal and one accept make a slide with text next to a Vega-Lite chart. The chart is drawn at its placed width.
  const chartSlide = await page.evaluate((spec) => {
    const pg = window.playground;
    const creatable = JSON.parse(pg.proposals.tools.execute("get_extensions", {}).content).creatable as { extension: string }[];
    const versions = pg.canvas.editor.version;
    const result = pg.proposals.tools.execute("propose_edits", {
      baseVersion: pg.canvas.editor.version,
      label: "グラフ入りのスライド",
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
    pg.proposals.accept(JSON.parse(result.content).proposalId);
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
  assert.equal(chartSlide.versions, 1, "1回の承認で確定する");
  assert.deepEqual(chartSlide.types, ["shape", "custom"]);
  assert.ok(chartSlide.layout.includes('"elementId":"llm-chart"'), "グラフも配置構造に含める");
  await page.locator('.pg-canvas [data-element-id="llm-chart"] [data-vega-ready="true"]').waitFor();
  assert.deepEqual(errors, []);
  console.log("LLM: 表・画像・実測レイアウト・部分修正・承認・Undo/Redo・保存再読込・PNG・PPTXが合格（out/llm.pptx、out/ai-layout.png）");
});

test("a proposal from the agent waits while a modal dialog is open", async ({ page }) => {
  // The master editor is a modal dialog. A proposal shown behind it could not be closed, and the canvas would refuse to
  // save the masters while it shows the proposal.
  await page.goto(serverURL("playground"));
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await clickEditorButton(page, "マスター編集");
  const editor = page.getByRole("dialog", { name: "マスター編集", exact: true });
  await editor.waitFor();
  // Without the dialog, the canvas counts as idle while the focus is on a button.
  await editor.getByRole("button", { name: "変更を保存して終了", exact: true }).focus();
  const proposed = await page.evaluate(() => {
    const pg = window.playground;
    const result = pg.proposals.tools.execute("propose_edits", {
      baseVersion: pg.canvas.editor.version,
      label: "ダイアログの間に届く提案",
      edits: [
        {
          type: "addTextBox",
          slideId: pg.canvas.editor.deck.slides[pg.canvas.state.slideIndex]!.id,
          id: "dialog-proposal",
          rect: { x: 28, y: 28, width: 200, height: 40 },
          text: "AIの提案",
        },
      ],
    });
    if (result.isError) throw new Error(result.content);
    return {
      id: JSON.parse(result.content).proposalId as string,
      reviewId: pg.reviewId ?? null,
      explicit: pg.canvas.canShowProposal({ trigger: "explicit" }),
      masters: pg.canvas.editor.deck.masters?.length ?? 0,
    };
  });
  assert.equal(proposed.explicit, false);
  assert.equal(proposed.reviewId, null, "the review does not open behind the dialog");
  // The list marks it new. The list is on a tab of its own, which may be hidden.
  await page.locator(".pg-proposal-card[data-new]").filter({ hasText: "ダイアログの間に届く提案" }).waitFor({ state: "attached" });
  await editor.locator(".pg-master-manage > summary").click();
  await editor.getByRole("button", { name: "マスターを追加", exact: true }).click();
  await editor.getByRole("button", { name: "変更を保存して終了", exact: true }).click();
  await editor.waitFor({ state: "hidden" });
  // Once the dialog is closed, the list opens the review of the proposal that waited.
  await page.getByRole("tab", { name: /^AI/ }).click();
  await page
    .locator(".pg-proposal-card")
    .filter({ hasText: "ダイアログの間に届く提案" })
    .getByRole("button", { name: "確認", exact: true })
    .click();
  const after = await page.evaluate(() => {
    const pg = window.playground;
    return {
      masters: pg.canvas.editor.deck.masters?.length ?? 0,
      pending: pg.proposals.tools.pending().map((p) => p.id),
      shown: pg.reviewId ?? null,
    };
  });
  assert.deepEqual(after, { masters: proposed.masters + 1, pending: [proposed.id], shown: proposed.id });
  assert.deepEqual(errors, []);
});

test("a revision takes the place of the proposal under review, and another proposal waits", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const propose = (text: string, { proposalId, slide = 0 }: { proposalId?: string; slide?: number } = {}) =>
    page.evaluate(
      ({ text, proposalId, slide }) => {
        const { canvas, proposals } = window.playground;
        const result = proposals.tools.execute("propose_edits", {
          baseVersion: canvas.editor.version,
          label: text,
          ...(proposalId ? { proposalId } : {}),
          edits: [{ type: "setSlideProps", slideId: canvas.editor.deck.slides[slide]!.id, props: { notes: text } }],
        });
        if (result.isError) throw new Error(result.content);
        return JSON.parse(result.content).proposalId as string;
      },
      { text, proposalId, slide },
    );
  const reviewId = () => page.evaluate(() => window.playground.reviewId ?? null);
  // A proposal that arrives while the person is doing nothing else opens its review at once (L9).
  const first = await propose("最初の提案");
  assert.equal(await reviewId(), first);
  await page.locator(".pg-review-bar-title").filter({ hasText: "最初の提案" }).waitFor();
  const revision = await propose("改訂した提案", { proposalId: first });
  assert.notEqual(revision, first);
  assert.equal(await reviewId(), revision);
  // The review keeps the title of the proposal and says that a revision arrived (R8, B1).
  await page.locator(".pg-review-notice").filter({ hasText: "改訂" }).waitFor();
  // Another request's proposal, on another slide, waits in the list instead of taking over the review.
  await propose("別の提案", { slide: 1 });
  assert.equal(await reviewId(), revision);
  await page.locator(".pg-proposal-card[data-new]").filter({ hasText: "別の提案" }).waitFor({ state: "attached" });
});

test("a modal in a shadow root blocks automatic and explicit reviews until closed", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const states = await page.evaluate(() => {
    const canvas = window.playground.canvas;
    const host = document.body.appendChild(document.createElement("div"));
    const shadow = host.attachShadow({ mode: "open" });
    const dialog = shadow.appendChild(document.createElement("dialog"));
    dialog.append(document.createElement("button"));
    const allowed = () => [canvas.idle, canvas.canShowProposal({ trigger: "explicit" })];
    dialog.showModal();
    const during = allowed();
    dialog.close();
    return [during, allowed()];
  });
  assert.deepEqual(states, [
    [false, false],
    [true, true],
  ]);
});

/** The proposal the agent sends with the notes of a slide, on the document as it is now. */
function proposeNotes(page: import("playwright/test").Page, text: string, slide = 0) {
  return page.evaluate(
    ({ text, slide }) => {
      const { canvas, proposals } = window.playground;
      const result = proposals.tools.execute("propose_edits", {
        baseVersion: canvas.editor.version,
        label: text,
        request: text,
        edits: [{ type: "setSlideProps", slideId: canvas.editor.deck.slides[slide]!.id, props: { notes: text } }],
      });
      if (result.isError) throw new Error(result.content);
      return JSON.parse(result.content).proposalId as string;
    },
    { text, slide },
  );
}

test("the notice's 元に戻す can be pressed over the next review, which redraws on the result", async ({ page }) => {
  await page.goto(serverURL("playground"));
  const first = await proposeNotes(page, "最初のノート");
  const next = await proposeNotes(page, "次のノート", 1);
  assert.equal(await page.evaluate(() => window.playground.reviewId), first);
  await page.locator(".pg-review-accept").click();
  assert.equal(await page.evaluate(() => window.playground.reviewId), next);
  // A real click reaches the notice, so nothing the review draws covers it (decision 2).
  await page.locator(".pg-notice").getByRole("button", { name: "元に戻す" }).click();
  const after = await page.evaluate(() => ({
    notes: window.playground.canvas.editor.deck.slides[0]!.notes ?? "",
    reviewId: window.playground.reviewId,
  }));
  assert.equal(after.reviewId, next);
  assert.notEqual(after.notes, "最初のノート");
  await page.locator(".pg-review-accept").filter({ hasText: "すべて反映" }).waitFor();
  assert.equal(await page.locator(".pg-review-accept").isEnabled(), true);
});

test("the group of overlapping proposals keeps its text readable in light and dark VS Code themes", async ({ page }) => {
  await page.goto(serverURL("playground"));
  await proposeNotes(page, "表紙のノートを短くする");
  await proposeNotes(page, "表紙のノートを強調する");
  await page.evaluate(() => window.playground.closeReview());
  const group = page.locator(".pg-proposal-group-warn");
  await group.waitFor({ state: "attached" });
  const contrasts = () =>
    group.evaluate((node) => {
      const channels = (color: string) => {
        const numbers = color.match(/[\d.]+/g)!.map(Number);
        return color.startsWith("color(") ? numbers.slice(0, 3).map((value) => value * 255) : numbers.slice(0, 3);
      };
      const luminance = (color: string) => {
        const [r, g, b] = channels(color).map((value) => {
          const c = value / 255;
          return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
        });
        return 0.2126 * r! + 0.7152 * g! + 0.0722 * b!;
      };
      const ground = luminance(getComputedStyle(node).backgroundColor);
      const contrast = (selector: string) => {
        const text = luminance(getComputedStyle(node.querySelector(selector)!).color);
        return (Math.max(text, ground) + 0.05) / (Math.min(text, ground) + 0.05);
      };
      return { title: contrast(".pg-proposal-group-title"), warning: contrast(".pg-proposal-warn"), names: contrast("li") };
    });
  for (const [part, ratio] of Object.entries(await contrasts())) assert.ok(ratio >= 4.5, `light ${part}: ${ratio.toFixed(2)}`);
  // The variables a dark VS Code theme gives the webview, on the class VS Code puts on the body.
  await page.evaluate(() => {
    document.body.classList.add("vscode-dark");
    const theme: Record<string, string> = {
      "--vscode-foreground": "#cccccc",
      "--vscode-descriptionForeground": "#9d9d9d",
      "--vscode-editor-background": "#1f1f1f",
      "--vscode-sideBar-background": "#181818",
      "--vscode-input-background": "#313131",
      "--vscode-panel-border": "#2b2b2b",
    };
    for (const [name, value] of Object.entries(theme)) document.documentElement.style.setProperty(name, value);
  });
  for (const [part, ratio] of Object.entries(await contrasts())) assert.ok(ratio >= 4.5, `dark ${part}: ${ratio.toFixed(2)}`);
});

test("the columns of a comparison keep their gap, so the chosen one's outline clears the next caption", async ({ page }) => {
  await page.goto(serverURL("playground"));
  await proposeNotes(page, "表紙のノートを短くする");
  await proposeNotes(page, "表紙のノートを強調する");
  await page.locator(".pg-review-choice").nth(1).waitFor();
  const rows = await page.locator(".pg-review-columns").evaluateAll((nodes) =>
    nodes.map((row) => {
      const box = row.getBoundingClientRect();
      const gap = Number.parseFloat(getComputedStyle(row).columnGap);
      const figures = [...row.querySelectorAll<HTMLElement>(".pg-review-figure")].map((figure) => {
        const rect = figure.getBoundingClientRect();
        const style = getComputedStyle(figure);
        const outline = figure.hasAttribute("data-chosen")
          ? Number.parseFloat(style.outlineOffset) + Number.parseFloat(style.outlineWidth)
          : 0;
        return { left: rect.left, right: rect.right, outline };
      });
      return { left: box.left, right: box.right, gap, figures };
    }),
  );
  assert.ok(rows.length > 0);
  for (const row of rows) {
    assert.equal(row.figures.length, 3, "The slide before the proposals and the two proposals");
    assert.ok(row.figures[0]!.left >= row.left - 0.5 && row.figures.at(-1)!.right <= row.right + 0.5, "The columns fit the card");
    for (const [i, figure] of row.figures.slice(1).entries()) {
      const before = row.figures[i]!;
      assert.ok(figure.left - before.right >= row.gap - 0.5, `column ${i + 1} keeps the gap: ${figure.left - before.right}`);
      // The outline of the chosen column leaves room before the caption of the column next to it (U2).
      assert.ok(figure.left - (before.right + before.outline) >= 8, "The outline clears the next caption");
      assert.ok(figure.left - figure.outline - before.right >= 8, "The outline clears the caption before it");
    }
  }
});

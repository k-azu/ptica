import assert from "node:assert/strict";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import { type CustomElement, createEmptyDeck, createFrame, createSlide, type Slide } from "@ptica/extension-office/model";
import { createVegaLite, sampleVegaLiteSpec } from "@ptica/extension-vega-lite";
import { unzipSync } from "fflate";
import type { Browser, Frame } from "playwright";
import * as vscode from "vscode";
import { timeBudget } from "../../../tools/timing-budget.ts";
import { bridgeRequest } from "../src/bridge.ts";

export async function checkExtensions(root: vscode.Uri, browser: Browser): Promise<void> {
  const config = vscode.workspace.getConfiguration("ptica");
  for (const layout of ["standard", "canvas"] as const) {
    await config.update("editorLayout", layout, vscode.ConfigurationTarget.Workspace);
    const uri = vscode.Uri.joinPath(root, `slides/拡張-${layout}.ptica`);
    await vscode.commands.executeCommand("ptica.newDocument", { target: uri });
    const readSaved = async () => loadDocument(await vscode.workspace.fs.readFile(uri));
    const call = (name: string, args: Record<string, unknown> = {}) =>
      bridgeRequest(root.fsPath, "/call", { name, arguments: { document: uri.toString(), ...args } });
    const read = async () => (await call("read_deck", { includeModel: true, slideId: "slide-1" })) as { version: number; slide: Slide };
    // Edits and saving do not make images of charts. Exporting a PPTX draws them.
    const assertSavedWithoutImage = async (chart: CustomElement) => {
      const saved = (await readSaved()).deck.slides
        .flatMap((slide) => slide.elements)
        .find((element): element is CustomElement => element.id === chart.id);
      assert.ok(saved);
      assert.deepEqual(saved.data, chart.data);
      assert.equal(saved.fallback, undefined, "Saving writes the chart without an image of it.");
    };
    // The PPTX has a picture with the chart's name that shows a drawn PNG.
    const exportsChartImage = async (name: string, chart: CustomElement) => {
      const file = vscode.Uri.joinPath(root, name);
      await vscode.commands.executeCommand("ptica.exportWith", "pptx", file);
      const parts = unzipSync(await vscode.workspace.fs.readFile(file));
      const text = (part: string) => new TextDecoder().decode(parts[part]);
      const escaped = chart.name.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
      return Object.keys(parts).some((slide) => {
        if (!/^ppt\/slides\/slide\d+\.xml$/.test(slide)) return false;
        const picture = text(slide)
          .split("<p:pic>")
          .slice(1)
          .find((entry) => entry.includes(`name="${escaped}"`));
        const embed = picture && /r:embed="([^"]+)"/.exec(picture)?.[1];
        if (!embed) return false;
        const relations = text(slide.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels"));
        const relation = relations.split("<Relationship ").find((entry) => entry.includes(`Id="${embed}"`));
        const target = relation && /Target="\.\.\/media\/([^"]+\.png)"/.exec(relation)?.[1];
        return Boolean(target && (parts[`ppt/media/${target}`]?.length ?? 0) > 500);
      });
    };
    const card = async () => (await read()).slide.elements.find((e): e is CustomElement => e.type === "custom");
    let frame: Frame | undefined;
    for (let i = 0; i < 60 && !frame; i++) {
      for (const context of browser.contexts())
        for (const page of context.pages())
          for (const candidate of page.frames())
            if (
              await candidate
                .locator(layout === "canvas" ? '[data-canvas-toolbar="true"]' : ".pg-document-title")
                .filter(layout === "canvas" ? {} : { hasText: "拡張-standard" })
                .count()
                .catch(() => 0)
            )
              frame = candidate;
      if (!frame) await new Promise((resolve) => setTimeout(resolve, 100));
    }
    assert.ok(frame);
    if (layout === "canvas") assert.equal(await frame.locator("#app header, #app .pg-inspector, #app .pg-slides").count(), 0);
    for (const name of ["KPIカードを挿入", "Vega-Liteグラフを挿入", "一系列の棒グラフを挿入"])
      assert.equal(
        await frame.getByRole("button", { name, exact: true, includeHidden: true }).count(),
        0,
        "検証・拡張用の挿入ボタンを表示しない",
      );
    await call("propose_extension", {
      baseVersion: (await read()).version,
      command: "example.kpi.insert",
      label: "検証用KPIを提案から追加",
      arguments: { slideId: "slide-1", id: "kpi-test", data: { title: "売上", value: 120, unit: "万円", color: "E8F0FF" } },
    });
    assert.equal(await card(), undefined);
    // 反映には時間がかかり、ボタンを連続して押しやすい。2回目は処理中として受け付けず、誤りも出さない。
    const accept = frame.getByRole("button", { name: "提案を反映", exact: true });
    await accept.dblclick();
    await frame.locator("#proposal").waitFor({ state: "detached" });
    // 2回目の依頼の誤りは反映の完了と前後して届くので、しばらく出ないことを確かめる。
    for (let i = 0; i < 20; i++) {
      assert.equal(await frame.locator("#error").textContent(), "", "反映ボタンの連続クリックで誤りを表示しない");
      await new Promise((resolve) => setTimeout(resolve, 50));
    }
    for (let i = 0; i < 40 && !(await card()); i++) await new Promise((resolve) => setTimeout(resolve, 50));
    const initial = (await card())!;
    assert.equal(initial.extension, "example:kpi");
    assert.equal((initial.data as { value: number }).value, 120);
    await frame.locator(`.pg-canvas .cx-element[data-element-id="${initial.id}"]`).waitFor({ state: "visible" });
    if (layout === "standard") {
      await frame.locator(`.pg-canvas .cx-element[data-element-id="${initial.id}"]`).click();
      await frame.getByLabel("KPIの値", { exact: true }).fill("240");
      await frame.getByLabel("KPIの値", { exact: true }).press("Tab");
      for (let i = 0; i < 40 && (await card())!.data && ((await card())!.data as { value: number }).value !== 240; i++)
        await new Promise((resolve) => setTimeout(resolve, 50));
      assert.equal(((await card())!.data as { value: number }).value, 240);
    }
    const before = await card();
    const state = await read();
    const proposal = (await call("propose_extension", {
      baseVersion: state.version,
      command: "example.kpi.update",
      label: "KPIの更新",
      arguments: { elementId: initial.id, data: { title: "予測", value: 360, unit: "万円", color: "DDEEFF" } },
    })) as { proposalId: string };
    assert.deepEqual(await card(), before, "提案だけでは正本を変更しない");
    await vscode.commands.executeCommand("ptica.acceptProposal", proposal.proposalId);
    assert.equal(((await card())!.data as { value: number }).value, 360);
    await vscode.commands.executeCommand("undo");
    assert.deepEqual(await card(), before);
    await vscode.commands.executeCommand("redo");
    await vscode.commands.executeCommand("workbench.action.files.save");
    const saved = await readSaved();
    assert.deepEqual(
      saved.deck.slides[0]!.elements.find((e) => e.id === initial.id),
      await card(),
    );
    const output = vscode.Uri.joinPath(root, `kpi-${layout}.json`);
    await vscode.commands.executeCommand("ptica.exportWith", "example.kpi.json", output);
    const exported = JSON.parse(Buffer.from(await vscode.workspace.fs.readFile(output)).toString());
    assert.equal(exported[0].data.value, 360);
    const pptx = vscode.Uri.joinPath(root, `kpi-${layout}.pptx`);
    await vscode.commands.executeCommand("ptica.exportWith", "pptx", pptx);
    assert.ok((await vscode.workspace.fs.stat(pptx)).size > 1000);
    await call("propose_extension", {
      baseVersion: (await read()).version,
      command: "vegaLite.insert",
      label: "LLMからグラフを追加",
      arguments: { slideId: "slide-1", id: "vega-test", spec: sampleVegaLiteSpec },
    });
    await frame.locator('#proposal [data-vega-ready="true"]').waitFor();
    assert.equal(
      (await read()).slide.elements.some((element) => element.id === "vega-test"),
      false,
    );
    await frame.getByRole("button", { name: "提案を反映", exact: true }).click();
    await frame.locator("#proposal").waitFor({ state: "detached" });
    const graph = async () =>
      (await read()).slide.elements.find(
        (element): element is CustomElement => element.type === "custom" && element.extension === "ptica:vega-lite",
      );
    const firstGraph = (await graph())!;
    assert.ok(firstGraph);
    assert.equal(firstGraph.fallback, undefined, "Adding a chart does not wait for an image of it.");
    await frame.locator(`.pg-canvas .cx-element[data-element-id="${firstGraph.id}"] [data-vega-ready="true"]`).waitFor();
    // Moving a chart reaches the document, and one undo moves it back. The move once waited for
    // an image of the chart and did not reach the text within a minute.
    await frame.locator(`.pg-canvas .cx-element[data-element-id="${firstGraph.id}"]`).first().click({ force: true });
    await frame.page().keyboard.press("ArrowRight");
    for (let i = 0; i < 50 && (await graph())!.frame.x === firstGraph.frame.x; i++)
      await new Promise((resolve) => setTimeout(resolve, 100));
    assert.notEqual((await graph())!.frame.x, firstGraph.frame.x, "Moving a chart reaches the document.");
    await vscode.commands.executeCommand("undo");
    assert.deepEqual(await graph(), firstGraph, "One undo moves the chart back.");
    const graphProposal = (await call("propose_extension", {
      baseVersion: (await read()).version,
      command: "vegaLite.setParameter",
      label: "フィルタを保存",
      arguments: { elementId: firstGraph.id, name: "minimum", value: 30 },
    })) as { proposalId: string };
    await vscode.commands.executeCommand("ptica.acceptProposal", graphProposal.proposalId);
    let changedGraph = (await graph())!;
    assert.notDeepEqual(changedGraph.data, firstGraph.data);
    await vscode.commands.executeCommand("undo");
    assert.deepEqual(await graph(), firstGraph, "One undo restores the chart.");
    await vscode.commands.executeCommand("redo");
    assert.deepEqual(await graph(), changedGraph);
    await frame.locator(`.pg-canvas .cx-element[data-element-id="${firstGraph.id}"]`).click();
    await frame.getByRole("button", { name: "グラフを操作", exact: true }).click();
    const range = frame.locator('.pg-canvas input[type="range"]');
    await range.fill("40");
    await range.dispatchEvent("input");
    assert.deepEqual(await graph(), changedGraph, "内部の操作だけでは文書に保存しない");
    await frame.getByRole("button", { name: "現在の状態を保存", exact: true }).click();
    for (let i = 0; i < 80 && ((await graph())!.data as { spec: { params: { value: number }[] } }).spec.params[0]!.value !== 40; i++)
      await new Promise((resolve) => setTimeout(resolve, 100));
    const savedStateGraph = (await graph())!;
    assert.equal((savedStateGraph.data as { spec: { params: { value: number }[] } }).spec.params[0]!.value, 40);
    assert.equal(savedStateGraph.fallback, undefined);
    await frame.getByRole("button", { name: "グラフの操作を終了", exact: true }).click();
    await vscode.commands.executeCommand("undo");
    assert.deepEqual(await graph(), changedGraph, "One undo restores the chart state saved in the view.");
    await vscode.commands.executeCommand("redo");
    assert.deepEqual(await graph(), savedStateGraph);
    changedGraph = savedStateGraph;
    await vscode.commands.executeCommand("workbench.action.files.save");
    await assertSavedWithoutImage(changedGraph);
    const beforeExport = await read();
    assert.ok(await exportsChartImage(`vega-${layout}.pptx`, changedGraph), "Exporting a PPTX draws the chart as an image.");
    assert.deepEqual(await read(), beforeExport, "Exporting does not change the document.");
    const warningSpec = {
      data: {
        values: [
          { category: "A", value: 2 },
          { category: "B", value: 1 },
        ],
      },
      layer: [
        {
          mark: "bar",
          encoding: { x: { field: "category", type: "nominal", sort: "ascending" }, y: { field: "value", type: "quantitative" } },
        },
        {
          mark: { type: "circle", size: 80 },
          params: [{ name: "nearestHover", select: { type: "point", nearest: true, on: "pointerover", fields: ["category"] } }],
          encoding: {
            x: { field: "category", type: "nominal", sort: "descending" },
            y: { field: "value", type: "quantitative" },
            color: { condition: { param: "nearestHover", empty: false, value: "#f97316" }, value: "#2563eb" },
          },
        },
      ],
    };
    await call("propose_extension", {
      baseVersion: (await read()).version,
      command: "vegaLite.update",
      label: "並び順に警告があるlayerを反映",
      arguments: { elementId: firstGraph.id, spec: warningSpec },
    });
    await frame.locator('#proposal [data-vega-ready="true"]').last().waitFor();
    assert.deepEqual(await graph(), changedGraph, "警告のある提案もプレビューだけでは正本を変えない");
    await frame.getByRole("button", { name: "提案を反映", exact: true }).click();
    await frame.locator("#proposal").waitFor({ state: "detached" });
    const warningGraph = (await graph())!;
    assert.deepEqual(warningGraph.data, { spec: warningSpec });
    await vscode.commands.executeCommand("undo");
    assert.deepEqual(await graph(), changedGraph);
    await vscode.commands.executeCommand("redo");
    assert.deepEqual(await graph(), warningGraph);
    await frame.locator(`.pg-canvas .cx-element[data-element-id="${firstGraph.id}"]`).click();
    await frame.getByRole("button", { name: "グラフを操作", exact: true }).click();
    const nearPoint = frame.locator(`.pg-canvas .cx-element[data-element-id="${firstGraph.id}"] .mark-symbol.role-mark path`).first();
    const pointBox = (await nearPoint.boundingBox())!;
    await frame.page().mouse.move(pointBox.x + pointBox.width / 2 + 20, pointBox.y + pointBox.height / 2 + 20);
    await frame.waitForFunction(
      (id) =>
        [...document.querySelectorAll(`.pg-canvas .cx-element[data-element-id="${id}"] .mark-symbol.role-mark path`)].some(
          (node) => node.getAttribute("fill") === "#f97316",
        ),
      firstGraph.id,
    );
    assert.deepEqual(await graph(), warningGraph, "nearestホバーは一時表示として扱う");
    await frame.getByRole("button", { name: "グラフの操作を終了", exact: true }).click();
    const png = (await call("render_slide", { slideId: "slide-1", width: 640 })) as { mimeType: string };
    assert.equal(png.mimeType, "image/png");
    await vscode.commands.executeCommand("workbench.action.files.save");
    await assertSavedWithoutImage(warningGraph);
    assert.ok(await exportsChartImage(`vega-warning-${layout}.pptx`, warningGraph));
    const textProposal = (await call("propose_extension", {
      baseVersion: (await read()).version,
      command: "example.textCard.insert",
      label: "本文カードを追加",
      arguments: { slideId: "slide-1", id: "text-card-test", title: "見出し", body: "本文" },
    })) as { proposalId: string };
    await vscode.commands.executeCommand("ptica.acceptProposal", textProposal.proposalId);
    const textCard = async () =>
      (await read()).slide.elements.find((e): e is CustomElement => e.id === "text-card-test" && e.type === "custom");
    const textValue = async (slot: string) =>
      (await textCard())!
        .textSlots![slot]!.paragraphs.map((p) => p.inlines.map((r) => (r.type === "text" ? r.text : "\n")).join(""))
        .join("\n");
    const body = frame.locator('.pg-canvas [data-element-id="text-card-test"] [data-text-slot="body"]');
    await body.dblclick();
    await frame.page().keyboard.press("Control+a");
    await frame.page().keyboard.insertText("人間の本文");
    for (let i = 0; i < 40 && (await textValue("body")) !== "人間の本文"; i++) await new Promise((resolve) => setTimeout(resolve, 50));
    assert.equal(await textValue("body"), "人間の本文");
    await frame.page().keyboard.press("Escape");
    const titleProposal = (await call("propose_extension", {
      baseVersion: (await read()).version,
      command: "example.textCard.title",
      label: "見出しを変更",
      arguments: { elementId: "text-card-test", text: "LLMの見出し" },
    })) as { proposalId: string };
    await vscode.commands.executeCommand("ptica.acceptProposal", titleProposal.proposalId);
    assert.equal(await textValue("title"), "LLMの見出し");
    await vscode.commands.executeCommand("undo");
    assert.equal(await textValue("title"), "見出し");
    assert.equal(await textValue("body"), "人間の本文");
    await vscode.commands.executeCommand("redo");
    await vscode.commands.executeCommand("workbench.action.files.save");
    const savedTextCard = await textCard();
    assert.deepEqual(
      (await readSaved()).deck.slides[0]!.elements.find((e) => e.id === "text-card-test"),
      savedTextCard,
    );
    await vscode.commands.executeCommand("ptica.exportWith", "pptx", vscode.Uri.joinPath(root, `text-card-${layout}.pptx`));
    await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
    await vscode.commands.executeCommand("vscode.open", uri);
    assert.deepEqual(await graph(), warningGraph, "警告のある図も仕様と画像を保存・再読込する");
    assert.deepEqual(await textCard(), savedTextCard, "名前付き本文を保存・再読込する");
    assert.deepEqual((await card())!.data, { title: "予測", value: 360, unit: "万円", color: "DDEEFF" });
    await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
  }
  await config.update("editorLayout", "standard", vscode.ConfigurationTarget.Workspace);
  await checkChartExportTime(root, browser);
  console.log(
    "VSCode実機: 標準UI/Canvasで挿入ボタン非表示・LLM経由のKPI・Vega-Lite作成・プロパティ・提案・Undo/Redo・保存再読込・警告/nearestを含む図の反映・近傍ホバー・名前付き本文の直接編集とLLM変更・Exporter選択が合格",
  );
}

/**
 * Exporting a PPTX draws every chart as an image in the webview. Each image once waited a second for the webview to
 * go idle before it was encoded, so a deck of 171 charts took three minutes to export.
 */
async function checkChartExportTime(root: vscode.Uri, browser: Browser): Promise<void> {
  const count = 10;
  const deck = createEmptyDeck();
  for (let i = 0; i < count; i++)
    deck.slides.push(
      createSlide(`charts-${i}`, [createVegaLite(`chart-${i}`, createFrame(731520, 1587500, 10728960, 4953000), sampleVegaLiteSpec)]),
    );
  const uri = vscode.Uri.joinPath(root, "slides/charts.ptica");
  await vscode.workspace.fs.writeFile(uri, saveDocument(deck, {}));
  await vscode.commands.executeCommand("vscode.open", uri);
  let ready = false;
  for (let i = 0; i < 100 && !ready; i++) {
    for (const context of browser.contexts())
      for (const page of context.pages())
        for (const frame of page.frames())
          if (
            await frame
              .locator('.pg-canvas [data-element-id="chart-0"] [data-vega-ready="true"]')
              .count()
              .catch(() => 0)
          )
            ready = true;
    if (!ready) await new Promise((resolve) => setTimeout(resolve, 100));
  }
  assert.ok(ready, "The editor shows the first chart.");
  const file = vscode.Uri.joinPath(root, "charts.pptx");
  const start = performance.now();
  await vscode.commands.executeCommand("ptica.exportPptx", file);
  const elapsed = performance.now() - start;
  const media = Object.keys(unzipSync(await vscode.workspace.fs.readFile(file))).filter((path) => /^ppt\/media\/[^/]+\.png$/.test(path));
  assert.equal(media.length, count, "The PPTX has an image of each chart.");
  timeBudget(`PPTX export of ${count} charts in VS Code`, elapsed, 5000);
  await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
}

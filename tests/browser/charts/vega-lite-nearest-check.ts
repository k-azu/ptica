import assert from "node:assert/strict";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { loadDocument } from "../../../packages/document/src/index.ts";
import { clickEditorButton } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1800, height: 1200 },
  launchOptions: measurementFonts,
});

test("vega-lite-nearest-check", async ({ context }) => {
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  await clickEditorButton(page, "スライドを追加");
  mkdirSync("out", { recursive: true });
  for (const kind of ["hover", "line", "click"] as const) {
    const layered = kind === "line";
    const values = [
      { id: "a", x: 0, y: 10, series: "A" },
      { id: "b", x: 50, y: 70, series: "A" },
      { id: "c", x: 100, y: 20, series: "A" },
      ...(layered
        ? [
            { id: "d", x: 0, y: 60, series: "B" },
            { id: "e", x: 50, y: 20, series: "B" },
            { id: "f", x: 100, y: 80, series: "B" },
          ]
        : []),
    ];
    const point = {
      mark: { type: "circle", size: 70, tooltip: true },
      params: [
        {
          name: "pick",
          select: {
            type: "point",
            nearest: true,
            on: kind === "click" ? "click" : "pointerover",
            ...(layered ? { encodings: ["x"] } : { fields: ["id"] }),
          },
        },
      ],
      encoding: { color: { condition: { param: "pick", empty: false, value: "#f97316" }, value: "#2563eb" } },
    };
    const spec = {
      data: { values },
      encoding: { x: { field: "x", type: "quantitative" }, y: { field: "y", type: "quantitative" } },
      ...(layered
        ? { layer: [{ mark: { type: "line", color: "#cbd5e1" }, encoding: { detail: { field: "series", type: "nominal" } } }, point] }
        : { ...point, encoding: { ...point.encoding, x: { field: "x", type: "quantitative" }, y: { field: "y", type: "quantitative" } } }),
    };
    const proposal = await page.evaluate(
      ({ spec, kind }) => {
        const p = window.playground;
        const content = { type: "custom", extension: "ptica:vega-lite", id: "nearest", x: 80, y: 80, width: 480, input: { spec } };
        const result =
          kind === "hover"
            ? p.proposals.tools.execute("propose_edits", {
                baseVersion: p.canvas.editor.version,
                edits: [{ type: "addContent", slideId: p.canvas.state.slideId, content }],
                label: "nearestを含む提案",
              })
            : p.proposals.tools.execute("propose_extension", {
                baseVersion: p.canvas.editor.version,
                command: "vegaLite.update",
                arguments: { elementId: "nearest", spec },
                label: "nearestを含む提案",
              });
        return { result, id: p.proposals.tools.pending()[0]?.id };
      },
      { spec, kind },
    );
    assert.equal(proposal.result.isError, false, proposal.result.content);
    assert.ok(proposal.id);
    await page.evaluate((id) => {
      const p = window.playground;
      p.proposals.accept(id);
      p.canvas.select(["nearest"]);
      p.canvas.startCustomInteraction("nearest");
    }, proposal.id);
    const chart = page.locator('.pg-canvas [data-element-id="nearest"]');
    await chart.locator('[data-vega-ready="true"]').waitFor();
    const points = chart.locator(".mark-symbol.role-mark path");
    assert.equal(await points.count(), values.length);
    const box = (await points.nth(1).boundingBox())!;
    // 点自体には触れず、近傍の透明な選択領域を操作する。
    const x = box.x + box.width / 2 + 18,
      y = box.y + box.height / 2 + (layered ? 50 : 18);
    await page.mouse.move(x, y);
    if (kind === "click") await page.mouse.click(x, y);
    await page.waitForFunction(
      (expected) =>
        [...document.querySelectorAll('.pg-canvas [data-element-id="nearest"] .mark-symbol.role-mark path')].filter(
          (node) => node.getAttribute("fill") === "#f97316",
        ).length === expected,
      layered ? 2 : 1,
    );
    const before = await page.evaluate(() => {
      const p = window.playground;
      return p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!.elements.at(-1)!;
    });
    assert.equal(await page.evaluate(() => window.playground.canvas.saveCustomState("nearest")), true);
    const saved = await page.evaluate(() => {
      const p = window.playground;
      return p.canvas.editor.deck.slides[p.canvas.state.slideIndex]!.elements.at(-1)!;
    });
    if (kind === "click") {
      assert.ok(saved.type === "custom");
      assert.deepEqual((saved.data as { spec: { params: { value: unknown }[] } }).spec.params[0]!.value, [{ id: "b" }]);
      await page.evaluate(() => window.playground.canvas.undo());
      await page.evaluate(() => window.playground.canvas.redo());
    } else assert.deepEqual(saved, before, "ホバーは固定保存しない");
    const bytes = new Uint8Array(await page.evaluate(() => Array.from(window.playground.save())));
    const archive = loadDocument(bytes);
    const graph = archive.deck.slides.flatMap((s) => s.elements).find((e) => e.id === "nearest")!;
    // Saving keeps the chart without an image of it, and an export draws it.
    assert.equal(graph.type, "custom");
    assert.ok(!archive.deck.assets.some((asset) => asset.id.startsWith("snapshot-")));
    const download = page.waitForEvent("download");
    await page.evaluate(() => window.playground.downloadPptx());
    const pptx = readFileSync((await (await download).path())!);
    assert.ok(pptx.length > 1000);
    writeFileSync(`out/vega-nearest-${kind}.ptica`, bytes);
    writeFileSync(`out/vega-nearest-${kind}.pptx`, pptx);
    await page.evaluate(async (bytes) => {
      const p = window.playground;
      await p.open(new Uint8Array(bytes));
      p.canvas.selectSlide(p.canvas.editor.deck.slides.findIndex((slide) => slide.elements.some((element) => element.id === "nearest")));
    }, Array.from(bytes));
    await chart.locator('[data-vega-ready="true"]').waitFor();
    assert.equal(
      await points.evaluateAll((nodes) => nodes.filter((node) => node.getAttribute("fill") === "#f97316").length),
      kind === "click" ? 1 : 0,
    );
    console.log(`nearest ${kind}: 提案・近傍操作・状態保存・文書再読込・PPTX 合格`);
  }
  assert.deepEqual(errors, []);
});

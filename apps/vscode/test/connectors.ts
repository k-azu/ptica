import assert from "node:assert/strict";
import { isDeepStrictEqual } from "node:util";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import {
  connectorPathPoints,
  createEmptyDeck,
  createFrame,
  createFreeform,
  createGroup,
  createLine,
  createShape,
  createSlide,
  type Deck,
  lineEndpoints,
  points,
  type ShapeElement,
  type Slide,
} from "@ptica/extension-office/model";
import type { Browser, Frame } from "playwright";
import { PNG } from "pngjs";
import * as vscode from "vscode";
import { bridgeRequest } from "../src/bridge.ts";
import { decodeProject, encodeProject } from "../src/project.ts";

async function waitFor(check: () => Promise<boolean>, message: string) {
  for (let i = 0; i < 100; i++) {
    if (await check()) return;
    await new Promise((resolve) => setTimeout(resolve, 100));
  }
  assert.fail(message);
}
async function editorFrame(browser: Browser): Promise<Frame> {
  let found: Frame | undefined;
  await waitFor(async () => {
    for (const context of browser.contexts())
      for (const page of context.pages())
        for (const frame of page.frames())
          if (
            (await frame
              .locator(".pg-document-title")
              .filter({ hasText: "コネクタ検証" })
              .count()
              .catch(() => 0)) &&
            (await frame
              .frameElement()
              .then((el) => el.isVisible())
              .catch(() => false))
          )
            found = frame;
    return !!found;
  }, "コネクタのWebviewが表示される");
  return found!;
}
/** 0.5pt幅の歯を持つ図形。200%なら1画素幅の縦線が8本見える。 */
function zoomSample() {
  const nodes = [{ x: points(120), y: points(40) }];
  for (let i = 0; i < 8; i++) {
    const x = points(120 + i);
    nodes.push(
      { x, y: points(50) },
      { x: x + points(0.5), y: points(50) },
      { x: x + points(0.5), y: points(42) },
      { x: x + points(1), y: points(42) },
    );
  }
  nodes.push({ x: points(128), y: points(40) });
  const shape = createFreeform("zoom-sample", nodes, true);
  shape.line = { kind: "none" };
  shape.fill = { kind: "solid", color: { kind: "rgb", value: "000000" } };
  return shape;
}

export async function checkConnectors(root: vscode.Uri, browser: Browser): Promise<void> {
  for (const archive of [false, true]) {
    const deck = createEmptyDeck();
    const c: ShapeElement = {
      ...createLine("c", { x: 1000000, y: 1000000 }, { x: 5000000, y: 3000000 }),
      geometry: "bentConnector3",
      connections: { start: { elementId: "a", side: "right" }, end: { elementId: "b", side: "left" } },
    };
    const other: ShapeElement = {
      ...createLine("other", { x: 2000000, y: 4000000 }, { x: 6000000, y: 6000000 }),
      geometry: "bentConnector3",
      adjustments: { adj1: 30000 },
    };
    const grouped = createGroup("outer", [createGroup("inner", [other], { rot: 10800000, flipH: true })], { rot: 10800000, flipH: true });
    deck.slides.push(
      createSlide("slide-1", [
        c,
        grouped,
        createShape("a", "rect", createFrame(0, 500000, 1000000, 1000000)),
        createShape("b", "rect", createFrame(5000000, 2500000, 1000000, 1000000)),
        zoomSample(),
        { ...createLine("elbow", { x: 6500000, y: 1500000 }, { x: 9500000, y: 3500000 }), geometry: "bentConnector2" },
      ]),
    );
    const uri = vscode.Uri.joinPath(root, `slides/コネクタ検証.${archive ? "cupptx" : "cupptx.json"}`);
    await vscode.workspace.fs.writeFile(uri, archive ? saveDocument(deck, {}) : Buffer.from(encodeProject(deck)));
    const open = () => vscode.commands.executeCommand("vscode.openWith", uri, archive ? "cupptx.archive" : "cupptx.editor");
    await open();
    const frame = await editorFrame(browser),
      page = frame.page();
    const zoom = frame.getByLabel("表示倍率", { exact: true });
    await zoom.selectOption("2");
    const sample = frame.locator('.pg-canvas .cx-element[data-element-id="zoom-sample"]');
    await sample.scrollIntoViewIfNeeded();
    const box = (await sample.boundingBox())!;
    const pixels = PNG.sync.read(await page.screenshot({ scale: "css" }));
    const y = Math.round(box.y + box.height * 0.65);
    const values = Array.from({ length: Math.round(box.width) }, (_, i) => pixels.data[(y * pixels.width + Math.round(box.x) + i) * 4]!);
    assert.equal(box.width, 16, "8pt幅の図形を200%で表示する");
    const darkRuns = values.filter((value, i) => value < 64 && (i === 0 || values[i - 1]! >= 64));
    assert.equal(darkRuns.length, 8, "200%で0.5pt幅の細線を8本描き分ける");
    await zoom.selectOption("fit");
    const read = async () =>
      (await bridgeRequest(root.fsPath, "/call", {
        name: "read_deck",
        arguments: { document: uri.toString(), includeModel: true, slideId: "slide-1" },
      })) as {
        version: number;
        slide: Slide;
      };
    const shape = async () => (await read()).slide.elements[0] as ShapeElement;
    await frame.locator('.cx-element[data-element-id="c"] path').last().click();
    const drag = async (dx: number, dy: number, shift = false, alt = false) => {
      const before = (await read()).version;
      const h = (await frame.locator('[data-handle="adjust:0"]').boundingBox())!;
      if (shift) await page.keyboard.down("Shift");
      if (alt) await page.keyboard.down("Alt");
      await page.mouse.move(h.x + h.width / 2, h.y + h.height / 2);
      await page.mouse.down();
      await page.mouse.move(h.x + h.width / 2 + dx, h.y + h.height / 2 + dy, { steps: 6 });
      await page.mouse.up();
      if (alt) await page.keyboard.up("Alt");
      if (shift) await page.keyboard.up("Shift");
      await waitFor(async () => (await read()).version > before, "ハンドル操作がVSCodeの文書へ反映される");
    };
    const canvas = (await frame.locator(".pg-canvas").boundingBox())!;
    const delta = (200000 * canvas.width) / deck.slideSize.cx + 4;
    await drag(delta, 0);
    assert.equal(connectorPathPoints(await shape())[1]!.x, 3200000, "入れ子グループ内の辺へ吸着する");
    assert.deepEqual(lineEndpoints(await shape()), lineEndpoints(c));
    await vscode.commands.executeCommand("undo");
    await waitFor(async () => isDeepStrictEqual(await shape(), c), "ネイティブUndoで吸着前へ戻る");
    await drag(delta, 0, false, true);
    assert.ok(connectorPathPoints(await shape())[1]!.x > 3200000 + (2 * deck.slideSize.cx) / canvas.width, "Altで吸着を解除できる");
    await drag(0, 45, false, true);
    const turned = await shape();
    assert.equal(turned.frame.rot, 5400000);
    assert.deepEqual(lineEndpoints(turned), lineEndpoints(c));
    assert.deepEqual(turned.connections, c.connections);
    await drag(0, 45, true, true);
    const added = await shape();
    assert.equal(connectorPathPoints(added).length, 8);
    assert.deepEqual(lineEndpoints(added), lineEndpoints(c));
    assert.deepEqual(added.connections, c.connections);
    await vscode.commands.executeCommand("undo");
    await waitFor(async () => isDeepStrictEqual(await shape(), turned), "ネイティブUndoで迂回追加を戻す");
    await vscode.commands.executeCommand("redo");
    await waitFor(async () => isDeepStrictEqual(await shape(), added), "ネイティブRedoで迂回を復元する");
    // 標準調整点のないL字でも、辺の中点を引くだけで迂回を追加できる。
    const elbow = async () => (await read()).slide.elements.find((el) => el.id === "elbow") as ShapeElement;
    const original = await elbow();
    const line = frame.locator('.cx-element[data-element-id="elbow"] path').last();
    const bounds = (await line.boundingBox())!;
    await page.mouse.click(bounds.x + bounds.width / 2, bounds.y);
    const edge = frame.locator('[data-handle="segment:0"][data-element-id="elbow"]');
    const mid = (await edge.boundingBox())!;
    await page.mouse.move(mid.x + mid.width / 2, mid.y + mid.height / 2);
    await page.mouse.down();
    await page.mouse.move(mid.x + mid.width / 2, mid.y + mid.height / 2 - 30, { steps: 5 });
    await page.mouse.up();
    await waitFor(async () => !!(await elbow()).connectorPath, "修飾キーなしでL字に迂回を追加する");
    const detour = await elbow();
    assert.deepEqual(lineEndpoints(detour), lineEndpoints(original));
    await edge.dblclick();
    await waitFor(async () => isDeepStrictEqual(await elbow(), original), "ダブルクリックで元のL字に戻す");
    await vscode.commands.executeCommand("undo");
    await waitFor(async () => isDeepStrictEqual(await elbow(), detour), "初期化をUndoして迂回を戻す");
    await vscode.commands.executeCommand("workbench.action.files.save");
    const disk = async (): Promise<Deck> => {
      const bytes = await vscode.workspace.fs.readFile(uri);
      return archive ? loadDocument(bytes).deck : decodeProject(Buffer.from(bytes).toString());
    };
    await waitFor(async () => isDeepStrictEqual((await disk()).slides[0]!.elements[0], added), "迂回をファイルへ保存する");
    await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
    await open();
    await editorFrame(browser);
    assert.deepEqual(await shape(), added, "再オープンしても経路・接続を保つ");
    console.log(
      `VSCode実機: ${archive ? "cupptx" : "cupptx.json"}でグループ内吸着・Alt解除・向き変更・迂回・ネイティブUndo/Redo・保存再読込が合格`,
    );
    await vscode.commands.executeCommand("workbench.action.closeActiveEditor");
  }
}

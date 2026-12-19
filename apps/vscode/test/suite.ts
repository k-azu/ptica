import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { isChartElement } from "@ptica/extension-chart";
import { getTextBody } from "@ptica/extension-office/app-api";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import {
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  points,
} from "@ptica/extension-office/model";
import { exportPptx } from "@ptica/extension-office/pptx";
import { ToolError } from "@ptica/host-tools";
import { chromium, type Frame } from "playwright";
import * as vscode from "vscode";
import { images as sampleImages } from "../../../packages/ooxml/examples/sample-deck.ts";
import { timeBudget } from "../../../tools/timing-budget.ts";
import { bridgeRequest } from "../src/bridge.ts";
import { checkHistoryDuringAccept } from "./accept-history.ts";
import { checkArchive } from "./archive.ts";
import { checkAutoSave } from "./auto-save.ts";
import { checkConnectors } from "./connectors.ts";
import { checkDense } from "./dense.ts";
import { checkDocuments } from "./documents.ts";
import { checkExtensions } from "./extensions.ts";
import { checkImages } from "./images.ts";
import { checkMoves } from "./moves.ts";
import { checkProposalDuringDialog } from "./proposal-during-dialog.ts";
import { checkReviewFocus } from "./review.ts";
import { checkSavePoint } from "./save-point.ts";
import { parseDeck, ScenarioDocument, testApi } from "./scenario-document.ts";
import { checkTypingUndo } from "./typing-undo.ts";

async function checkInitialClipboard(frame: Frame, doc: ScenarioDocument): Promise<void> {
  const original = doc.getText();
  const deck = parseDeck(original);
  const id = deck.slides[0]!.elements[0]!.id;
  const element = frame.locator(`.pg-canvas [data-element-id="${id}"]`).first();
  await frame.evaluate(() => {
    const controller = new AbortController();
    (window as unknown as { stopClipboardProbe: () => void }).stopClipboardProbe = () => controller.abort();
    (window as unknown as { clipboardRecords: unknown[] }).clipboardRecords = [];
    const node = (target: EventTarget | null) => (target instanceof Element ? `${target.tagName}.${target.className}` : String(target));
    for (const type of ["copy", "paste", "cut"])
      document.addEventListener(
        type,
        (event) => {
          const e = event as ClipboardEvent;
          const selection = document.getSelection();
          const record = {
            type,
            target: node(e.target),
            active: node(document.activeElement),
            ranges: selection?.rangeCount,
            anchor: node(selection?.anchorNode?.parentElement ?? null),
            prevented: false,
          };
          (window as unknown as { clipboardRecords: unknown[] }).clipboardRecords.push(record);
          queueMicrotask(() => {
            record.prevented = e.defaultPrevented;
          });
        },
        { capture: true, signal: controller.signal },
      );
  });
  const probe = async (label: string) => {
    await element.click();
    await vscode.env.clipboard.writeText(`probe-${label}`);
    const source = parseDeck(doc.getText()).slides[0]!.elements.find((e) => e.id === id)!;
    const before = parseDeck(doc.getText()).slides[0]!.elements.length;
    await frame.evaluate(() => {
      (window as unknown as { clipboardRecords: unknown[] }).clipboardRecords = [];
    });
    const previous = await frame.evaluate(() => document.getSelection()?.rangeCount);
    assert.equal(previous, label === "fresh" || label === "range-cleared" ? 0 : 1, `${label}: DOM選択の前提`);
    await vscode.commands.executeCommand("editor.action.clipboardCopyAction");
    await frame.waitForFunction(() =>
      (window as unknown as { clipboardRecords: { type: string }[] }).clipboardRecords.some((e) => e.type === "copy"),
    );
    const text = await vscode.env.clipboard.readText();
    await vscode.commands.executeCommand("editor.action.clipboardPasteAction");
    await frame.waitForFunction(() =>
      (window as unknown as { clipboardRecords: { type: string }[] }).clipboardRecords.some((e) => e.type === "paste"),
    );
    const handled = await frame.evaluate(() =>
      (window as unknown as { clipboardRecords: { type: string; prevented: boolean }[] }).clipboardRecords.some(
        (e) => e.type === "paste" && e.prevented,
      ),
    );
    if (handled)
      for (let i = 0; i < 50 && parseDeck(doc.getText()).slides[0]!.elements.length === before; i++)
        await new Promise((resolve) => setTimeout(resolve, 100));
    const events = await frame.evaluate(
      () => (window as unknown as { clipboardRecords: { type: string; prevented: boolean }[] }).clipboardRecords,
    );
    assert.notEqual(text, `probe-${label}`, `${label}: システムクリップボードへコピーする`);
    assert.equal(parseDeck(doc.getText()).slides[0]!.elements.length, before + 1, `${label}: 1要素だけ貼り付ける`);
    const pasted = parseDeck(doc.getText()).slides[0]!.elements.at(-1)!;
    assert.equal(pasted.type, source.type);
    assert.equal(pasted.frame.cx, source.frame.cx, `${label}: 文字ではなく要素の寸法を保持する`);
    assert.equal(pasted.frame.cy, source.frame.cy);
    assert.ok(
      events.filter((e) => e.type === "copy" || e.type === "paste").every((e) => e.prevented),
      `${label}: UIがイベントを処理する`,
    );
    if (parseDeck(doc.getText()).slides[0]!.elements.length > before) {
      await vscode.commands.executeCommand("undo");
      await frame.waitForFunction((count) => document.querySelectorAll(".pg-canvas .cx-element").length === count, before);
    }
  };
  await element.click();
  await probe("fresh");
  await frame.evaluate(() => {
    const canvas = document.querySelector(".pg-canvas")!;
    const range = document.createRange();
    range.selectNodeContents(canvas);
    range.collapse(true);
    document.getSelection()!.removeAllRanges();
    document.getSelection()!.addRange(range);
  });
  await probe("range-only");
  await element.click();
  await frame.evaluate(() => document.getSelection()!.removeAllRanges());
  await probe("range-cleared");
  await element.dblclick();
  await frame.page().keyboard.insertText("初期化確認");
  await frame.page().keyboard.press("Escape");
  await element.click();
  await probe("after-text-edit");
  await element.dblclick();
  await frame.page().keyboard.press("ControlOrMeta+a");
  await vscode.env.clipboard.writeText("文字コピー前");
  await vscode.commands.executeCommand("editor.action.clipboardCopyAction");
  for (let i = 0; i < 50 && !(await vscode.env.clipboard.readText()).includes("初期化確認"); i++)
    await new Promise((resolve) => setTimeout(resolve, 100));
  await frame.page().keyboard.press("Escape");
  await element.click();
  await probe("after-text-copy");
  await vscode.commands.executeCommand("undo");
  for (let i = 0; i < 50 && doc.getText() !== original; i++) await new Promise((resolve) => setTimeout(resolve, 100));
  assert.equal(doc.getText(), original, "起動直後の検査前へ戻る");
  await frame.evaluate(() => (window as unknown as { stopClipboardProbe: () => void }).stopClipboardProbe());
  console.log("VSCode実機: 起動直後・DOM範囲の作成と消去・文字編集後・文字コピー後の5条件で要素のコピペが合格");
}

async function checkClipboard(frame: Frame, doc: ScenarioDocument): Promise<void> {
  await checkPasteStyle(frame, doc);
  await checkClipboardPath(frame, doc, false);
  await checkClipboardPath(frame, doc, true);
  await checkSlideClipboard(frame, doc, false);
  await checkSlideClipboard(frame, doc, true);
}

async function checkPasteStyle(frame: Frame, doc: ScenarioDocument): Promise<void> {
  const original = doc.getText();
  const deck = parseDeck(original);
  const source = createTextRun("貼り付け見本", { bold: true, caps: "none", color: { kind: "rgb", value: "FF2211" } });
  const destination = createTextRun("貼り付け先", { italic: true, color: { kind: "rgb", value: "2244CC" } });
  deck.slides[0]!.elements = [
    createTextBox("source", createFrame(900000, 900000, 3000000, 800000), createTextBody([createParagraph([source])])),
    createTextBox("destination", createFrame(5100000, 900000, 3000000, 800000), createTextBody([createParagraph([destination])])),
  ];
  doc.replace(deck);
  const fixture = doc.getText();
  const from = frame.locator('.pg-canvas [data-element-id="source"]').first();
  const to = frame.locator('.pg-canvas [data-element-id="destination"]').first();
  const keyboard = frame.page().keyboard;
  await from.dblclick();
  await keyboard.press("ControlOrMeta+a");
  await keyboard.press("ControlOrMeta+c");
  const clipboardText = async () => (await vscode.env.clipboard.readText()).replaceAll("\u200b", "");
  for (let i = 0; i < 50 && (await clipboardText()) !== source.text; i++) await new Promise((resolve) => setTimeout(resolve, 100));
  assert.equal(await clipboardText(), source.text);
  await keyboard.press("Escape");

  for (const mode of ["文字の貼り付け", "貼り付け先の書式", "図形の書式"] as const) {
    await from.click();
    await keyboard.press("ControlOrMeta+Shift+c");
    if (mode === "図形の書式") {
      await to.click();
    } else {
      await to.dblclick();
      await keyboard.press("ControlOrMeta+a");
    }
    await keyboard.press(mode === "文字の貼り付け" ? "ControlOrMeta+v" : "ControlOrMeta+Shift+v");
    if (mode !== "図形の書式") {
      await frame.waitForFunction(
        (text) => document.querySelector('[contenteditable="true"]')?.textContent?.replaceAll("\u200b", "") === text,
        source.text,
      );
      await keyboard.press("Escape");
    }
    for (let i = 0; i < 50 && doc.getText() === fixture; i++) await new Promise((resolve) => setTimeout(resolve, 100));
    const result = parseDeck(doc.getText());
    assert.equal(result.slides[0]!.elements.length, 2, mode);
    const inlines = getTextBody(result, "destination").paragraphs[0]!.inlines;
    const expectedText = mode === "図形の書式" ? destination.text : source.text;
    const expectedStyle = mode === "貼り付け先の書式" ? destination.style : source.style;
    assert.equal(inlines.length, 1, mode);
    assert.ok(inlines[0]?.type === "text" && inlines[0].text === expectedText, mode);
    if (mode === "文字の貼り付け") {
      // HTML経由の通常貼り付けではテーマフォントが実フォント名に解決される。
      assert.deepEqual(inlines[0].style.color, expectedStyle.color, mode);
      assert.equal(inlines[0].style.bold, expectedStyle.bold, mode);
      assert.equal(inlines[0].style.italic, expectedStyle.italic, mode);
    } else assert.deepEqual(inlines[0].style, expectedStyle, mode);
    await vscode.commands.executeCommand("undo");
    assert.equal(doc.getText(), fixture, `${mode}を1回のUndoで戻す`);
  }
  await vscode.commands.executeCommand("undo");
  assert.equal(doc.getText(), original, "書式検証前の文書に戻す");
  await to.waitFor({ state: "detached" });
}

async function checkSlideClipboard(frame: Frame, doc: ScenarioDocument, viaHost: boolean): Promise<void> {
  const toggle = frame.locator(".pg-slide-pin");
  const wasPinned = (await toggle.getAttribute("aria-pressed")) === "true";
  if (!wasPinned) {
    await frame.locator(".pg-slide-marker").first().focus();
    await frame.page().keyboard.press("Enter");
    await toggle.click();
  }
  const original = doc.getText();
  const slides = () => parseDeck(doc.getText()).slides;
  const initialCount = slides().length;
  const thumb = (id: string) => frame.locator(`.pg-thumb[data-slide-id="${id}"]`);
  const waitCount = async (count: number) => {
    for (let i = 0; i < 50 && slides().length !== count; i++) await new Promise((resolve) => setTimeout(resolve, 100));
    assert.equal(slides().length, count, "サムネイルのコピペをホスト文書へ反映する");
  };
  const clipboard = async (key: "c" | "x" | "v") => {
    if (viaHost) await vscode.commands.executeCommand(`editor.action.clipboard${{ c: "Copy", x: "Cut", v: "Paste" }[key]}Action`);
    else await frame.page().keyboard.press(`ControlOrMeta+${key}`);
  };
  await thumb(slides()[0]!.id).click();
  await frame.page().keyboard.press("Enter");
  await waitCount(initialCount + 1);
  const source = slides().slice(0, 2);
  await thumb(source[1]!.id).click();
  await thumb(source[0]!.id).click({ modifiers: ["ControlOrMeta"] });
  await vscode.env.clipboard.writeText("スライドのコピー前");
  await clipboard("c");
  for (let i = 0; i < 50 && (await vscode.env.clipboard.readText()) === "スライドのコピー前"; i++)
    await new Promise((resolve) => setTimeout(resolve, 100));
  assert.notEqual(await vscode.env.clipboard.readText(), "スライドのコピー前");
  assert.ok(!(await vscode.env.clipboard.readText()).includes("ptica-slides:"), "外部アプリには読める文字を渡す");
  await thumb(slides().at(-1)!.id).click();
  await clipboard("v");
  await waitCount(initialCount + 3);
  const pasted = slides().slice(-2);
  assert.deepEqual(
    pasted.map((s) => s.elements.length),
    source.map((s) => s.elements.length),
  );
  assert.deepEqual(
    pasted.map((s) => s.masterLayoutId),
    source.map((s) => s.masterLayoutId),
  );
  assert.equal(await thumb(pasted[0]!.id).evaluate((node) => node === document.activeElement), true);
  await clipboard("x");
  await waitCount(initialCount + 1);
  await clipboard("v");
  await waitCount(initialCount + 3);
  for (const count of [initialCount + 1, initialCount + 3, initialCount + 1, initialCount]) {
    await vscode.commands.executeCommand("undo");
    await waitCount(count);
  }
  assert.equal(doc.getText(), original);
  if (!wasPinned) {
    await toggle.click();
    await frame.locator(".pg-workspace").hover();
    await frame.locator(".pg-slide-panel").waitFor({ state: "hidden" });
  }
  console.log(`VSCode実機: ${viaHost ? "ホストコマンド" : "キー入力"}経由のサムネイルの複数コピー・切り取り・貼り付け・Undoが合格`);
}

async function checkClipboardPath(frame: Frame, doc: ScenarioDocument, viaHost: boolean): Promise<void> {
  const clipboard = async (key: "c" | "x" | "v") => {
    if (viaHost) {
      const command = { c: "Copy", x: "Cut", v: "Paste" }[key];
      await vscode.commands.executeCommand(`editor.action.clipboard${command}Action`);
    } else await frame.page().keyboard.press(`ControlOrMeta+${key}`);
  };
  const original = doc.getText();
  const count = () => parseDeck(doc.getText()).slides[0]!.elements.length;
  const initialCount = count();
  const waitCount = async (expected: number) => {
    for (let i = 0; i < 50 && count() !== expected; i++) await new Promise((resolve) => setTimeout(resolve, 100));
    assert.equal(count(), expected, "クリップボード操作をホスト文書へ反映する");
  };
  await frame.getByRole("button", { name: "テキストを挿入", exact: true }).click();
  await frame.page().keyboard.insertText("コピー対象");
  await frame.page().keyboard.press("Escape");
  await waitCount(initialCount + 1);
  const id = parseDeck(doc.getText()).slides[0]!.elements.at(-1)!.id;
  await frame.locator(`.pg-canvas [data-element-id="${id}"]`).first().click();
  await vscode.env.clipboard.writeText("コピー前");
  await clipboard("c");
  for (let i = 0; i < 50 && (await vscode.env.clipboard.readText()) !== "コピー対象"; i++)
    await new Promise((resolve) => setTimeout(resolve, 100));
  assert.equal(await vscode.env.clipboard.readText(), "コピー対象", "外部アプリには読める文字を渡す");
  await clipboard("v");
  await waitCount(initialCount + 2);
  await vscode.commands.executeCommand("undo");
  await waitCount(initialCount + 1);
  const element = frame.locator(`.pg-canvas [data-element-id="${id}"]`).first();
  await element.click();
  await clipboard("x");
  await waitCount(initialCount);
  await clipboard("v");
  await waitCount(initialCount + 1);
  await vscode.commands.executeCommand("undo");
  await waitCount(initialCount);
  await vscode.commands.executeCommand("undo");
  await waitCount(initialCount + 1);
  await element.click({ button: "right" });
  await frame.getByRole("menuitem", { name: "要素をコピー", exact: true }).click();
  await clipboard("v");
  await waitCount(initialCount + 2);
  await vscode.commands.executeCommand("undo");
  await waitCount(initialCount + 1);
  await element.click({ button: "right" });
  await frame.getByRole("menuitem", { name: "要素を貼り付け", exact: true }).click();
  await waitCount(initialCount + 2);
  await vscode.commands.executeCommand("undo");
  await waitCount(initialCount + 1);
  await element.dblclick();
  await frame.page().keyboard.press("ControlOrMeta+a");
  await vscode.env.clipboard.writeText("文字のコピー前");
  await clipboard("c");
  for (let i = 0; i < 50 && !(await vscode.env.clipboard.readText()).startsWith("コピー対象"); i++)
    await new Promise((resolve) => setTimeout(resolve, 100));
  assert.equal((await vscode.env.clipboard.readText()).replaceAll("\u200b", ""), "コピー対象", "文字編集中は文字だけをコピーする");
  await vscode.env.clipboard.writeText("貼り付け文字");
  await clipboard("v");
  await frame.waitForFunction(
    () => document.querySelector('[contenteditable="true"]')?.textContent?.replaceAll("\u200b", "") === "貼り付け文字",
  );
  assert.equal(count(), initialCount + 1, "文字の貼り付けでは要素を増やさない");
  for (let i = 0; i < 50 && !doc.getText().includes("貼り付け文字"); i++) await new Promise((resolve) => setTimeout(resolve, 100));
  assert.ok(doc.getText().includes("貼り付け文字"), "貼り付け文字のホスト同期を待ってからUndoする");
  await frame.page().keyboard.press("ControlOrMeta+a");
  await clipboard("x");
  for (let i = 0; i < 50 && doc.getText().includes("貼り付け文字"); i++) await new Promise((resolve) => setTimeout(resolve, 100));
  assert.ok(!doc.getText().includes("貼り付け文字"), "文字の切り取りをホスト文書へ反映する");
  assert.equal((await vscode.env.clipboard.readText()).replaceAll("\u200b", ""), "貼り付け文字");
  await vscode.commands.executeCommand("undo");
  for (let i = 0; i < 50 && !doc.getText().includes("貼り付け文字"); i++) await new Promise((resolve) => setTimeout(resolve, 100));
  assert.ok(doc.getText().includes("貼り付け文字"), "文字の切り取りを1回のUndoで戻せる");
  await frame.page().keyboard.press("Escape");
  for (let i = 0; i < 3 && doc.getText() !== original; i++) await vscode.commands.executeCommand("undo");
  assert.equal(doc.getText(), original, "コピー・貼り付けの検査前へ戻る");
  console.log(`VSCode実機: ${viaHost ? "ホストコマンド" : "キー入力"}経由の要素・文字のコピー・切り取り・貼り付けとUndoが合格`);
}

async function checkRename(root: vscode.Uri, browser: import("playwright").Browser): Promise<void> {
  const find = async (title: string): Promise<Frame> => {
    for (let i = 0; i < 100; i++) {
      for (const context of browser.contexts())
        for (const page of context.pages())
          for (const frame of page.frames())
            if (
              await frame
                .locator(".pg-document-title > button")
                .evaluateAll((nodes, name) => nodes.some((node) => node.textContent === name), title)
                .catch(() => false)
            ) {
              try {
                await frame.waitForFunction(() => {
                  const app = document.getElementById("app");
                  return app && !app.inert && app.style.visibility !== "hidden";
                });
                return frame;
              } catch (error) {
                if (!frame.isDetached()) throw error;
              }
            }
      await new Promise((resolve) => setTimeout(resolve, 100));
    }
    throw new Error(`文書名が見つかりません: ${title}`);
  };
  const oldName = "改名前";
  const newName = `${oldName}-改名後`;
  const source = vscode.Uri.joinPath(root, "slides", `${oldName}.ptica`);
  const target = vscode.Uri.joinPath(root, "slides", `${newName}.ptica`);
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("rename-first"),
    createSlide("rename-second", [createShape("rename-shape", "rect", createFrame(100000, 100000, 1000000, 800000))]),
  );
  await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(root, "slides"));
  await vscode.workspace.fs.writeFile(source, saveDocument(deck, {}));
  await vscode.commands.executeCommand("vscode.openWith", source, "ptica.archive");
  let frame = await find(oldName);
  const activeTab = () => vscode.window.tabGroups.activeTabGroup.activeTab;
  const waitForTab = async (dirty: boolean) => {
    for (let i = 0; i < 100 && Boolean(activeTab()?.isDirty) !== dirty; i++) await new Promise((resolve) => setTimeout(resolve, 50));
    return Boolean(activeTab()?.isDirty);
  };
  const showNotes = async () => {
    if (!(await frame.getByRole("tab", { name: "ノート", exact: true }).isVisible()))
      await frame.getByRole("button", { name: "プロパティの表示切替" }).click();
    await frame.getByRole("tab", { name: "ノート", exact: true }).click();
  };
  const renameTo = async (name: string) => {
    await frame.getByRole("button", { name: "文書名を変更" }).click();
    await frame.getByRole("textbox", { name: "文書名（拡張子を除く）" }).fill(name);
    await frame.getByRole("textbox", { name: "文書名（拡張子を除く）" }).press("Enter");
  };
  const savedNotes = async (uri: vscode.Uri) =>
    loadDocument(await vscode.workspace.fs.readFile(uri)).deck.slides.map((slide) => slide.notes);
  assert.equal(await frame.locator(".pg-slide-pin").getAttribute("aria-pressed"), "true", "A wide editor opens the slide list pinned.");
  await frame.locator(".pg-thumb").nth(1).click();
  // Leave the list unpinned, unlike a newly opened document.
  await frame.locator(".pg-slide-pin").click();
  await frame.page().keyboard.press("Escape");
  await frame.locator(".pg-slide-panel").waitFor({ state: "hidden" });
  await frame.getByLabel("表示倍率", { exact: true }).selectOption("1.5");
  await frame.locator('.pg-canvas [data-element-id="rename-shape"]').first().click();
  await showNotes();
  await frame.getByLabel("発表者ノート本文").fill("名前変更前の未保存の編集");
  await frame.locator(".pg-save-state").filter({ hasText: "未保存" }).waitFor();
  assert.ok(await waitForTab(true), "改名前のVSCodeも未保存");
  await frame.getByRole("button", { name: "文書名を変更" }).click();
  await frame.getByRole("textbox", { name: "文書名（拡張子を除く）" }).fill(newName);
  // フォーカス離脱で確定しても、VSCodeの改名後は通常の初期表示から開く。
  await frame.getByLabel("発表者ノート本文").click();
  frame = await find(newName);
  assert.equal(await frame.getByLabel("表示倍率", { exact: true }).inputValue(), "fit", "改名後は初期倍率に戻る");
  assert.equal(
    await frame.locator('.pg-thumb[aria-pressed="true"]').getAttribute("data-slide-id"),
    "rename-first",
    "改名後は先頭スライドから開く",
  );
  assert.equal(await frame.locator(".pg-selection").count(), 0, "図形の選択を復元しない");
  assert.equal(
    await frame.locator("#app").getAttribute("data-slides-collapsed"),
    "false",
    "Renaming opens the list pinned, as a new document does, instead of restoring it.",
  );
  await frame.locator(".pg-slide-marker").first().focus();
  await frame.page().keyboard.press("Enter");
  await frame.locator('.pg-thumb[data-slide-id="rename-second"]').click();
  for (let i = 0; i < 100; i++) {
    const tab = activeTab();
    if (tab?.input instanceof vscode.TabInputCustom && tab.input.uri.toString() === target.toString()) break;
    await new Promise((resolve) => setTimeout(resolve, 100));
  }
  const tab = activeTab()!;
  assert.ok(tab.input instanceof vscode.TabInputCustom);
  assert.equal(tab.input.uri.toString(), target.toString());
  // VS Code opens the renamed document again from its file, so the rename saves the unsaved edits first.
  assert.deepEqual(await savedNotes(target), ["", "名前変更前の未保存の編集"], "改名の前に未保存の編集を保存する");
  await new Promise((resolve) => setTimeout(resolve, 700));
  assert.equal(await waitForTab(false), false, "改名後は保存済み");
  await showNotes();
  assert.equal(await frame.getByLabel("発表者ノート本文").inputValue(), "名前変更前の未保存の編集");
  await frame.locator(".pg-save-state").filter({ hasText: "保存済み" }).waitFor({ state: "attached" });
  const bytes = await vscode.workspace.fs.readFile(target);
  const collision = vscode.Uri.joinPath(root, "slides", "既存.ptica");
  await vscode.workspace.fs.writeFile(collision, bytes);
  await renameTo("既存");
  await frame.locator(".pg-title-error").waitFor();
  const failedInput = frame.getByRole("textbox", { name: "文書名（拡張子を除く）" });
  assert.equal(await failedInput.inputValue(), "既存", "失敗した入力を保持する");
  await failedInput.press("Escape");
  assert.equal(await frame.getByRole("button", { name: "文書名を変更" }).textContent(), newName);
  assert.deepEqual(await vscode.workspace.fs.readFile(collision), bytes);

  await showNotes();
  await frame.getByLabel("発表者ノート本文").fill("保存後の追加編集");
  await frame.locator(".pg-save-state").filter({ hasText: "未保存" }).waitFor();
  const nextName = `${newName}-再改名`;
  await renameTo(nextName);
  frame = await find(nextName);
  const nextPath = vscode.Uri.joinPath(root, "slides", `${nextName}.ptica`);
  assert.deepEqual(await savedNotes(nextPath), ["", "保存後の追加編集"], "改名のたびに未保存の編集を保存する");
  await new Promise((resolve) => setTimeout(resolve, 700));
  assert.equal(await waitForTab(false), false);
  // Undo back to the saved version shows the document as saved in VS Code too.
  await showNotes();
  await frame.getByLabel("発表者ノート本文").fill("改名後の編集");
  await frame.locator(".pg-save-state").filter({ hasText: "未保存" }).waitFor();
  assert.ok(await waitForTab(true));
  await frame.locator(".pg-canvas").focus();
  await vscode.commands.executeCommand("undo");
  await frame.locator(".pg-save-state").filter({ hasText: "保存済み" }).waitFor();
  assert.equal(await waitForTab(false), false, "保存位置までUndoするとVSCodeも保存済みになる");
  await vscode.commands.executeCommand("redo");
  await frame.locator(".pg-save-state").filter({ hasText: "未保存" }).waitFor();
  // The save button saves its own document, also when another editor is active by the time the request arrives. A
  // click event that does not move the focus keeps the text editor active.
  const otherFile = vscode.Uri.joinPath(root, "other.txt");
  await vscode.workspace.fs.writeFile(otherFile, new TextEncoder().encode("other"));
  const otherEditor = await vscode.window.showTextDocument(otherFile, { viewColumn: vscode.ViewColumn.Beside });
  await otherEditor.edit((edit) => edit.insert(new vscode.Position(0, 0), "unsaved "));
  assert.equal(vscode.window.activeTextEditor?.document.uri.toString(), otherFile.toString());
  await frame.getByRole("button", { name: "文書を保存", exact: true }).dispatchEvent("click");
  // A narrow view hides the save state.
  await frame.locator(".pg-save-state").filter({ hasText: "保存済み" }).waitFor({ state: "attached" });
  assert.ok(otherEditor.document.isDirty, "The save button does not save the active text editor");
  assert.equal(new TextDecoder().decode(await vscode.workspace.fs.readFile(otherFile)), "other");
  await vscode.window.showTextDocument(otherEditor.document);
  await vscode.commands.executeCommand("workbench.action.revertAndCloseActiveEditor");
  // A text diff of the archive, which Source Control opens with a git: URI, has no text copy that VS Code would save,
  // so the slides save.
  const api = await testApi();
  const edited = parseDeck(api.document(nextPath)!.text);
  edited.slides[0]!.notes = "Edited while a diff is open";
  api.replaceDocument(nextPath, edited);
  const original = nextPath.with({ scheme: "git", query: JSON.stringify({ path: nextPath.fsPath, ref: "HEAD" }) });
  await vscode.commands.executeCommand("vscode.diff", original, nextPath, "original ↔ edited", {
    viewColumn: vscode.ViewColumn.Beside,
    preview: false,
  });
  assert.ok(vscode.window.tabGroups.all.some((group) => group.tabs.some(({ input }) => input instanceof vscode.TabInputTextDiff)));
  await frame.getByRole("button", { name: "文書を保存", exact: true }).dispatchEvent("click");
  for (let i = 0; i < 100 && api.document(nextPath)?.dirty; i++) await new Promise((resolve) => setTimeout(resolve, 50));
  assert.equal(api.document(nextPath)?.dirty, false, "The slides save while a diff of the archive is open");
  // The diff saves nothing, which VS Code reports as a failure of the save, but the slides are saved.
  edited.slides[0]!.notes = "Saved again while a diff is open";
  api.replaceDocument(nextPath, edited);
  assert.equal(await api.viewRequest(nextPath, "save"), true, "The save reports success while a diff of the archive is open");
  assert.equal(api.document(nextPath)?.dirty, false);
  const diffTab = vscode.window.tabGroups.all.flatMap((group) => group.tabs).find(({ input }) => input instanceof vscode.TabInputTextDiff);
  assert.ok(diffTab && (await vscode.window.tabGroups.close(diffTab)));
  await vscode.commands.executeCommand("workbench.action.editorLayoutSingle");
  await vscode.commands.executeCommand("vscode.openWith", nextPath, "ptica.archive");
  await frame.getByRole("button", { name: "文書を保存", exact: true }).click();
  await frame.locator(".pg-save-state").filter({ hasText: "保存済み" }).waitFor({ state: "attached" });
  const cleanName = `${nextName}-保存済み`;
  await renameTo(cleanName);
  frame = await find(cleanName);
  assert.equal(await waitForTab(false), false, "保存済みの文書を改名しても未保存にしない");
  // Undo right after a rename reverses the rename, as for other files, and the document opens again at its old path.
  await frame.locator(".pg-canvas").focus();
  await vscode.commands.executeCommand("undo");
  const afterUndo = activeTab()?.input;
  assert.ok(
    afterUndo instanceof vscode.TabInputCustom && afterUndo.uri.toString() === nextPath.toString(),
    "改名直後のUndoはファイル名を戻す",
  );
  frame = await find(nextName);
  assert.equal((await savedNotes(nextPath))[0], "Saved again while a diff is open");
  // Save As writes the unsaved edits to another file, which takes the place of the document in its tab. The file of the
  // document stays as it was. A save that reports a change on disk names Save As as the way to keep the edits.
  await vscode.workspace.getConfiguration("files").update("simpleDialog.enable", true, vscode.ConfigurationTarget.Workspace);
  await showNotes();
  await frame.getByLabel("発表者ノート本文").fill("別名で保存する編集");
  await frame.locator(".pg-save-state").filter({ hasText: "未保存" }).waitFor();
  assert.ok(await waitForTab(true));
  const beforeSaveAs = new Uint8Array(await vscode.workspace.fs.readFile(nextPath));
  const copy = vscode.Uri.joinPath(root, "slides", "別名.ptica");
  await frame.locator(".pg-canvas").focus();
  const savingAs = vscode.commands.executeCommand("workbench.action.files.saveAs");
  const pathInput = frame.page().locator(".quick-input-widget input").first();
  await pathInput.waitFor();
  await pathInput.fill(copy.fsPath);
  await pathInput.press("Enter");
  await savingAs;
  frame = await find("別名");
  assert.equal((await savedNotes(copy))[0], "別名で保存する編集", "別名で保存は未保存の編集を新しいファイルへ書く");
  assert.deepEqual(new Uint8Array(await vscode.workspace.fs.readFile(nextPath)), beforeSaveAs, "元のファイルは変えない");
  await new Promise((resolve) => setTimeout(resolve, 700));
  assert.equal(await waitForTab(false), false, "別名で保存した文書は保存済み");
  assert.equal(api.document(nextPath), undefined, "元の文書は閉じる");
  assert.equal(api.document(copy)?.dirty, false);
  console.log("VSCode実機: 改名・未保存内容の保存・Undo/Redo・保存・名前の衝突が合格");
}

export async function run(): Promise<void> {
  const root = vscode.workspace.workspaceFolders![0]!.uri;
  const api = await testApi();
  await vscode.commands.executeCommand("ptica.createProject");
  const uri = vscode.Uri.joinPath(root, "slides/presentation.ptica");
  const doc = new ScenarioDocument(api, uri);
  const tool = async (name: string, args: Record<string, unknown> = {}) =>
    (await bridgeRequest(root.fsPath, "/call", { name, arguments: { document: uri.toString(), ...args } })) as {
      version: number;
      proposalId?: string;
      followedFrom?: string;
    };
  let initial: { version: number; proposalId?: string } | undefined;
  for (let i = 0; i < 40; i++) {
    try {
      initial = await tool("read_deck");
      break;
    } catch {
      await new Promise((resolve) => setTimeout(resolve, 250));
    }
  }
  assert.ok(initial, "Webviewと文書セッションが起動する");
  const browser = await chromium.connectOverCDP(`http://127.0.0.1:${process.env.PTICA_DEBUG_PORT}`);
  try {
    for (const context of browser.contexts()) for (const page of context.pages()) await page.setViewportSize({ width: 1600, height: 1000 });
    if (process.env.PTICA_TEST_ONLY === "rename") {
      await checkRename(root, browser);
      await checkMoves(root);
      await checkSavePoint(root);
      return;
    }
    if (process.env.PTICA_TEST_ONLY === "archive") {
      await checkArchive(root, browser);
      return;
    }
    if (process.env.PTICA_TEST_ONLY === "auto-save") {
      await checkAutoSave(root, browser);
      return;
    }
    if (process.env.PTICA_TEST_ONLY === "dense") {
      await checkDense(root, browser);
      return;
    }
    if (process.env.PTICA_TEST_ONLY === "connectors") {
      await checkConnectors(root, browser);
      return;
    }
    if (process.env.PTICA_TEST_ONLY === "documents") {
      await checkDocuments(root);
      return;
    }
    if (process.env.PTICA_TEST_ONLY === "images") {
      await checkImages(root, browser);
      return;
    }
    if (process.env.PTICA_TEST_ONLY === "extensions") {
      await checkExtensions(root, browser);
      return;
    }
    if (process.env.PTICA_TEST_ONLY === "typing-undo") {
      await checkTypingUndo(root, browser);
      return;
    }
    let frame: Frame | undefined;
    for (let i = 0; i < 40 && !frame; i++) {
      for (const context of browser.contexts())
        for (const page of context.pages())
          for (const candidate of page.frames()) {
            if (
              await candidate
                .locator("#app.ptica-editor")
                .count()
                .catch(() => 0)
            ) {
              frame = candidate;
              break;
            }
          }
      if (!frame) await new Promise((resolve) => setTimeout(resolve, 100));
    }
    assert.ok(frame, "実際のWebviewを操作する");
    if (process.env.PTICA_TEST_ONLY === "accept-history") {
      await checkHistoryDuringAccept(frame, doc, api, tool);
      return;
    }
    if (process.env.PTICA_TEST_ONLY === "dialog-proposal") {
      await checkProposalDuringDialog(frame, doc, tool);
      return;
    }
    await checkInitialClipboard(frame, doc);
    if (process.env.PTICA_TEST_ONLY === "clipboard-initial") return;
    if (process.env.PTICA_TEST_ONLY === "clipboard") {
      await checkClipboard(frame, doc);
      return;
    }
    // A change of the document outside the view reaches the view, and later edits and saves keep the line-break setting.
    const beforeSync = doc.getText();
    for (const strict of [false, true, undefined]) {
      const external = parseDeck(doc.getText());
      if (strict === undefined) delete external.strictFirstAndLastChars;
      else external.strictFirstAndLastChars = strict;
      doc.replace(external);
      await frame.waitForFunction(
        (expected) => {
          const paragraph = document.querySelector(".pg-canvas .cx-p");
          return paragraph && getComputedStyle(paragraph).lineBreak === expected;
        },
        strict === false ? "loose" : "strict",
      );
      if (!(await frame.getByRole("tab", { name: "ノート", exact: true }).isVisible()))
        await frame.getByRole("button", { name: "プロパティの表示切替" }).click();
      await frame.getByRole("tab", { name: "ノート", exact: true }).click();
      await frame.getByLabel("発表者ノート本文").fill(`禁則設定: ${String(strict)}`);
      for (let i = 0; i < 100 && parseDeck(doc.getText()).slides[0]!.notes !== `禁則設定: ${String(strict)}`; i++)
        await new Promise((resolve) => setTimeout(resolve, 50));
      assert.equal(parseDeck(doc.getText()).slides[0]!.notes, `禁則設定: ${String(strict)}`);
      assert.ok(await doc.save());
      const saved = loadDocument(await vscode.workspace.fs.readFile(uri)).deck;
      assert.equal(saved.strictFirstAndLastChars, strict);
    }
    doc.replace(parseDeck(beforeSync));
    await doc.save();
    await frame.getByRole("tab", { name: "デザイン", exact: true }).click();
    console.log("VSCode実機: 禁則設定の外部変更・画面への反映・編集後の保存が合格");
    if (process.env.PTICA_TEST_ONLY === "sync") return;
    const created = parseDeck(doc.getText());
    assert.equal(created.masters?.length, 1, "新規作成時から標準マスターがある");
    assert.equal(created.masterLayouts?.length, 6);
    assert.equal(created.slides[0]!.masterLayoutId, created.defaultMasterLayoutId);
    const initialSlidesToggle = frame.locator(".pg-slide-pin");
    if ((await initialSlidesToggle.getAttribute("aria-pressed")) === "false") {
      await frame.locator(".pg-slide-marker").first().focus();
      await frame.page().keyboard.press("Enter");
      await initialSlidesToggle.click();
    }
    const beforeEnter = doc.getText();
    await frame.locator(".pg-thumb").first().click();
    await frame.page().keyboard.press("Enter");
    for (let i = 0; i < 50 && parseDeck(doc.getText()).slides.length !== 2; i++) await new Promise((resolve) => setTimeout(resolve, 100));
    const enterSlides = parseDeck(doc.getText()).slides;
    assert.equal(enterSlides.length, 2, "サムネイルのEnterで追加した1枚をホストへ同期する");
    assert.equal(enterSlides[1]!.masterLayoutId, enterSlides[0]!.masterLayoutId);
    await frame.waitForFunction((id) => (document.activeElement as HTMLElement | null)?.dataset.slideId === id, enterSlides[1]!.id);
    await vscode.commands.executeCommand("undo");
    await frame.waitForFunction(() => document.querySelectorAll(".pg-thumb").length === 1);
    assert.equal(doc.getText(), beforeEnter, "Enterの追加を1回のUndoで戻せる");
    await frame.getByRole("button", { name: "レイアウトから追加", exact: true }).click();
    let layouts = frame.getByRole("dialog", { name: "レイアウトから追加", exact: true });
    assert.equal(await layouts.locator(".pg-template-gallery > button").count(), 6);
    await layouts.getByRole("button", { name: "追加: 標準マスター / 白紙", exact: true }).click();
    await tool("read_deck");
    assert.equal(parseDeck(doc.getText()).slides.length, 2);
    await frame.locator('.pg-thumb[aria-pressed="true"]').click({ button: "right" });
    await frame.getByRole("menuitem", { name: "レイアウトを変更", exact: true }).click();
    layouts = frame.getByRole("dialog", { name: "レイアウトを変更", exact: true });
    await layouts.getByRole("button", { name: "適用: 標準マスター / 左右比較", exact: true }).click();
    await tool("read_deck");
    assert.equal(parseDeck(doc.getText()).slides[1]!.elements.length, 3);
    await vscode.commands.executeCommand("undo");
    assert.equal(parseDeck(doc.getText()).slides[1]!.elements.length, 0);
    console.log("VSCode実機: 新規文書の標準マスター・追加一覧・右クリック適用とUndoが合格");
    const importBefore = doc.getText();
    const source = structuredClone(created);
    source.slides = [];
    source.masters![0]!.name = "別ファイルの原本";
    source.assets = [{ id: "logo", kind: "image", uri: "asset:logo", mimeType: "image/png", pixelWidth: 64, pixelHeight: 64 }];
    source.masters![0]!.elements.push(createImage("logo-shape", "logo", createFrame(0, 0, 1000000, 1000000)));
    const sourceUri = vscode.Uri.joinPath(root, "source/design.ptica");
    const sourceBytes = saveDocument(source, { logo: sampleImages.gradient! });
    await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(sourceUri, ".."));
    await vscode.workspace.fs.writeFile(sourceUri, sourceBytes);
    await vscode.workspace.getConfiguration("files").update("simpleDialog.enable", true, vscode.ConfigurationTarget.Workspace);
    await frame.locator('summary[aria-label="メインメニュー"]').click();
    await frame.getByRole("button", { name: "マスター編集", exact: true }).click();
    await frame.locator(".pg-master-manage > summary").click();
    await frame.getByRole("button", { name: "別のファイルから取り込む", exact: true }).click();
    await frame.getByRole("button", { name: "Pticaファイルを選ぶ", exact: true }).click();
    const filePathInput = frame.page().locator(".quick-input-widget input").first();
    await filePathInput.fill(sourceUri.fsPath);
    await filePathInput.press("Enter");
    await frame.getByRole("checkbox", { name: "取り込む: 別ファイルの原本", exact: true }).check();
    await frame.getByRole("button", { name: "選択したマスターを取り込む", exact: true }).click();
    await frame.locator(".pg-master-import").waitFor({ state: "detached" });
    await frame.locator(".pg-master-editor .pg-canvas img").waitFor();
    assert.equal(doc.getText(), importBefore, "保存するまで元文書は変わらない");
    await frame.getByRole("button", { name: "変更を保存して終了", exact: true }).click();
    await tool("read_deck");
    const importAfter = doc.getText(),
      importedDeck = parseDeck(importAfter);
    assert.equal(importedDeck.masters!.length, 2);
    assert.equal(importedDeck.masterLayouts!.length, 12);
    assert.deepEqual(importedDeck.slides, parseDeck(importBefore).slides);
    assert.equal(importedDeck.defaultMasterLayoutId, created.defaultMasterLayoutId);
    const importedAsset = importedDeck.assets[0]!;
    assert.ok(await doc.save());
    assert.deepEqual(
      new Uint8Array(loadDocument(await vscode.workspace.fs.readFile(uri)).images[importedAsset.id]!),
      sampleImages.gradient,
    );
    assert.deepEqual(new Uint8Array(await vscode.workspace.fs.readFile(sourceUri)), sourceBytes);
    await vscode.commands.executeCommand("undo");
    assert.equal(doc.getText(), importBefore);
    await vscode.commands.executeCommand("redo");
    assert.equal(doc.getText(), importAfter);
    await vscode.commands.executeCommand("undo");
    await tool("read_deck");
    console.log("VSCode実機: 別文書の画像付きマスター取り込み・画像複製・保存・Undo/Redoが合格");
    const sectionsBefore = doc.getText();
    await frame.getByRole("button", { name: "スライド 2", exact: true }).click({ button: "right" });
    await frame.getByRole("menuitem", { name: "このスライドからセクションを追加", exact: true }).click();
    const sectionName = frame.getByRole("dialog", { name: "セクションを追加", exact: true });
    await sectionName.getByLabel("セクション名", { exact: true }).fill("後半");
    await sectionName.getByRole("button", { name: "確定", exact: true }).click();
    await tool("read_deck");
    const sectionsAdded = doc.getText();
    assert.deepEqual(
      parseDeck(sectionsAdded).sections!.map((s) => s.slideIds.length),
      [1, 1],
    );
    await frame.getByRole("button", { name: "折りたたむ: 後半", exact: true }).click();
    await frame
      .getByRole("button", { name: "セクション: 後半", exact: true })
      .dragTo(frame.locator(".pg-section-header").first(), { targetPosition: { x: 10, y: 1 } });
    await tool("read_deck");
    const sectionsMoved = doc.getText();
    assert.equal(parseDeck(sectionsMoved).sections![0]!.name, "後半");
    assert.deepEqual(
      parseDeck(sectionsMoved).slides.map((s) => s.id),
      parseDeck(sectionsBefore)
        .slides.map((s) => s.id)
        .toReversed(),
    );
    await frame.getByRole("button", { name: "セクション: 後半", exact: true }).click({ button: "right" });
    await frame.getByRole("menuitem", { name: "セクションとスライドを削除", exact: true }).click();
    await tool("read_deck");
    assert.equal(parseDeck(doc.getText()).slides.length, 1);
    await vscode.commands.executeCommand("undo");
    assert.equal(doc.getText(), sectionsMoved);
    await vscode.commands.executeCommand("undo");
    assert.equal(doc.getText(), sectionsAdded);
    await tool("read_deck");
    await frame.getByRole("button", { name: "セクション: 後半", exact: true }).click({ button: "right" });
    await frame.getByRole("menuitem", { name: "セクションを解除（スライドは残す）", exact: true }).click();
    await tool("read_deck");
    assert.equal(parseDeck(doc.getText()).slides.length, 2);
    await vscode.commands.executeCommand("undo");
    assert.equal(doc.getText(), sectionsAdded);
    await vscode.commands.executeCommand("undo");
    assert.equal(doc.getText(), sectionsBefore);
    await tool("read_deck");
    console.log("VSCode実機: セクションの右クリック追加・ドラッグ・削除/解除・ネイティブUndoが合格");
    // 以降の要素・同期検査は原本を持たない取り込み文書を対象にする。
    const raw = createEmptyDeck();
    raw.slides.push(createSlide("slide-1"));
    doc.replace(raw);
    await tool("read_deck");
    await frame.waitForFunction(() => document.querySelectorAll(".pg-thumb").length === 1);

    const fontList = (await tool("list_fonts", { families: ["ptica-missing-font-12345"] })) as unknown as {
      fonts: { family: string; status: string; supported: boolean }[];
    };
    assert.equal(fontList.fonts.find((font) => font.family === "ptica-missing-font-12345")!.supported, false);
    assert.ok(fontList.fonts.some((font) => font.family === "Noto Sans JP"));
    assert.equal(fontList.fonts.find((font) => font.family === "ptica-missing-font-12345")!.status, "unavailable");
    assert.ok(
      fontList.fonts.some((font) => font.status === "available"),
      "WebviewのCSP内でもローカルフォントを確認できる",
    );
    console.log(
      `VSCode実機: フォント候補${fontList.fonts.length}種類のうち${fontList.fonts.filter((font) => font.status === "available").length}種類が利用可能`,
    );
    const other = await vscode.workspace.openTextDocument({ content: "別タブからAIを操作" });
    await vscode.window.showTextDocument(other, { preview: false });
    const hiddenStart = performance.now();
    await tool("render_slide", { slideId: "slide-1", width: 640 });
    console.log(`VSCode実機: 非表示タブのPNG取得 ${Math.round(performance.now() - hiddenStart)} ms`);
    await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");
    await vscode.commands.executeCommand("workbench.action.closeSidebar");
    await vscode.commands.executeCommand("workbench.action.closeAuxiliaryBar");
    await vscode.commands.executeCommand("workbench.action.focusFirstEditorGroup");
    await new Promise((resolve) => setTimeout(resolve, 500));
    assert.equal(
      await frame.locator(".pg-slide-pin").getAttribute("aria-pressed"),
      "true",
      "Returning to the tab keeps the slide list pinned.",
    );
    assert.equal(await frame.getByRole("button", { name: "文書名を変更", exact: true }).textContent(), "presentation");
    assert.equal(await frame.getByLabel("表示倍率", { exact: true }).inputValue(), "fit");
    const uiBefore = doc.getText();
    await frame.locator('summary[aria-label="メインメニュー"]').click();
    await frame.getByRole("button", { name: "別の資料からスライドを追加", exact: true }).click();
    const slideImport = frame.getByRole("dialog", { name: "別の資料からスライドを追加", exact: true });
    await slideImport.locator('input[type="file"]').setInputFiles({
      name: "source.ptica",
      mimeType: "application/zip",
      buffer: Buffer.from(saveDocument(parseDeck(uiBefore), {})),
    });
    await slideImport.getByLabel("1枚目を選択", { exact: true }).check();
    assert.equal(doc.getText(), uiBefore, "追加元の読み込み・選択は文書を書き換えない");
    await slideImport.getByRole("button", { name: "選択した1枚を追加", exact: true }).click();
    for (let i = 0; i < 50 && parseDeck(doc.getText()).slides.length !== 2; i++) await new Promise((resolve) => setTimeout(resolve, 100));
    assert.equal(parseDeck(doc.getText()).slides.length, 2, "別の資料から追加したスライドをホストへ同期する");
    const withLayout = doc.getText();
    await vscode.commands.executeCommand("undo");
    await frame.waitForFunction(() => document.querySelectorAll(".pg-thumb").length === 1);
    assert.equal(doc.getText(), uiBefore);
    await vscode.commands.executeCommand("redo");
    await frame.waitForFunction(() => document.querySelectorAll(".pg-thumb").length === 2);
    assert.equal(doc.getText(), withLayout);
    await vscode.commands.executeCommand("undo");
    await frame.waitForFunction(() => document.querySelectorAll(".pg-thumb").length === 1);
    assert.equal(doc.getText(), uiBefore);
    console.log("VSCode実機: 別資料の読み込み・スライド挿入・ネイティブUndo/Redoが合格");
    const inspectorToggle = frame.getByRole("button", { name: "プロパティの表示切替", exact: true });
    if ((await inspectorToggle.getAttribute("aria-expanded")) === "false") await inspectorToggle.click();
    await frame.getByRole("tab", { name: "AI", exact: true }).click();
    assert.ok(await frame.getByText("アイデアを、スライドに。", { exact: true }).isVisible());
    await frame.getByRole("tab", { name: "デザイン", exact: true }).click();
    await frame.locator('summary[aria-label="メインメニュー"]').click();
    await frame.getByRole("button", { name: "マスター編集", exact: true }).click();
    await frame.locator(".pg-master-manage > summary").click();
    await frame.getByRole("button", { name: "マスターを追加", exact: true }).click();
    await frame.getByRole("button", { name: "配色・フォント", exact: true }).click();
    // 端末のフォントの取得は本体の画面に置かず、選択欄は対応フォントの一覧から選ぶ。
    await frame.locator('[aria-label="本文 日本語フォント"][aria-busy="false"]').waitFor();
    assert.equal(await frame.getByRole("button", { name: "端末のフォント一覧を取得", exact: true }).count(), 0);
    await frame.locator('.pg-master-item[aria-pressed="true"]').click({ button: "right" });
    await frame.getByRole("menuitem", { name: "レイアウトを追加", exact: true }).click();
    await frame.locator('.pg-master-item[aria-pressed="true"]').click({ button: "right" });
    await frame.getByRole("menuitem", { name: "追加時の既定に設定", exact: true }).click();
    await frame.getByRole("button", { name: "変更を保存して終了", exact: true }).click();
    for (let i = 0; i < 50 && !parseDeck(doc.getText()).masters?.length; i++) await new Promise((resolve) => setTimeout(resolve, 100));
    assert.equal(parseDeck(doc.getText()).masterLayouts?.length, 1);
    const withMaster = doc.getText();
    assert.equal(parseDeck(withMaster).defaultMasterLayoutId, parseDeck(withMaster).masterLayouts![0]!.id);
    await vscode.commands.executeCommand("undo");
    assert.equal(doc.getText(), uiBefore);
    await vscode.commands.executeCommand("redo");
    assert.equal(doc.getText(), withMaster);
    const masterSlidesToggle = frame.locator(".pg-slide-pin");
    if ((await masterSlidesToggle.getAttribute("aria-pressed")) === "false") {
      await frame.locator(".pg-slide-marker").first().focus();
      await frame.page().keyboard.press("Enter");
      await masterSlidesToggle.click();
    }
    await frame.getByRole("button", { name: "スライドを追加", exact: true }).click();
    await tool("read_deck");
    assert.equal(parseDeck(doc.getText()).slides.length, parseDeck(withMaster).slides.length + 1);
    assert.equal(parseDeck(doc.getText()).slides.filter((s) => s.masterLayoutId === parseDeck(withMaster).defaultMasterLayoutId).length, 1);
    await vscode.commands.executeCommand("undo");
    assert.equal(doc.getText(), withMaster);
    await vscode.commands.executeCommand("undo");
    assert.equal(doc.getText(), uiBefore);
    console.log("VSCode実機: マスター・レイアウトの一括保存とネイティブUndo/Redoが合格");
    await frame.locator('.pg-menu > summary[aria-label="書き出す"]').click();
    assert.ok(await frame.getByRole("button", { name: "PPTX をダウンロード", exact: true }).isVisible());
    await frame.page().keyboard.press("Escape");
    assert.equal(doc.getText(), uiBefore, "パネルとメニューは文書を変更しない");
    await frame.page().screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-before.png") });
    await frame.getByRole("button", { name: "テキストを挿入", exact: true }).click();
    const textBox = frame.locator(".pg-canvas .cx-text").first();
    assert.ok(
      await textBox.evaluate((node) => {
        const box = node.getBoundingClientRect();
        return node.contains(document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2));
      }),
      "画面に合わせた倍率でも空テキストの表示位置とクリック判定が一致する",
    );
    assert.ok(await textBox.evaluate((node) => node === document.activeElement), "作成直後から文字を入力できる");
    await frame.page().keyboard.insertText("画面から入力");
    await frame.page().keyboard.press("Escape");
    const human = await tool("read_deck", { slideId: "slide-1" });
    assert.ok(JSON.stringify(human).includes("画面から入力"), "未保存の画面入力をMCPで読める");
    const humanText = parseDeck(doc.getText()).slides[0]!.elements[0]!;
    assert.ok(humanText.type === "shape" && humanText.text?.autofit.kind === "resizeShape" && !humanText.text.wrap);
    await checkClipboard(frame, doc);
    const slidesToggle = frame.locator(".pg-slide-pin");
    if ((await slidesToggle.getAttribute("aria-pressed")) === "false") {
      await frame.locator(".pg-slide-marker").first().focus();
      await frame.page().keyboard.press("Enter");
      await slidesToggle.click();
    }
    const contextBefore = doc.getText();
    await frame.locator(`.pg-canvas [data-element-id="${humanText.id}"]`).first().click({ button: "right" });
    await frame.getByRole("menuitem", { name: "要素を複製", exact: true }).click();
    await tool("read_deck");
    assert.equal(parseDeck(doc.getText()).slides[0]!.elements.length, 2, "右クリックの複製をホスト文書へ反映する");
    await vscode.commands.executeCommand("undo");
    await frame.locator(".pg-thumb").first().click({ button: "right" });
    await frame.getByRole("menuitem", { name: "スライドを追加", exact: true }).click();
    await tool("read_deck");
    const slideOrder = parseDeck(doc.getText()).slides.map((s) => s.id);
    assert.equal(slideOrder.length, 2);
    await frame.locator(".pg-thumb").first().click();
    await frame
      .locator(".pg-thumb")
      .last()
      .click({ modifiers: ["Control"] });
    assert.equal(await frame.locator('.pg-thumb[aria-pressed="true"]').count(), 2);
    await frame
      .locator(".pg-thumb")
      .last()
      .click({ modifiers: ["Control"] });
    assert.equal(await frame.locator('.pg-thumb[aria-pressed="true"]').count(), 1);
    await frame.locator(".pg-thumb").first().click();
    await frame
      .locator(".pg-thumb")
      .last()
      .click({ modifiers: ["Shift"] });
    assert.equal(await frame.locator('.pg-thumb[aria-pressed="true"]').count(), 2);
    await frame.locator(".pg-thumb").first().click({ button: "right" });
    await frame.getByRole("menuitem", { name: "スライドを複製", exact: true }).click();
    await tool("read_deck");
    assert.equal(parseDeck(doc.getText()).slides.length, 4, "複数スライドの複製を一括でホストへ反映する");
    assert.equal(await frame.locator('.pg-thumb[aria-pressed="true"]').count(), 2);
    await vscode.commands.executeCommand("undo");
    assert.deepEqual(
      parseDeck(doc.getText()).slides.map((slide) => slide.id),
      slideOrder,
      "一度の標準Undoで複数スライドの複製を戻す",
    );

    await frame
      .locator(".pg-thumb")
      .first()
      .dragTo(frame.locator(".pg-thumb").last(), { targetPosition: { x: 60, y: 100 } });
    await tool("read_deck");
    assert.deepEqual(
      parseDeck(doc.getText()).slides.map((s) => s.id),
      slideOrder.toReversed(),
      "サムネイルのドラッグをホスト文書へ反映する",
    );
    await vscode.commands.executeCommand("undo");
    assert.deepEqual(
      parseDeck(doc.getText()).slides.map((s) => s.id),
      slideOrder,
    );
    await vscode.commands.executeCommand("undo");
    assert.equal(doc.getText(), contextBefore, "右クリックと並べ替えをネイティブUndoで戻せる");
    const zoomSurface = (await frame.locator(".pg-stage").boundingBox())!;
    await frame.page().mouse.move(zoomSurface.x + zoomSurface.width / 2, zoomSurface.y + zoomSurface.height / 2);
    await frame.page().keyboard.down("Control");
    await frame.page().mouse.wheel(0, -120);
    await frame.page().keyboard.up("Control");
    await frame.waitForFunction(() => (document.querySelector('[aria-label="表示倍率"]') as HTMLSelectElement).value !== "fit");
    assert.equal(doc.getText(), contextBefore, "Ctrlホイールは文書を変更しない");
    assert.equal(
      await frame.locator(".pg-header").evaluate((el) => el.getBoundingClientRect().height),
      54,
      "VSCode全体ではなくスライドを拡大する",
    );
    await frame.getByLabel("表示倍率", { exact: true }).selectOption("fit");
    await frame.locator(`.pg-canvas [data-element-id="${humanText.id}"]`).first().click();
    {
      // VSCode は Alt 単独の押し離しでメニューへフォーカスを移すため、Alt での自由移動の後も Webview に残ることを確かめる。
      const page = frame.page();
      const shape = frame.locator(`.pg-canvas .cx-element[data-element-id="${humanText.id}"]`);
      const box = (await shape.boundingBox())!;
      const left = await shape.evaluate((node: HTMLElement) => node.style.left);
      const before = doc.getText();
      await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
      await page.keyboard.down("Alt");
      await page.mouse.down();
      for (let n = 1; n <= 10; n++) await page.mouse.move(box.x + box.width / 2 + n * 3, box.y + box.height / 2);
      await page.mouse.up();
      await page.keyboard.up("Alt");
      await tool("read_deck");
      assert.notEqual(doc.getText(), before, "Alt を押したドラッグで移動する");
      assert.equal(
        await page.evaluate(() => document.activeElement?.classList.contains("webview")),
        true,
        "Alt でのドラッグの後もフォーカスが Webview に残る",
      );
      await vscode.commands.executeCommand("undo");
      assert.equal(doc.getText(), before);
      // 後続の確認は元の位置で選択した状態から始める。
      await frame.waitForFunction(
        ({ id, left }) => document.querySelector<HTMLElement>(`.pg-canvas .cx-element[data-element-id="${id}"]`)?.style.left === left,
        { id: humanText.id, left },
      );
      await shape.click();
    }
    console.log("VSCode実機: 右クリック・スライド並べ替え・ネイティブUndo・Ctrlホイールが合格");
    const keyboard = frame.page().keyboard;
    const sidebar = frame.page().locator(".part.sidebar");
    assert.equal(await sidebar.isVisible(), false);
    await frame.getByLabel("スライド編集領域", { exact: true }).focus();
    await keyboard.press("Enter");
    await keyboard.press("Control+a");
    const readShape = async () => {
      await tool("read_deck");
      const element = parseDeck(doc.getText()).slides[0]!.elements[0]!;
      if (element.type !== "shape" || !element.text) throw new Error("本文がありません");
      return element;
    };
    for (const key of ["b", "i", "u"]) {
      await keyboard.press(`Control+${key}`);
      const shape = await readShape();
      assert.ok(
        shape.text!.paragraphs[0]!.inlines.every((i) =>
          key === "b" ? i.style.bold : key === "i" ? i.style.italic : i.style.underline === "single",
        ),
      );
      assert.equal(await sidebar.isVisible(), false, "書式変更でVSCodeのサイドバーを開かない");
    }
    await keyboard.press("Control+z");
    const undoneStyle = await readShape();
    assert.ok(
      undoneStyle.text!.paragraphs[0]!.inlines.every((i) => i.style.bold && i.style.italic && i.style.underline === "none"),
      "Undoを二重実行しない",
    );
    await keyboard.press("Control+Shift+z");
    assert.ok((await readShape()).text!.paragraphs[0]!.inlines.every((i) => i.style.underline === "single"));
    const beforeList = await readShape();
    await frame.getByRole("radio", { name: "記号の箇条書き", exact: true }).click();
    await frame.locator('[contenteditable="true"]').focus();
    await keyboard.press("Control+Home");
    await keyboard.press("Tab");
    assert.equal((await readShape()).text!.paragraphs[0]!.level, 1);
    assert.equal(await frame.evaluate(() => document.activeElement?.getAttribute("contenteditable")), "true");
    await keyboard.press("Control+z");
    assert.equal((await readShape()).text!.paragraphs[0]!.level, 0);
    await keyboard.press("Control+Shift+z");
    assert.equal((await readShape()).text!.paragraphs[0]!.level, 1);
    await keyboard.press("Shift+Tab");
    assert.equal((await readShape()).text!.paragraphs[0]!.level, 0);
    for (let i = 0; i < 3; i++) {
      await keyboard.press("Control+z");
      await tool("read_deck");
    }
    assert.deepEqual(await readShape(), beforeList);
    console.log("VSCode実機: Tab/Shift+Tabで箇条書きの階層を変更し、編集フォーカスとUndo/Redoを保持");
    if (await frame.locator('[contenteditable="true"]').count()) await keyboard.press("Escape");
    await frame.getByLabel("スライド編集領域", { exact: true }).focus();
    await keyboard.press("Control+d");
    await tool("read_deck");
    assert.equal(parseDeck(doc.getText()).slides[0]!.elements.length, 2);
    await keyboard.press("Control+z");
    await tool("read_deck");
    assert.equal(parseDeck(doc.getText()).slides[0]!.elements.length, 1, "複製のUndoを二重実行しない");
    for (let i = 0; i < 3; i++) {
      await keyboard.press("Control+z");
      await tool("read_deck");
    }
    assert.deepEqual(await readShape(), humanText);
    await keyboard.press("Control+s");
    for (let i = 0; i < 50 && doc.isDirty; i++) await new Promise((resolve) => setTimeout(resolve, 100));
    assert.equal(doc.isDirty, false, "Ctrl+SはVSCodeへ渡して保存する");
    await vscode.window.showTextDocument(other, { preview: false });
    await keyboard.press("Control+b");
    await sidebar.waitFor({ state: "visible" });
    await keyboard.press("Control+b");
    await sidebar.waitFor({ state: "hidden" });
    await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");
    console.log("VSCode実機: 書式・複製・Undo/Redoは一度だけ実行、保存とコード画面のCtrl+BはVSCodeで実行");
    await vscode.commands.executeCommand("undo");
    await vscode.commands.executeCommand("undo");
    initial = await tool("read_deck");
    assert.equal(parseDeck(doc.getText()).slides[0]!.elements.length, 0);
    await tool("propose_edits", {
      baseVersion: initial.version,
      label: "文字に合わせた自動拡縮",
      edits: [
        {
          type: "addTextBox",
          slideId: "slide-1",
          id: "fit-text",
          rect: { x: 28.35, y: 28.35, width: 7.87, height: 7.87 },
          text: "AIによる入力でも図形の幅と高さを自動調整する。",
          autofit: "resizeShape",
        },
        {
          type: "addTextBox",
          slideId: "slide-1",
          id: "fixed-text",
          rect: { x: 50, y: 100, width: 100, height: 30 },
          text: "Fixed",
        },
      ],
    });
    assert.equal(parseDeck(doc.getText()).slides[0]!.elements.length, 0);
    await frame.getByRole("button", { name: "提案を反映", exact: true }).click();
    for (let i = 0; i < 50 && !parseDeck(doc.getText()).slides[0]!.elements.length; i++)
      await new Promise((resolve) => setTimeout(resolve, 100));
    const textBoxes = parseDeck(doc.getText()).slides[0]!.elements;
    const autoText = textBoxes.find((element) => element.id === "fit-text")!;
    const fixedText = textBoxes.find((element) => element.id === "fixed-text")!;
    assert.equal(fixedText.frame.cx, points(100));
    assert.equal(fixedText.frame.cy, points(30));
    assert.ok(fixedText.type === "shape" && fixedText.text?.autofit.kind === "none" && fixedText.text.wrap);
    assert.ok(autoText.frame.cx > 100000 && autoText.frame.cy > 100000, "AI提案でも文字を計測して幅・高さを確定する");
    assert.ok(autoText.type === "shape" && autoText.text?.autofit.kind === "resizeShape");
    await vscode.commands.executeCommand("undo");
    assert.equal(parseDeck(doc.getText()).slides[0]!.elements.length, 0, "追加と自動調整は同じUndoに含める");
    await checkHistoryDuringAccept(frame, doc, api, tool);
    await checkProposalDuringDialog(frame, doc, tool);
    initial = await tool("read_deck");
    const tableProposal = await tool("propose_edits", {
      baseVersion: initial.version,
      label: "結合表",
      edits: [
        {
          type: "addTable",
          slideId: "slide-1",
          id: "table",
          rect: { x: 28.35, y: 28.35, width: 393.7, height: 15.75 },
          rows: 2,
          columns: 2,
        },
        { type: "pasteTableTsv", elementId: "table", row: 0, column: 0, text: "見出し\t\n項目\t値" },
        { type: "mergeTableCells", elementId: "table", range: { row: 0, column: 0, rowSpan: 1, columnSpan: 2 } },
      ],
    });
    assert.equal(parseDeck(doc.getText()).slides[0]!.elements.length, 0, "承認前は文書が変わらない");
    const review = frame.getByRole("dialog", { name: "AIの提案を確認", exact: true });
    await review.waitFor({ state: "visible" });
    assert.equal(await frame.locator("#app").isVisible(), false);
    await frame.page().screenshot({ path: join(process.env.PTICA_ROOT!, "out/vscode-review.png") });
    await checkReviewFocus(frame, doc);
    console.log("VS Code: the review zooms into a slide, switches its sides and keeps them across document updates");
    // The focus check changed the document and returned to the original content. Its old preview is still stale.
    await assert.rejects(
      api.viewRequest(doc.uri, "accept", { id: tableProposal.proposalId, reviewedVersion: initial.version }),
      /Review the updated proposal/,
    );
    assert.equal(doc.deck.slides[0]!.elements.length, 0);
    // Inspect the click in the same event loop turn, before even a synchronous host can reply.
    const locked = await frame.getByRole("button", { name: "提案を反映", exact: true }).evaluate((button) => {
      (button as HTMLButtonElement).click();
      const actions = [...document.querySelectorAll<HTMLButtonElement>("#proposal header button:disabled")];
      const escapeKey = new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true });
      document.dispatchEvent(escapeKey);
      return {
        labels: actions.map((action) => action.textContent),
        inert: document.getElementById("app")!.inert,
        escape: escapeKey.defaultPrevented,
      };
    });
    assert.deepEqual(locked, { labels: ["反映中…", "提案を破棄", "あとで確認"], inert: true, escape: true });
    await frame.waitForFunction(() => !document.getElementById("proposal") && !document.getElementById("app")!.inert);
    for (let i = 0; i < 50 && !parseDeck(doc.getText()).slides[0]!.elements.length; i++)
      await new Promise((resolve) => setTimeout(resolve, 100));
    const changed = parseDeck(doc.getText());
    assert.equal(changed.slides[0]!.elements[0]!.type, "table");
    assert.ok(changed.slides[0]!.elements[0]!.frame.cy > 200000, "Webviewの計測結果を同じ編集に含める");
    assert.equal(doc.isDirty, true);
    await vscode.commands.executeCommand("undo");
    assert.equal(parseDeck(doc.getText()).slides[0]!.elements.length, 0);
    await vscode.commands.executeCommand("redo");
    assert.deepEqual(parseDeck(doc.getText()), changed);
    assert.equal(await doc.save(), true);
    assert.deepEqual(loadDocument(await readFile(uri.fsPath)).deck, changed);
    const agentSkill = ".agents/skills/ptica/SKILL.md",
      claudeSkill = ".claude/skills/ptica/SKILL.md";
    for (const file of [agentSkill, claudeSkill, ".mcp.json", ".codex/config.toml"])
      assert.ok((await readFile(join(root.fsPath, file))).length);
    const pngHeader = Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==",
      "base64",
    );
    // 画像の画素数と切り離して、ホスト通信に2MBを載せた場合の応答を測る。
    const png = Buffer.concat([pngHeader, Buffer.alloc(2 * 1024 * 1024)]);
    const choosing = frame.page().waitForEvent("filechooser");
    await frame.getByRole("button", { name: "画像を挿入", exact: true }).click();
    await (await choosing).setFiles({ name: "sample.png", mimeType: "image/png", buffer: png });
    for (let i = 0; i < 50 && !parseDeck(doc.getText()).assets.length; i++) await new Promise((resolve) => setTimeout(resolve, 100));
    await tool("read_deck");
    const withImage = parseDeck(doc.getText());
    assert.equal(withImage.assets.length, 1, "画面で挿入した画像を文書に登録する");
    const writeDeck = async (deck: Deck) => {
      doc.replace(deck);
      await tool("read_deck");
    };
    const extra = structuredClone(withImage);
    extra.slides.push(
      createSlide("sync-slide", [
        createShape("sync-shape", "rect", createFrame(127000, 127000, 1000000, 1000000)),
        createImage("stable-image", withImage.assets[0]!.id, createFrame(2000000, 127000, 1000000, 1000000)),
      ]),
    );
    await writeDeck(extra);

    if ((await slidesToggle.getAttribute("aria-pressed")) === "false") {
      await frame.locator(".pg-slide-marker").first().focus();
      await frame.page().keyboard.press("Enter");
      await slidesToggle.click();
    }
    const waitForSlide = (id: string) =>
      frame.waitForFunction(
        (id) =>
          document.querySelector(".pg-canvas .cx-slide")?.getAttribute("data-slide-id") === id &&
          document.querySelector('.pg-thumb[aria-current="true"]')?.getAttribute("data-slide-id") === id,
        id,
        { timeout: 5000 },
      );
    const canvas = frame.getByLabel("スライド編集領域", { exact: true });
    await frame.getByRole("button", { name: "スライド 1", exact: true }).click();
    await canvas.press("Escape");
    for (const [key, id] of [
      ["ArrowUp", "slide-1"],
      ["ArrowDown", "sync-slide"],
      ["ArrowDown", "sync-slide"],
      ["ArrowUp", "slide-1"],
      ["ArrowDown", "sync-slide"],
    ] as const) {
      await canvas.press(key);
      await waitForSlide(id);
    }
    const slideTab = frame.page().getByRole("tab", { name: /presentation\.ptica\b/u });
    // キャンバスにフォーカスが残っていない場合も、VS Codeのタブ選択だけで操作できる。
    await frame.evaluate(() => (document.activeElement as HTMLElement | null)?.blur());
    await vscode.window.showTextDocument(other, { preview: false });
    await slideTab.click();
    await frame.waitForFunction(() => document.hasFocus() && document.activeElement?.matches(".pg-canvas"), undefined, { timeout: 5000 });
    await frame.page().keyboard.press("ArrowUp");
    await waitForSlide("slide-1");
    await frame.page().keyboard.press("ArrowDown");
    await waitForSlide("sync-slide");
    console.log("VSCode実機: タブを選ぶだけで上下キーのページ送りが合格");
    assert.deepEqual(parseDeck(doc.getText()), extra, "ページ送りは文書を書き換えない");
    const syncShape = frame.locator('.pg-canvas .cx-element[data-element-id="sync-shape"]');
    await syncShape.click();
    const top = await syncShape.evaluate((node) => (node as HTMLElement).style.top);
    await frame.page().keyboard.press("ArrowUp");
    await frame.waitForFunction(
      (top) => {
        const shape = document.querySelector<HTMLElement>('.pg-canvas .cx-element[data-element-id="sync-shape"]');
        return shape && Number.parseFloat(shape.style.top) < Number.parseFloat(top);
      },
      top,
      { timeout: 5000 },
    );
    await waitForSlide("sync-slide");
    await tool("read_deck");
    await vscode.commands.executeCommand("undo");
    await tool("read_deck");
    assert.deepEqual(parseDeck(doc.getText()), extra, "選択中の矢印キーは要素を移動する");
    await syncShape.click();
    console.log("VSCode実機: 未選択時は上下キーでページ送り、選択中は要素を移動");

    // 先頭以外のページでUndo/Redoしても、未変更の画像とサムネイルを取り外さない。
    const watch = await frame.evaluateHandle(() => {
      const canvas = document.querySelector(".pg-canvas")!;
      const image = canvas.querySelector<HTMLImageElement>("img")!;
      const thumbs = [...document.querySelectorAll(".pg-thumb")];
      const unexpected: string[] = [];
      let imageBytes = 0;
      const messages = (event: MessageEvent) => {
        if (event.data.kind === "state")
          for (const bytes of Object.values(event.data.state.images) as number[][]) imageBytes += bytes.length;
      };
      window.addEventListener("message", messages);
      const observer = new MutationObserver((records) => {
        for (const record of records) {
          if (record.type === "attributes" && record.oldValue !== "sync-slide") unexpected.push("別のページを経由した");
          for (const removed of record.removedNodes) if (removed.contains(image)) unexpected.push("未変更画像を取り外した");
        }
      });
      observer.observe(canvas, {
        subtree: true,
        childList: true,
        attributes: true,
        attributeFilter: ["data-slide-id"],
        attributeOldValue: true,
      });
      return { image, source: image.src, thumbs, unexpected, observer, messages, imageBytes: () => imageBytes };
    });
    const moved = structuredClone(extra);
    moved.slides[1]!.elements[0]!.frame.x = 254000;
    await writeDeck(moved);
    const waitPosition = (x: number) =>
      frame!.waitForFunction(
        (x) => document.querySelector<HTMLElement>('.pg-canvas .cx-element[data-element-id="sync-shape"]')?.style.left === `${x}px`,
        x,
      );
    await waitPosition(20);
    const undoTimes: number[] = [];
    const responseTimes: number[] = [];
    const historyClick = async (label: string, x: number) =>
      frame!.evaluate(
        ({ label, x }) =>
          new Promise<number>((resolve, reject) => {
            const selector = '.pg-canvas .cx-element[data-element-id="sync-shape"]';
            const start = performance.now();
            const timer = setTimeout(() => {
              observer.disconnect();
              reject(new Error("履歴が反映されません"));
            }, 2000);
            const observer = new MutationObserver(() => {
              if ((document.querySelector(selector) as HTMLElement | null)?.style.left !== `${x}px`) return;
              observer.disconnect();
              clearTimeout(timer);
              document.querySelector(selector)!.getBoundingClientRect();
              resolve(performance.now() - start);
            });
            observer.observe(document.querySelector(".pg-canvas")!, { subtree: true, childList: true, attributes: true });
            const button = [...document.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.getAttribute("aria-label") === label)!;
            button.click();
          }),
        { label, x },
      );
    for (let i = 0; i < 3; i++) {
      let started = performance.now();
      responseTimes.push(await historyClick("元に戻す", 10));
      await waitPosition(10);
      undoTimes.push(performance.now() - started);
      started = performance.now();
      responseTimes.push(await historyClick("やり直し", 20));
      await waitPosition(20);
      undoTimes.push(performance.now() - started);
    }
    console.log(`VSCode実機: 2MB画像を含むUndo/Redo ${undoTimes.map((ms) => Math.round(ms)).join(" / ")} ms`);
    console.log(`VSCode実機: Undo/Redoのクリックから同期レイアウトまで ${responseTimes.map((ms) => Math.round(ms)).join(" / ")} ms`);
    timeBudget("2MB画像を含むUndo/Redoの表示更新（最大）", Math.max(...undoTimes), 750);
    const retained = await watch.evaluate(({ image, source, thumbs, unexpected, observer, messages, imageBytes }) => {
      observer.disconnect();
      window.removeEventListener("message", messages);
      return {
        image: image === document.querySelector(".pg-canvas img") && image.src === source,
        thumbs: thumbs.every((node, i) => node === document.querySelectorAll(".pg-thumb")[i]),
        selected: document.querySelector('.pg-selection[data-element-id="sync-shape"]') !== null,
        unexpected,
        imageBytes: imageBytes(),
      };
    });
    assert.deepEqual(retained, { image: true, thumbs: true, selected: true, unexpected: [], imageBytes: 0 });
    await watch.dispose();
    await vscode.commands.executeCommand("undo");
    await waitPosition(10);
    await vscode.commands.executeCommand("undo");
    await frame.waitForFunction(() => document.querySelector(".pg-canvas .cx-slide")?.getAttribute("data-slide-id") === "slide-1");
    assert.deepEqual(parseDeck(doc.getText()), withImage);
    console.log("VSCode実機: Undo/Redoでページ・選択・未変更画像のDOMとURL・サムネイルを保持");
    const dense = structuredClone(withImage);
    const table = createTable("dense-table", createFrame(300000, 300000, 11000000, 5800000), 10, 8);
    for (const [i, cell] of table.cells.entries())
      cell.text = createTextBody([createParagraph([createTextRun(`項目 ${i + 1}。`, { size: 1400 })])]);
    dense.slides[0]!.elements.push(table);
    for (let i = 1; i < 40; i++)
      dense.slides.push(createSlide(`page-${i}`, [createImage(`image-${i}`, dense.assets[0]!.id, createFrame(0, 0, 1000000, 1000000))]));
    await writeDeck(dense);
    await frame.waitForFunction(() => document.querySelector('.pg-canvas [data-element-id="dense-table"]'));
    await frame.locator('.pg-thumb[data-slide-id="slide-1"]').click({ button: "right" });
    const moveStarted = performance.now();
    const moveTime = await frame.evaluate(() => {
      const button = [...document.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find(
        (node) => node.textContent === "スライドを末尾へ",
      )!;
      const table = document.querySelector('.pg-canvas [data-element-id="dense-table"]');
      const start = performance.now();
      button.click();
      const js = performance.now() - start;
      document.querySelector(".pg-slides")!.getBoundingClientRect();
      return {
        js,
        layout: performance.now() - start,
        reused: table === document.querySelector('.pg-canvas [data-element-id="dense-table"]'),
      };
    });
    for (let i = 0; i < 100 && parseDeck(doc.getText()).slides.at(-1)?.id !== "slide-1"; i++)
      await new Promise((resolve) => setTimeout(resolve, 10));
    assert.equal(parseDeck(doc.getText()).slides.at(-1)?.id, "slide-1");
    assert.equal(moveTime.reused, true);
    timeBudget("40枚の並べ替えの表示処理", moveTime.layout, 100);
    console.log(`VSCode実機: 40枚の並べ替え ${JSON.stringify(moveTime)} ホスト反映 ${Math.round(performance.now() - moveStarted)} ms`);
    await vscode.commands.executeCommand("undo");
    await frame.waitForFunction(() => document.querySelector(".pg-thumb")?.getAttribute("data-slide-id") === "slide-1");
    assert.deepEqual(parseDeck(doc.getText()), dense, "並べ替えのUndoで内容も保持する");
    for (const [label, expectedCount] of [
      ["スライドを追加", dense.slides.length + 1],
      ["スライドを削除", dense.slides.length],
    ] as const) {
      await frame.locator('.pg-thumb[aria-current="true"]').click({ button: "right" });
      const started = performance.now();
      const layout: number = await frame.evaluate((label) => {
        const item = [...document.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')].find((node) => node.textContent === label)!;
        const start = performance.now();
        item.click();
        document.querySelector(".pg-canvas")!.getBoundingClientRect();
        return performance.now() - start;
      }, label);
      for (let i = 0; i < 100 && parseDeck(doc.getText()).slides.length !== expectedCount; i++)
        await new Promise((resolve) => setTimeout(resolve, 10));
      assert.equal(parseDeck(doc.getText()).slides.length, expectedCount);
      timeBudget(`40枚で${label}の表示処理`, layout, 100);
      console.log(`VSCode実機: ${label} 表示 ${Math.round(layout)} ms / ホスト反映 ${Math.round(performance.now() - started)} ms`);
    }
    assert.deepEqual(parseDeck(doc.getText()), dense, "追加・削除で既存ページを変更しない");
    await vscode.commands.executeCommand("undo");
    await frame.waitForFunction((count) => document.querySelectorAll(".pg-thumb").length === count, dense.slides.length + 1);
    await vscode.commands.executeCommand("undo");
    await frame.waitForFunction((count) => document.querySelectorAll(".pg-thumb").length === count, dense.slides.length);
    assert.deepEqual(parseDeck(doc.getText()), dense, "追加・削除をUndoできる");
    const beforeRapid = (await tool("read_deck")).version;
    await frame.evaluate(() => {
      const button = document.querySelector<HTMLButtonElement>('button[aria-label="やり直し"]')!;
      button.click();
      button.click();
    });
    assert.equal((await tool("read_deck")).version, beforeRapid + 2, "連続Redoを順番どおりホストに反映する");
    assert.deepEqual(parseDeck(doc.getText()), dense);
    await frame.evaluate(() => {
      const button = document.querySelector<HTMLButtonElement>('button[aria-label="元に戻す"]')!;
      button.click();
      button.click();
    });
    assert.equal((await tool("read_deck")).version, beforeRapid + 4, "連続Undoを順番どおりホストに反映する");
    assert.deepEqual(parseDeck(doc.getText()), dense);
    await frame.locator('.pg-thumb[data-slide-id="slide-1"]').click();
    const traffic = await frame.evaluateHandle(() => {
      const requests: { method: string; images: number; slides: number }[] = [];
      const OriginalWorker = window.Worker;
      let workers = 0;
      window.Worker = class extends OriginalWorker {
        constructor(url: string | URL, options?: WorkerOptions) {
          super(url, options);
          workers++;
        }
      };
      const listener = (event: MessageEvent) => {
        const message = event.data;
        if (message.kind !== "request") return;
        const state = message.args?.state;
        requests.push({
          method: message.method,
          images: Object.values(state?.images ?? {}).reduce<number>((sum, value) => sum + (value as number[]).length, 0),
          slides: state?.deck.slides.length ?? 0,
        });
      };
      window.addEventListener("message", listener);
      return { requests, listener, OriginalWorker, workers: () => workers };
    });
    const times: Record<string, number> = {};
    let started = performance.now();
    let current = await tool("read_deck");
    times.read = performance.now() - started;
    const notes = await tool("propose_edits", {
      baseVersion: current.version,
      label: "ノートのみ",
      edits: [{ type: "setSlideProps", slideId: "slide-1", props: { notes: "変更" } }],
    });
    assert.ok(notes.proposalId);
    await frame.getByRole("button", { name: "提案を破棄", exact: true }).click();
    await frame.locator("#proposal").waitFor({ state: "detached" });
    // 確認画面を閉じても、AIタブから同じ提案を確認・破棄できる。
    current = await tool("read_deck");
    await tool("propose_edits", {
      baseVersion: current.version,
      label: "後で確認するノート",
      edits: [{ type: "setSlideProps", slideId: "slide-1", props: { notes: "後で" } }],
    });
    await frame.getByRole("button", { name: "あとで確認", exact: true }).click();
    await frame.locator("#proposal").waitFor({ state: "detached" });
    await frame.getByRole("tab", { name: "AI", exact: true }).click();
    const later = frame.locator(".pg-ai-proposals li").filter({ hasText: "後で確認するノート" });
    await later.getByRole("button", { name: "確認", exact: true }).click();
    await frame.getByRole("button", { name: "提案を破棄", exact: true }).click();
    await frame.locator("#proposal").waitFor({ state: "detached" });
    await frame.locator(".pg-ai-proposals").waitFor({ state: "detached" });
    // A new proposal from the agent does not interrupt typing in the notes. It waits in the list with a notice.
    if (!(await frame.getByRole("tab", { name: "ノート", exact: true }).isVisible()))
      await frame.getByRole("button", { name: "プロパティの表示切替" }).click();
    await frame.getByRole("tab", { name: "ノート", exact: true }).click();
    await frame.getByLabel("発表者ノート本文").click();
    current = await tool("read_deck");
    await tool("propose_edits", {
      baseVersion: current.version,
      label: "入力中に届いたノート",
      edits: [{ type: "setSlideProps", slideId: "slide-1", props: { notes: "届いた" } }],
    });
    const notice = frame.locator(".pg-ai-notice");
    await notice.waitFor({ state: "attached" });
    assert.match((await notice.textContent()) ?? "", /1 件/);
    assert.equal(await frame.locator("#proposal").count(), 0, "The review does not open while the person types in the notes");
    await frame.getByRole("tab", { name: "AI", exact: true }).click();
    const arrived = frame.locator(".pg-ai-proposals li").filter({ hasText: "入力中に届いたノート" });
    await arrived.getByRole("button", { name: "確認", exact: true }).click();
    await frame.getByRole("button", { name: "提案を破棄", exact: true }).click();
    await frame.locator("#proposal").waitFor({ state: "detached" });
    await frame.locator(".pg-ai-proposals").waitFor({ state: "detached" });
    // When the agent revises the proposal under review, the review shows the revision in its place and the list
    // keeps only the revision.
    await frame.getByRole("tab", { name: "ノート", exact: true }).click();
    await frame.getByLabel("発表者ノート本文").click();
    current = await tool("read_deck");
    const draft = await tool("propose_edits", {
      baseVersion: current.version,
      label: "改訂前のノート",
      edits: [{ type: "setSlideProps", slideId: "slide-1", props: { notes: "改訂前" } }],
    });
    await frame.locator(".pg-ai-notice").waitFor({ state: "attached" });
    await frame.getByRole("tab", { name: "AI", exact: true }).click();
    const drafted = frame.locator(".pg-ai-proposals li").filter({ hasText: "改訂前のノート" });
    await drafted.getByRole("button", { name: "確認", exact: true }).click();
    await frame.locator(`#proposal[data-id="${draft.proposalId}"]`).waitFor();
    const revision = await tool("propose_edits", {
      baseVersion: current.version,
      proposalId: draft.proposalId,
      label: "改訂後のノート",
      edits: [{ type: "setSlideProps", slideId: "slide-1", props: { notes: "改訂後" } }],
    });
    await frame.locator(`#proposal[data-id="${revision.proposalId}"]`).waitFor();
    await frame.getByRole("button", { name: "提案を破棄", exact: true }).click();
    await frame.locator("#proposal").waitFor({ state: "detached" });
    await frame.locator(".pg-ai-proposals").waitFor({ state: "detached" });
    assert.equal(
      await traffic.evaluate(({ requests }) => requests.filter((r) => r.method === "measure").length),
      0,
      "表を変更しない提案は計測しない",
    );
    current = await tool("read_deck");
    started = performance.now();
    const denseProposal = await tool("propose_edits", {
      baseVersion: current.version,
      label: "80セルの表を更新",
      edits: [{ type: "setPlainText", elementId: "dense-table", cellId: "dense-table.r0c0", text: "AIによる更新。" }],
    });
    await frame.getByRole("button", { name: "提案を反映", exact: true }).waitFor();
    times.propose = performance.now() - started;
    const unaccepted = doc.getText();
    started = performance.now();
    await tool("inspect_slide", { slideId: "slide-1", proposalId: denseProposal.proposalId });
    times.inspect = performance.now() - started;
    for (let i = 0; i < 2; i++) {
      started = performance.now();
      const picture = (await tool("render_slide", {
        slideId: "slide-1",
        proposalId: denseProposal.proposalId,
        width: 1280,
      })) as unknown as {
        data: string;
      };
      assert.deepEqual([...Buffer.from(picture.data, "base64").subarray(0, 8)], [137, 80, 78, 71, 13, 10, 26, 10]);
      times[`render${i}`] = performance.now() - started;
    }
    assert.equal(await traffic.evaluate(({ workers }) => workers()), 1, "同じPNGの取得ではWorkerによる圧縮を1回だけ行う");
    const small = (await tool("render_slide", { slideId: "slide-1", proposalId: denseProposal.proposalId, width: 640 })) as unknown as {
      data: string;
    };
    assert.equal(Buffer.from(small.data, "base64").readUInt32BE(16), 640, "幅が違えば再描画する");
    assert.equal(await traffic.evaluate(({ workers }) => workers()), 2);
    await frame.evaluate(() => {
      document.body.style.setProperty("--png-test", "1");
    });
    await tool("render_slide", { slideId: "slide-1", proposalId: denseProposal.proposalId, width: 640 });
    assert.equal(await traffic.evaluate(({ workers }) => workers()), 3, "スタイルの更新でキャッシュを無効化する");
    await frame.evaluate(() => {
      document.fonts.dispatchEvent(new Event("loadingdone"));
    });
    await tool("render_slide", { slideId: "slide-1", proposalId: denseProposal.proposalId, width: 640 });
    assert.equal(await traffic.evaluate(({ workers }) => workers()), 4, "フォントの更新でキャッシュを無効化する");
    const unchanged = (await tool("render_slide", { slideId: "slide-1", width: 640 })) as unknown as { data: string };
    assert.notEqual(unchanged.data, small.data, "同じ版でも提案と現在の文書のPNGを混同しない");
    assert.equal(await traffic.evaluate(({ workers }) => workers()), 5);
    assert.equal(doc.getText(), unaccepted, "取得は提案を承認しない");
    started = performance.now();
    await frame.getByRole("button", { name: "提案を反映", exact: true }).click();
    await frame.locator("#proposal").waitFor({ state: "detached" });
    await frame.waitForFunction(() =>
      document.querySelector('.pg-canvas [data-element-id="dense-table"]')?.textContent?.includes("AIによる更新。"),
    );
    times.accept = performance.now() - started;
    const requests = await traffic.evaluate(({ requests, listener, OriginalWorker }) => {
      window.removeEventListener("message", listener);
      window.Worker = OriginalWorker;
      return requests;
    });
    await traffic.dispose();
    assert.equal(requests.filter((r) => r.method === "measure").length, 1, "提案表示・検査・PNG取得・承認で表の計測は1回だけ");
    for (const request of requests.filter((r) => r.method === "render_slide" || r.method === "inspect_slide")) {
      assert.equal(request.slides, 1, "描画と検査は対象ページだけを送る");
      assert.equal(request.images, 0, "受信済みの2MB画像を再送しない");
    }
    console.log(
      `VSCode実機: 40枚・80セル・2MB画像のLLM操作 ${JSON.stringify(Object.fromEntries(Object.entries(times).map(([key, value]) => [key, Math.round(value)])))} ms`,
    );
    for (const [key, value] of Object.entries(times))
      timeBudget(`40枚・80セル・2MB画像のLLM操作 ${key}`, value, key === "render1" ? 300 : key === "render0" ? 1000 : 1500);
    await vscode.commands.executeCommand("undo");
    assert.deepEqual(parseDeck(doc.getText()), dense, "提案承認は1回のUndoで戻る");
    await vscode.commands.executeCommand("undo");
    assert.deepEqual(parseDeck(doc.getText()), withImage);
    const archive = vscode.Uri.joinPath(root, "export.ptica");
    await vscode.commands.executeCommand("ptica.exportDocument", archive);
    const loaded = loadDocument(await readFile(archive.fsPath));
    assert.deepEqual(loaded.deck, withImage);
    assert.deepEqual(Buffer.from(loaded.images[withImage.assets[0]!.id]!), png);
    const pptx = vscode.Uri.file(join(process.env.PTICA_ROOT!, "out/vscode.pptx"));
    await vscode.commands.executeCommand("ptica.exportPptx", pptx);
    assert.ok((await readFile(pptx.fsPath)).length > 1000);
    const imported = vscode.Uri.joinPath(root, "imported.ptica");
    await vscode.commands.executeCommand("ptica.importPptx", pptx, imported);
    assert.equal(loadDocument(await readFile(imported.fsPath)).deck.slides.length, withImage.slides.length, "書き出したPPTXを取り込める");
    const lowTableDeck = createEmptyDeck();
    const lowTable = createTable("low-table", createFrame(0, 0, 6000000, 20000), 2, 2);
    lowTable.cells[0]!.text.paragraphs[0]!.inlines = [createTextRun("取り込んだ表の本文", { size: 2400 })];
    lowTableDeck.slides.push(createSlide("low-slide", [lowTable]));
    const tablePptx = vscode.Uri.joinPath(root, "low-table.pptx");
    const tableArchive = vscode.Uri.joinPath(root, "low-table.ptica");
    await vscode.workspace.fs.writeFile(tablePptx, exportPptx(lowTableDeck).data);
    await vscode.commands.executeCommand("ptica.importPptx", tablePptx, tableArchive);
    const fitted = loadDocument(await readFile(tableArchive.fsPath)).deck;
    assert.ok(fitted.slides[0]!.elements[0]!.frame.cy > lowTable.frame.cy, "取り込み時の最小行高を保存する");
    // VS Code's save point follows the save of the row heights, so VS Code does not ask to save the document again.
    const importedTab = vscode.window.tabGroups.all
      .flatMap((group) => group.tabs)
      .find((tab) => tab.input instanceof vscode.TabInputCustom && tab.input.uri.toString() === tableArchive.toString());
    assert.equal(importedTab?.isDirty, false, "The imported document is saved in VS Code too");
    await vscode.commands.executeCommand("undo");
    await vscode.commands.executeCommand("workbench.action.files.save");
    assert.equal(
      loadDocument(await readFile(tableArchive.fsPath)).deck.slides[0]!.elements[0]!.frame.cy,
      lowTable.frame.cy,
      "行高の確定をUndoできる",
    );
    await vscode.commands.executeCommand("redo");
    await vscode.commands.executeCommand("workbench.action.files.save");
    assert.deepEqual(loadDocument(await readFile(tableArchive.fsPath)).deck, fitted, "行高の確定をRedo・保存できる");
    assert.equal(await doc.save(), true);
    await vscode.commands.executeCommand("workbench.action.closeAllEditors");
    await vscode.commands.executeCommand("vscode.openWith", uri, "ptica.archive");
    await tool("read_deck");
    assert.deepEqual(parseDeck(doc.getText()), withImage);
    const valid = doc.getText();
    // The file on disk changes, as by Git, while the document has no unsaved edits. A file that cannot be read leaves the
    // open version, and a readable one replaces it.
    const disk = await vscode.workspace.fs.readFile(uri);
    const reloads = doc.reloads;
    await vscode.workspace.fs.writeFile(uri, new TextEncoder().encode("{broken"));
    await doc.reloaded(reloads);
    await tool("read_deck");
    assert.equal(doc.getText(), valid, "A broken file on disk does not replace the open document");
    const fromDisk = parseDeck(valid);
    fromDisk.slides[0]!.notes = "Changed on disk";
    await vscode.workspace.fs.writeFile(uri, saveDocument(fromDisk, loadDocument(disk).images));
    for (let i = 0; i < 100 && parseDeck(doc.getText()).slides[0]!.notes !== "Changed on disk"; i++)
      await new Promise((resolve) => setTimeout(resolve, 100));
    assert.deepEqual(parseDeck(doc.getText()), fromDisk, "A change on disk appears while the document has no unsaved edits");
    assert.equal(doc.isDirty, false);
    await vscode.workspace.fs.writeFile(uri, disk);
    for (let i = 0; i < 100 && doc.getText() !== valid; i++) await new Promise((resolve) => setTimeout(resolve, 100));
    assert.equal(doc.getText(), valid);
    // Notes typed just before a change on disk reach the document first and stay unsaved. Undo back to the saved version
    // then reads the change.
    let view: Frame | undefined;
    for (let i = 0; i < 40 && !view; i++) {
      for (const context of browser.contexts())
        for (const page of context.pages())
          for (const candidate of page.frames())
            if (
              !view &&
              (await candidate
                .locator("#app.ptica-editor")
                .count()
                .catch(() => 0))
            )
              view = candidate;
      if (!view) await new Promise((resolve) => setTimeout(resolve, 100));
    }
    assert.ok(view);
    if (!(await view.getByRole("tab", { name: "ノート", exact: true }).isVisible()))
      await view.getByRole("button", { name: "プロパティの表示切替" }).click();
    await view.getByRole("tab", { name: "ノート", exact: true }).click();
    const typedReloads = doc.reloads;
    await view.getByLabel("発表者ノート本文").fill("Typed before the change on disk");
    const afterTyping = parseDeck(valid);
    afterTyping.slides[0]!.notes = "Changed on disk after typing";
    await vscode.workspace.fs.writeFile(uri, saveDocument(afterTyping, loadDocument(disk).images));
    await doc.reloaded(typedReloads);
    assert.ok(
      parseDeck(doc.getText()).slides.some((slide) => slide.notes === "Typed before the change on disk"),
      "Typing in the view is not lost to a change on disk",
    );
    assert.ok(doc.isDirty);
    for (let i = 0; i < 5 && doc.isDirty; i++) {
      await vscode.commands.executeCommand("undo");
      await new Promise((resolve) => setTimeout(resolve, 200));
    }
    for (let i = 0; i < 100 && parseDeck(doc.getText()).slides[0]!.notes !== afterTyping.slides[0]!.notes; i++)
      await new Promise((resolve) => setTimeout(resolve, 100));
    assert.deepEqual(parseDeck(doc.getText()), afterTyping, "Undo back to the saved version reads the change on disk");
    assert.equal(doc.isDirty, false);
    await vscode.workspace.fs.writeFile(uri, disk);
    for (let i = 0; i < 100 && doc.getText() !== valid; i++) await new Promise((resolve) => setTimeout(resolve, 100));
    assert.equal(doc.getText(), valid);
    const fresh = await tool("read_deck");
    const installedSkill = await readFile(join(root.fsPath, agentSkill), "utf8");
    const chartExample = [...installedSkill.matchAll(/^```json\r?\n([\s\S]*?)\r?\n```$/gm)]
      .map(([, json]) => JSON.parse(json!))
      .find((edit) => edit?.type === "addContent" && edit.content?.extension === "ptica.chart");
    assert.ok(chartExample, "配布されたスキルに標準グラフの編集例がある");
    const composed = await tool("propose_edits", {
      baseVersion: fresh.version,
      label: "テンプレートと接続",
      edits: [
        { type: "addSlide", id: "layout" },
        {
          type: "addTextBox",
          slideId: "layout",
          id: "layout.left",
          rect: { x: 47.24, y: 78.74, width: 196.85, height: 118.11 },
          text: "比較 A",
        },
        {
          type: "addTextBox",
          slideId: "layout",
          id: "layout.right",
          rect: { x: 354.33, y: 78.74, width: 196.85, height: 118.11 },
          text: "比較 B",
        },
        { type: "addConnector", id: "link", startId: "layout.left", endId: "layout.right", routing: "elbow" },
        { ...chartExample, slideId: "layout" },
        { type: "groupElements", id: "connected-group", elementIds: ["layout.left", "layout.right", "link"] },
      ],
    });
    const prior = doc.getText();
    const inspection = await tool("inspect_slide", { slideId: "layout", proposalId: composed.proposalId });
    assert.equal(inspection.version, fresh.version);
    const picture = (await bridgeRequest(root.fsPath, "/call", {
      name: "render_slide",
      arguments: { document: uri.toString(), slideId: "layout", proposalId: composed.proposalId, width: 640 },
    })) as { data: string; mimeType: string };
    assert.equal(picture.mimeType, "image/png");
    assert.deepEqual([...Buffer.from(picture.data, "base64").subarray(0, 8)], [137, 80, 78, 71, 13, 10, 26, 10]);
    assert.equal(doc.getText(), prior, "診断と描画は提案を承認しない");
    await vscode.commands.executeCommand("ptica.acceptProposal", composed.proposalId);
    const composedDeck = parseDeck(doc.getText());
    assert.ok(composedDeck.slides.at(-1)!.elements.some((el) => el.type === "group"));
    const chart = composedDeck.slides.at(-1)!.elements.find(isChartElement);
    assert.deepEqual(chart?.data, chartExample.content.input, "スキル掲載例のグラフを提案・描画・承認できる");
    await vscode.commands.executeCommand("undo");
    assert.equal(doc.getText(), valid);
    assert.equal(await doc.save(), true);
    const help = (await bridgeRequest(root.fsPath, "/call", { name: "get_edit_schema", arguments: { type: "composeSlide" } })) as {
      schema: unknown;
      example: unknown;
    };
    assert.ok(help.schema && help.example, "文書URIなしで個別のスキーマを取得できる");
    const discovery = (await bridgeRequest(root.fsPath, "/call", {
      name: "get_edit_schema",
      arguments: {},
    })) as { creatable: { extension: string; arguments: { extension: string } }[] };
    const chartHelpArgs = discovery.creatable.find(({ extension }) => extension === "ptica.chart")?.arguments;
    assert.deepEqual(chartHelpArgs, { extension: "ptica.chart" }, "文書URIなしで接続先の作成拡張を一覧できる");
    const chartHelp = (await bridgeRequest(root.fsPath, "/call", {
      name: "get_edit_schema",
      arguments: chartHelpArgs,
    })) as { schema: unknown; example: { content: { extension: string; input: unknown } } };
    assert.ok(chartHelp.schema);
    assert.equal(chartHelp.example.content.extension, "ptica.chart");
    assert.ok(chartHelp.example.content.input);
    const chartSearch = (await bridgeRequest(root.fsPath, "/call", {
      name: "get_edit_schema",
      arguments: { query: "編集できる標準グラフを追加" },
    })) as { matches: { type: string; extension: string }[] };
    assert.deepEqual(
      chartSearch.matches.map(({ type, extension }) => [type, extension]),
      [["addContent", "ptica.chart"]],
      "用途検索と拡張IDから取得する詳細が同じ接続先で使える",
    );
    await assert.rejects(
      () => bridgeRequest(root.fsPath, "/call", { name: "get_edit_schema", arguments: { type: "addChart" } }),
      (error: unknown) =>
        error instanceof ToolError && (error.body.alternatives as { type: string }[] | undefined)?.[0]?.type === "addContent",
      "不明な操作の代わりの編集例を構造のまま返す",
    );
    await assert.rejects(
      async () => tool("render_slide", { version: (await tool("read_deck")).version + 1000 }),
      (error: unknown) => error instanceof ToolError && error.body.code === "stale-version",
      "ホストの誤りにもcodeを付けて返す",
    );
    const layoutBase = await tool("read_deck");
    const auto = await tool("propose_edits", {
      baseVersion: layoutBase.version,
      label: "自動配置",
      edits: [
        {
          type: "composeSlide",
          id: "auto",
          layout: {
            type: "rows",
            children: [
              { type: "text", id: "auto-title", text: "自動配置", style: "title" },
              {
                type: "columns",
                widths: [2, 1],
                children: [
                  { type: "text", id: "auto-body", text: "本文を実測して配置します。".repeat(10) },
                  { type: "text", id: "auto-aside", text: "補足" },
                ],
              },
              { type: "text", id: "auto-footer", text: "後続の行", style: "caption" },
            ],
          },
        },
        {
          type: "addContent",
          slideId: "auto",
          content: { type: "text", id: "auto-page", text: "1", x: 900, y: 480, width: 30, fontSize: 14 },
        },
        { type: "reflowSlide", slideId: "auto" },
      ],
    });
    const autoInspection = (await tool("inspect_slide", { slideId: "auto", proposalId: auto.proposalId })) as unknown as {
      issues: unknown[];
    };
    assert.deepEqual(autoInspection.issues, []);
    const autoImage = (await tool("render_slide", { slideId: "auto", proposalId: auto.proposalId, width: 640 })) as unknown as {
      mimeType: string;
    };
    assert.equal(autoImage.mimeType, "image/png");
    const initialLayout = (await tool("read_deck", { includeModel: true, slideId: "auto", proposalId: auto.proposalId })) as unknown as {
      slide: Deck["slides"][number];
      status: string;
    };
    assert.equal(initialLayout.status, "pending");
    const oldFooter = initialLayout.slide.elements.find((el) => el.id === "auto-footer")!.frame;
    const revised = await tool("propose_edits", {
      baseVersion: layoutBase.version,
      proposalId: auto.proposalId,
      label: "部分修正",
      edits: [
        { type: "updateContent", elementId: "auto-title", text: "修正版", fontSize: 32 },
        { type: "updateContent", elementId: "auto-page", fontSize: 16 },
        { type: "updateLayout", slideId: "auto", gap: 28 },
        { type: "updateLayout", slideId: "auto", path: [1], gap: 32, widths: [1, 1] },
        {
          type: "updateContent",
          elementId: "auto-body",
          text: "段落を追加すると後続のフッターも移動します。\n".repeat(7),
          fontSize: 20,
          color: "334455",
        },
      ],
    });
    assert.equal(doc.getText(), valid, "プレビューと部分修正で文書を変更しない");
    assert.deepEqual(
      ((await tool("inspect_slide", { slideId: "auto", proposalId: revised.proposalId })) as unknown as { issues: unknown[] }).issues,
      [],
    );
    const revisedLayout = (await tool("read_deck", {
      includeModel: true,
      slideId: "auto",
      proposalId: revised.proposalId,
      includePt: true,
    })) as unknown as {
      slide: Deck["slides"][number];
      pt: {
        slides: {
          elements: { elementId: string; fontSize?: number; height: number }[];
          layout: { gap: number; children: { path?: number[]; gap?: number; widths?: number[] }[] };
        }[];
      };
    };
    const bodyFrame = revisedLayout.slide.elements.find((el) => el.id === "auto-body")!.frame;
    const footerFrame = revisedLayout.slide.elements.find((el) => el.id === "auto-footer")!.frame;
    assert.ok(footerFrame.y > oldFooter.y, "read_deckも追記後に再配置されたフッターを返す");
    assert.ok(footerFrame.y >= bodyFrame.y + bodyFrame.cy + 28 * 12700);
    const pageFrame = revisedLayout.slide.elements.find((el) => el.id === "auto-page")!.frame;
    assert.ok(
      pageFrame.cy > initialLayout.slide.elements.find((el) => el.id === "auto-page")!.frame.cy,
      "14pt→16ptで自由配置文字の高さが追従する",
    );
    assert.equal(revisedLayout.pt.slides[0]!.elements.find((el) => el.elementId === "auto-page")!.fontSize, 16);
    assert.equal(revisedLayout.pt.slides[0]!.layout.gap, 28);
    assert.deepEqual(revisedLayout.pt.slides[0]!.layout.children[1], {
      ...revisedLayout.pt.slides[0]!.layout.children[1],
      path: [1],
      gap: 32,
      widths: [1, 1],
    });
    const followed = await tool("read_deck", { proposalId: auto.proposalId });
    assert.equal(followed.proposalId, revised.proposalId);
    assert.equal(followed.followedFrom, auto.proposalId);
    await vscode.commands.executeCommand("ptica.acceptProposal", revised.proposalId);
    const automatic = parseDeck(doc.getText());
    assert.deepEqual(automatic.slides.at(-1), revisedLayout.slide, "読み取った計測済みの内容で承認する");
    assert.equal(automatic.slides.at(-1)!.id, "auto", "自動配置スライドを末尾に挿入する");
    assert.equal(automatic.slides.at(-1)!.elements.at(-1)!.id, "auto-page", "pt指定要素を末尾に追加する");
    await vscode.commands.executeCommand("undo");
    assert.equal(doc.getText(), valid);
    assert.equal(await doc.save(), true);
    const distributed = await readFile(join(root.fsPath, claudeSkill), "utf8");
    await writeFile(join(root.fsPath, agentSkill), "利用者によるカスタマイズ");
    await writeFile(join(root.fsPath, claudeSkill), "以前配布された内容");
    const setupStatePath = join(root.fsPath, ".ptica/setup-state.json");
    const setupState = JSON.parse(await readFile(setupStatePath, "utf8"));
    setupState.hashes[claudeSkill] = createHash("sha256").update("以前配布された内容").digest("hex");
    await writeFile(setupStatePath, JSON.stringify(setupState));
    await vscode.commands.executeCommand("ptica.setupAI");
    assert.equal(await readFile(join(root.fsPath, claudeSkill), "utf8"), distributed, "前回配布した内容のSkillを更新する");
    assert.equal(await readFile(join(root.fsPath, agentSkill), "utf8"), "利用者によるカスタマイズ");
    assert.equal(await readFile(join(root.fsPath, ".ptica/updates", agentSkill), "utf8"), distributed);
    const notification = frame
      .page()
      .locator(".notifications-toasts")
      .getByText(/AI integration: Created: 0, Updated: 1, Current: 3, Preserved: 1/);
    await notification.waitFor({ state: "visible" });
    await frame.page().getByRole("button", { name: "Show details", exact: true }).last().click();
    await frame
      .page()
      .locator(".view-lines")
      .filter({ hasText: "Compare each preserved file with its update candidate" })
      .first()
      .waitFor({ state: "visible" });
    console.log("VSCode実機: AI連携の再設定で未変更Skillを更新・変更済みSkillを保持し、通知と詳細を表示");
    await checkDocuments(root);
    await checkArchive(root, browser);
    await checkAutoSave(root, browser);
    await checkImages(root, browser);
    await checkConnectors(root, browser);
    await checkExtensions(root, browser);
    await checkTypingUndo(root, browser);
    await checkRename(root, browser);
    await checkMoves(root);
    await checkSavePoint(root);
  } finally {
    await browser.close();
  }
  console.log("VSCode実機: 初期化・Webview・MCP提案・計測・反映・ネイティブUndo/Redo・保存・再読込が合格");
}

import assert from "node:assert/strict";
import { saveDocument } from "@ptica/extension-office/document";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  points,
} from "@ptica/extension-office/model";
import type { Browser, Frame } from "playwright";
import * as vscode from "vscode";
import { timeBudget } from "../../../tools/timing-budget.ts";
import { bridgeRequest } from "../src/bridge.ts";
import { ScenarioDocument, testApi } from "./scenario-document.ts";

interface Measured {
  initial: number;
  input: number;
  batch: number;
}

async function measureInput(root: vscode.Uri, browser: Browser, name: string, count: number, history: boolean): Promise<Measured> {
  const deck = createEmptyDeck();
  for (let s = 0; s < 2; s++)
    deck.slides.push(
      createSlide(
        `${name}-${s}`,
        Array.from({ length: count }, (_, i) => {
          const el = createShape(
            `${name}-${s}-${i}`,
            "rect",
            createFrame(points(10 + (i % 20) * 35), points(10 + (Math.floor(i / 20) % 15) * 25), points(30), points(20)),
          );
          el.text = createTextBody([createParagraph([createTextRun("文字")])]);
          return el;
        }),
      ),
    );
  const uri = vscode.Uri.joinPath(root, `slides/${name}-input.ptica`);
  await vscode.workspace.fs.writeFile(uri, saveDocument(deck, {}));
  const call = (name: string) => bridgeRequest(root.fsPath, "/call", { name, arguments: { document: uri.toString() } });
  const start = performance.now();
  await call("open_document");
  try {
    await call("read_deck");
  } catch (error) {
    for (const context of browser.contexts())
      for (const page of context.pages()) {
        // biome-ignore lint/performance/useDomNodeTextContent: Playwright's Locator.innerText, which reads the text as rendered.
        console.log("読込失敗時のVSCode", (await page.locator("body").innerText()).slice(-5000));
        for (const f of page.frames())
          console.log(
            "フレーム",
            f.url(),
            await f
              .locator("#error")
              .textContent({ timeout: 100 })
              .catch(() => "なし"),
          );
      }
    throw error;
  }
  const initial = performance.now() - start;
  let frame: Frame | undefined;
  for (const context of browser.contexts())
    for (const page of context.pages())
      for (const candidate of page.frames()) {
        if (
          await candidate
            .locator(".pg-document-title")
            .filter({ hasText: `${name}-input` })
            .count()
            .catch(() => 0)
        )
          frame = candidate;
      }
  assert.ok(frame);
  await frame.locator(`.pg-canvas [data-element-id="${name}-0-${count - 1}"]`).dblclick({ force: true });
  await frame.locator('[contenteditable="true"]').waitFor();
  const started = performance.now();
  const input = await frame.evaluate(async () => {
    const root = document.querySelector<HTMLElement>('[contenteditable="true"]')!;
    const samples: number[] = [];
    for (let i = 0; i < 20; i++) {
      const start = performance.now();
      root.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: "あ", bubbles: true, cancelable: true }));
      root.getBoundingClientRect();
      samples.push(performance.now() - start);
      if (document.activeElement !== root) throw new Error("入力中のホストを保持する");
      await new Promise<void>((r) => requestAnimationFrame(() => r()));
    }
    return samples.slice(2).sort((a, b) => a - b)[9]!;
  });
  await call("read_deck");
  const batch = performance.now() - started;
  const doc = new ScenarioDocument(await testApi(), uri);
  assert.ok(doc.getText().includes("あ".repeat(20)), "20回の入力を欠落なくホストへ反映する");
  await frame.page().keyboard.press("Escape");
  if (history) {
    const after = doc.getText();
    await vscode.commands.executeCommand("undo");
    await call("read_deck");
    assert.notEqual(doc.getText(), after);
    await vscode.commands.executeCommand("redo");
    await call("read_deck");
    assert.equal(doc.getText(), after);
  }
  return { initial, input, batch };
}

export async function checkDense(root: vscode.Uri, browser: Browser): Promise<void> {
  const dense = await measureInput(root, browser, "dense", 1000, true);
  console.log(
    `VSCode実機: 2枚×1000要素 初回表示 ${Math.round(dense.initial)}ms / 入力 ${dense.input.toFixed(1)}ms / 20入力とホスト同期 ${Math.round(dense.batch)}ms`,
  );
  timeBudget("2枚×1000要素の入力と同期レイアウト（中央値）", dense.input, 16.7);
  timeBudget("2枚×1000要素の20回の入力からホスト同期まで", dense.batch, 1500);
}

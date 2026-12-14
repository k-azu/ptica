import assert from "node:assert/strict";
import type { CDPSession, Page } from "playwright";
import type { StandardEditor } from "../../../packages/editor-ui/src/index.ts";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  points,
} from "../../../packages/extension-office/src/model.ts";
import { serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1600, height: 1000 } });

// 手放した文書とエディタが解放されることを、WeakRefと数で確かめる。
// 時間やヒープのバイト数は使わないので、マシンの速さに左右されない。

/** 検査の分割の対象になる要素数にする。 */
function deckOf(prefix: string, slides = 2, count = 60) {
  const deck = createEmptyDeck();
  for (let s = 0; s < slides; s++)
    deck.slides.push(
      createSlide(
        `${prefix}s${s}`,
        Array.from({ length: count }, (_, i) => {
          const el = createShape(`${prefix}s${s}e${i}`, "rect", createFrame(points(10), points(10), points(30), points(20)));
          el.text = createTextBody([createParagraph([createTextRun("文字")])]);
          return el;
        }),
      ),
    );
  return deck;
}

interface Host extends Window {
  held: WeakRef<object>[];
}

/** 残っているタイマーを終わらせてから、GCを強制する。 */
async function collect(page: Page, cdp: CDPSession): Promise<void> {
  await page.evaluate(() => new Promise((resolve) => setTimeout(resolve, 500)));
  for (let i = 0; i < 3; i++) await cdp.send("HeapProfiler.collectGarbage");
}

async function counters(page: Page, cdp: CDPSession): Promise<{ nodes: number; listeners: number }> {
  await collect(page, cdp);
  const { metrics } = await cdp.send("Performance.getMetrics");
  const value = (name: string) => metrics.find((m) => m.name === name)!.value;
  return { nodes: value("Nodes"), listeners: value("JSEventListeners") };
}

const typeOne = `document.querySelector('[contenteditable="true"]').dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: "あ", bubbles: true, cancelable: true }));`;

/** 文書を開いてからする操作。要素を選ぶと書式パネルが文書を閉じ込めた入力欄を作る。 */
const operations: Record<string, string> = {
  操作なし: "",
  要素を選択したまま: "ui.canvas.select([id]); await tick();",
  選択して解除: "ui.canvas.select([id]); await tick(); ui.canvas.select([]); await tick();",
  文字入力: `ui.canvas.startEditing(id); await tick(); ${typeOne} await tick(); ui.canvas.exitMode("text"); await tick();`,
  文字の編集中: "ui.canvas.startEditing(id); await tick();",
  UndoとRedo: `ui.canvas.startEditing(id); await tick(); ${typeOne} ui.canvas.exitMode("text"); await tick(); ui.canvas.undo(); await tick(); ui.canvas.redo(); await tick();`,
  スライドの切替: "ui.canvas.selectSlide(1); await tick(); ui.canvas.selectSlide(0); await tick();",
};

test("retention-check", async ({ context }) => {
  const page = await context.newPage();
  page.on("pageerror", (error) => console.error(error));
  await page.goto(serverURL("playground"));
  await page.locator(".pg-canvas .cx-slide").waitFor();
  const cdp = await context.newCDPSession(page);
  await cdp.send("Performance.enable");
  const load = (deck: unknown) => page.evaluate((deck) => (window as unknown as Host).playground.replaceDocument(deck as never, {}), deck);

  let index = 0;
  for (const [label, body] of Object.entries(operations)) {
    await page.evaluate(
      async ({ deck, body }) => {
        const host = window as unknown as Host;
        const ui = host.playground;
        ui.replaceDocument(deck as never, {});
        const tick = () => new Promise((resolve) => setTimeout(resolve, 200));
        await tick();
        const id = ui.canvas.editor.deck.slides[0]!.elements[0]!.id;
        await new Function("ui", "id", "tick", `return (async () => { ${body} })()`)(ui, id, tick);
        host.held = [new WeakRef(ui.canvas.editor.deck), new WeakRef(ui.canvas.editor), new WeakRef(ui.canvas.editor.deck.slides[1]!)];
      },
      { deck: deckOf(`d${index++}`), body },
    );
    await load(deckOf("next", 1, 0));
    await collect(page, cdp);
    const alive = await page.evaluate(() => (window as unknown as Host).held.map((ref) => ref.deref() !== undefined));
    assert.deepEqual(alive, [false, false, false], `${label}の後に別の文書を開くと、前の文書とEditorを解放する`);
  }

  const reload = async () => {
    for (let i = 0; i < 10; i++) await load(deckOf("reload"));
    return counters(page, cdp);
  };
  await reload();
  const firstReload = await reload();
  const secondReload = await reload();
  assert.deepEqual(secondReload, firstReload, "文書の再読込を繰り返しても、DOMのノードとリスナーが増えない");

  const recreate = async () => {
    await page.evaluate(async () => {
      const host = window as unknown as Host;
      const Editor = host.playground.constructor as new (root: HTMLElement, options: unknown) => StandardEditor;
      host.held = [];
      for (let i = 0; i < 10; i++) {
        const root = document.createElement("div");
        root.style.cssText = "position:fixed;inset:0;visibility:hidden";
        document.body.append(root);
        const editor = new Editor(root, { deck: host.playground.canvas.editor.deck });
        await new Promise((resolve) => setTimeout(resolve, 30));
        host.held.push(new WeakRef(editor));
        editor.dispose();
        root.remove();
      }
    });
    return counters(page, cdp);
  };
  await recreate();
  const firstRecreate = await recreate();
  const alive = await page.evaluate(() => (window as unknown as Host).held.filter((ref) => ref.deref() !== undefined).length);
  assert.equal(alive, 0, "破棄したエディタを解放する");
  const secondRecreate = await recreate();
  assert.deepEqual(secondRecreate, firstRecreate, "エディタの生成と破棄を繰り返しても、DOMのノードとリスナーが増えない");

  console.log(`保持: ${Object.keys(operations).length}種類の操作の後の文書の解放、再読込とエディタの生成・破棄の頭打ちが合格`);
});

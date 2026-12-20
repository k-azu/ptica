import { fileURLToPath } from "node:url";
import { build } from "esbuild";
import type * as Engine from "../../packages/core/src/index.ts";
import type * as Core from "../../packages/extension-office/src/model.ts";
import type * as Renderer from "../../packages/renderer/src/adapter.ts";
import type * as RendererEngine from "../../packages/renderer/src/engine.ts";
import type * as TextEditor from "../../packages/text-editor/src/index.ts";
import { preparePage } from "./browser.ts";

declare global {
  interface Window {
    viewTest: Omit<typeof Engine, keyof typeof Core> & typeof Core & typeof Renderer & typeof RendererEngine & typeof TextEditor;
  }
}

import { measurementFonts, test } from "../playwright/fixtures.ts";

test.use({ launchOptions: measurementFonts, deviceScaleFactor: 1 });
test("view-check", async ({ page }) => {
  // DOM の同一性だけでは分からない、差分描画の選択範囲と編集開始時の文字位置を実ブラウザで確かめる。

  await preparePage(page);
  const bridge = await build({
    stdin: {
      contents: `import * as engine from "./packages/core/src/index.ts";
        import * as core from "./packages/extension-office/src/model.ts";
        import * as renderer from "./packages/renderer/src/adapter.ts";
        import * as rendererEngine from "./packages/renderer/src/engine.ts";
        import * as editor from "./packages/text-editor/src/index.ts";
        import { officeRenderOptions } from "./tests/fixtures/office-render-options.ts";
        window.viewTest = {
          ...engine,
          ...core,
          ...renderer,
          createSlideView: (options) => renderer.createSlideView(officeRenderOptions(options)),
          renderSlide: (deck, slide, options) => renderer.renderSlide(deck, slide, officeRenderOptions(options)),
          ...rendererEngine,
          ...editor,
        };`,
      resolveDir: fileURLToPath(new URL("../../", import.meta.url)),
    },
    bundle: true,
    platform: "browser",
    write: false,
  });
  await page.addScriptTag({ content: bridge.outputFiles[0]!.text });
  const errors = await page.evaluate(() => {
    const api = window.viewTest;
    const errors: string[] = [];
    const check = (ok: boolean, message: string) => {
      if (!ok) errors.push(message);
    };
    const box = (id: string) => {
      const run = api.createTextRun("ABC", { size: 1800 });
      return api.createTextBox(
        id,
        api.createFrame(0, 0, 5_000_000, 1_000_000),
        api.createTextBody([api.createParagraph([run], { endStyle: run.style })]),
      );
    };
    const deck = api.createEmptyDeck();
    deck.slides.push(api.createSlide("s", [box("a"), box("b")]));
    const editor = new api.Editor(deck);
    const view = api.createSlideView();
    view.update(editor.deck, editor.deck.slides[0]!);
    document.body.replaceChildren(view.element);
    const text = view.element.querySelector<HTMLElement>('[data-element-id="b"] .cx-text')!;
    text.contentEditable = "true";
    const anchor = api.domFromTextPosition(text, 1);
    const focus = api.domFromTextPosition(text, 2);
    const selection = document.getSelection()!;
    const actions: [string, () => void][] = [
      [
        "前の要素の編集",
        () => {
          editor.transact({ operations: api.insertText(editor.deck, { elementId: "a" }, 0, "X") });
        },
      ],
      [
        "Undo",
        () => {
          editor.undo();
        },
      ],
      [
        "Redo",
        () => {
          editor.redo();
        },
      ],
      ["前の要素のinvalidate", () => view.invalidate("a")],
      [
        "前の要素の削除",
        () => {
          editor.transact({ operations: [{ type: "deleteElement", elementId: "a" }] });
        },
      ],
      [
        "前への挿入",
        () => {
          editor.transact({ operations: [{ type: "insertElement", slideId: "s", parentId: null, index: 0, element: box("c") }] });
        },
      ],
    ];
    for (const [label, action] of actions) {
      text.focus();
      selection.setBaseAndExtent(anchor.node, anchor.offset, focus.node, focus.offset);
      action();
      view.update(editor.deck, editor.deck.slides[0]!);
      check(document.activeElement === text, `${label}: 後続要素のフォーカスが失われました`);
      check(
        selection.anchorNode === anchor.node &&
          selection.anchorOffset === anchor.offset &&
          selection.focusNode === focus.node &&
          selection.focusOffset === focus.offset,
        `${label}: 後続要素の選択範囲が失われました`,
      );
    }

    // 同じ文書でも表示ごとに異なる provider を持てる。再計測・編集開始でブラウザ既定値に戻らない。
    const preserved: { paragraph: HTMLElement; offset: string }[] = [];
    for (const ascent of [1.05, 1.25]) {
      const fontMetrics = () => ({ ascent, descent: 0.35 });
      const slide = api.renderSlide(editor.deck, editor.deck.slides[0]!, { fontMetrics }).element;
      document.body.append(slide);
      const p = slide.querySelector<HTMLElement>('[data-element-id="b"] .cx-p')!;
      const before = p.style.getPropertyValue("--cx-baseline-offset");
      const y = () => api.measureTextLayout(slide).find((box) => box.elementId === "b")!.paragraphs[0]![0]!.y;
      const beforeY = y();
      api.refreshTextLayout(slide);
      check(p.style.getPropertyValue("--cx-baseline-offset") === before && y() === beforeY, "Measuring again lost the given font metrics");
      const editing = new api.TextEditing({
        editor,
        labels: { typing: "Typing", textFormat: "Text format", paragraphFormat: "Paragraph format", listLevel: "List level" },
        elementId: "b",
      });
      editing.attach(p.parentElement!);
      check(p.style.getPropertyValue("--cx-baseline-offset") === before && y() === beforeY, "編集開始で文字の縦位置が変わりました");
      editing.detach();
      api.refreshTextLayout(p, { fontMetrics: () => ({ ascent: ascent + 0.2, descent: 0.35 }) });
      const overridden = p.style.getPropertyValue("--cx-baseline-offset");
      check(overridden !== before, "明示した新しいフォント寸法が反映されませんでした");
      api.refreshTextLayout(p);
      check(p.style.getPropertyValue("--cx-baseline-offset") === overridden, "再計測で更新済みのフォント寸法が失われました");
      preserved.push({ paragraph: p, offset: overridden });
    }
    api.refreshTextLayout(document.body);
    for (const { paragraph, offset } of preserved)
      check(paragraph.style.getPropertyValue("--cx-baseline-offset") === offset, "別の表示のフォント寸法が混入しました");
    return errors;
  });
  if (errors.length) throw new Error(errors.join("\n"));
  console.log("差分描画: 6操作でフォーカス・選択範囲を保持。フォント寸法: 再計測・編集開始・明示更新後も保持");
});

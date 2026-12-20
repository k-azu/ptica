import type { Editor, ShapeElement } from "@ptica/extension-office/model";
import type { CDPSession, Page } from "playwright";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1600, height: 900 },
  launchOptions: measurementFonts,
});

test("ime-check", async ({ context, browser }) => {
  // 日本語 IME の入力を Chromium で模擬して、テキストの編集（@ptica/text-editor）を確かめる。
  // CDP の Input.imeSetComposition / Input.insertText は、IME と同じ composition イベントを発生させる。
  // 実際の IME（Windows・macOS・モバイル）での確認はこの模擬試験の対象外。
  //
  // usage: pnpm browser-check ime-check

  interface Check {
    name: string;
    run: (ctx: { page: Page; cdp: CDPSession }) => Promise<void>;
  }

  const titleText = (page: Page, id = "title") =>
    page.evaluate((id) => {
      const el = (
        window as unknown as { editor: { deck: { slides: { elements: { id: string; text?: { paragraphs: unknown[] } }[] }[] } } }
      ).editor.deck.slides[0]!.elements.find((e) => e.id === id)!;
      return (el.text!.paragraphs as { inlines: { type: string; text?: string }[] }[])
        .map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "<br>")).join(""))
        .join("\n");
    }, id);

  const selection = (page: Page) =>
    page.evaluate(() => {
      const { mode } = window.playground.canvas.state;
      return mode.kind === "text" ? mode.selection : null;
    });

  function expectEqual(actual: unknown, expected: unknown, what: string): void {
    if (JSON.stringify(actual) !== JSON.stringify(expected)) {
      throw new Error(`${what}: 期待 ${JSON.stringify(expected)}、実際 ${JSON.stringify(actual)}`);
    }
  }

  /** 利用者と同じくダブルクリックでタイトルの編集を始め、カーソルを末尾に置く。 */
  async function startEditing(page: Page, id = "title"): Promise<string> {
    const box = (await page.locator(`.pg-canvas .cx-slide [data-element-id="${id}"]`).first().boundingBox())!;
    await page.mouse.dblclick(box.x + 20, box.y + 10);
    await page.waitForSelector('[contenteditable="true"]');
    const after = (await page.locator(`.pg-canvas .cx-slide [data-element-id="${id}"]`).first().boundingBox())!;
    if (Math.abs(after.x - box.x) > 0.1 || Math.abs(after.y - box.y) > 0.1)
      throw new Error("選択・編集開始でスライド上の要素が移動しました");
    const text = await titleText(page, id);
    await page.evaluate((n) => window.playground.canvas.text.setSelection(n, n), text.length);
    // IME の入力は、フォーカスのある要素に届く。
    const focused = await page.evaluate(() => document.activeElement?.getAttribute("contenteditable"));
    expectEqual(focused, "true", "編集中のテキストにフォーカスがある");
    return text;
  }

  const checks: Check[] = [
    {
      name: "中央揃えの句点は編集開始で動かず、その直後でIME入力できる",
      async run({ page, cdp }) {
        const length = (await titleText(page)).length;
        await page.evaluate((length) => {
          const editor = (window as unknown as { editor: Editor }).editor;
          const title = editor.deck.slides[0]!.elements.find((e) => e.id === "title") as ShapeElement;
          const p = structuredClone(title.text!.paragraphs[0]!);
          const style = p.inlines[0]!.style;
          p.align = "center";
          p.inlines = [{ type: "text", text: "確認。", style }];
          const result = editor.transact({
            operations: [{ type: "replaceText", elementId: "title", from: 0, to: length, paragraphs: [p] }],
          });
          if (!result.ok) throw new Error(JSON.stringify(result.errors));
        }, length);
        const markX = () =>
          page.evaluate(() => {
            const mark = document.querySelector('.pg-canvas .cx-slide [data-element-id="title"] [data-hang-mark]')!;
            const range = document.createRange();
            range.selectNodeContents(mark);
            return range.getBoundingClientRect().left;
          });
        const x = await markX();
        const before = await startEditing(page);
        const dx = (await markX()) - x;
        if (Math.abs(dx) > 0.1) throw new Error(`編集開始で句点が動きました: ${dx}px`);
        await cdp.send("Input.imeSetComposition", { text: "にゅうりょく", selectionStart: 6, selectionEnd: 6 });
        await cdp.send("Input.insertText", { text: "入力" });
        // Gives the page a moment to handle the committed text before the check reads it.
        await page.waitForTimeout(50);
        expectEqual(await titleText(page), `${before}入力`, "中央揃えでのIME確定後");
        expectEqual(await selection(page), { anchor: 5, focus: 5 }, "確定後のカーソル");
      },
    },
    {
      name: "変換して確定する（変換中の文字が文書に入らず、確定した文字だけが入る）",
      async run({ page, cdp }) {
        const before = await startEditing(page);
        for (const text of ["か", "かん", "かんじ"])
          await cdp.send("Input.imeSetComposition", { text, selectionStart: text.length, selectionEnd: text.length });
        expectEqual(await titleText(page), before, "変換中の文書");
        await cdp.send("Input.insertText", { text: "漢字" });
        // Gives the page a moment to handle the committed text before the check reads it.
        await page.waitForTimeout(50);
        expectEqual(await titleText(page), `${before}漢字`, "確定後の文書");
        expectEqual(await selection(page), { anchor: before.length + 2, focus: before.length + 2 }, "確定後のカーソル");
      },
    },
    {
      name: "続けて変換する（確定の直後に次の変換を始めても、両方が入る）",
      async run({ page, cdp }) {
        const before = await startEditing(page);
        await cdp.send("Input.imeSetComposition", { text: "にほん", selectionStart: 3, selectionEnd: 3 });
        await cdp.send("Input.insertText", { text: "日本" });
        await cdp.send("Input.imeSetComposition", { text: "ご", selectionStart: 1, selectionEnd: 1 });
        await cdp.send("Input.insertText", { text: "語" });
        // Gives the page a moment to handle the committed text before the check reads it.
        await page.waitForTimeout(50);
        expectEqual(await titleText(page), `${before}日本語`, "文書");
      },
    },
    {
      name: "変換を取り消す（文書が変わらない）",
      async run({ page, cdp }) {
        const before = await startEditing(page);
        const version = await page.evaluate(() => (window as unknown as { editor: { version: number } }).editor.version);
        await cdp.send("Input.imeSetComposition", { text: "あ", selectionStart: 1, selectionEnd: 1 });
        await cdp.send("Input.imeSetComposition", { text: "", selectionStart: 0, selectionEnd: 0 });
        // The check is that the document does not change, which a wait on a state cannot show.
        await page.waitForTimeout(50);
        expectEqual(await titleText(page), before, "文書");
        expectEqual(await page.evaluate(() => (window as unknown as { editor: { version: number } }).editor.version), version, "版");
      },
    },
    {
      name: "選択範囲を変換で置き換える（再変換と同じ流れ）",
      async run({ page, cdp }) {
        const before = await startEditing(page);
        await page.evaluate((n) => window.playground.canvas.text.setSelection(0, n), 6);
        await cdp.send("Input.imeSetComposition", { text: "かえた", selectionStart: 3, selectionEnd: 3 });
        await cdp.send("Input.insertText", { text: "変えた" });
        // Gives the page a moment to handle the committed text before the check reads it.
        await page.waitForTimeout(50);
        expectEqual(await titleText(page), `変えた${before.slice(6)}`, "文書");
      },
    },
    {
      name: "句読点の直後で変換する（変換中の文字が句読点のぶら下げの中に入らず、詰まって重ならない）",
      async run({ page, cdp }) {
        const before = await startEditing(page, "body");
        const pos = before.indexOf("。") + 1;
        await page.evaluate((n) => window.playground.canvas.text.setSelection(n, n), pos);
        await cdp.send("Input.imeSetComposition", { text: "にゅうりょく", selectionStart: 6, selectionEnd: 6 });
        const where = await page.evaluate(() => {
          const node = getSelection()!.anchorNode!;
          const el = node.nodeType === 3 ? node.parentElement! : (node as Element);
          return { inHang: Boolean(el.closest("[data-hang-mark], [data-hang]")), letterSpacing: getComputedStyle(el).letterSpacing };
        });
        expectEqual(where, { inHang: false, letterSpacing: "normal" }, "変換中の文字の場所");
        await cdp.send("Input.insertText", { text: "入力" });
        // Gives the page a moment to handle the committed text before the check reads it.
        await page.waitForTimeout(50);
        expectEqual(await titleText(page, "body"), `${before.slice(0, pos)}入力${before.slice(pos)}`, "確定後の文書");
      },
    },
    {
      name: "段落の末尾の句読点の直後に、カーソルが句読点の右に描かれる",
      async run({ page }) {
        const before = await startEditing(page, "body");
        const end = before.split("\n").reduce<number | null>((found, p, i, all) => {
          if (found !== null || !p.endsWith("。")) return found;
          return all.slice(0, i).reduce((n, q) => n + q.length + 1, 0) + p.length;
        }, null)!;
        const caretX = async (n: number) => {
          await page.evaluate((n) => window.playground.canvas.text.setSelection(n, n), n);
          return page.evaluate(() => getSelection()!.getRangeAt(0).getBoundingClientRect().left);
        };
        const a = await caretX(end - 1);
        const b = await caretX(end);
        if (!(b - a > 10)) throw new Error(`句読点の手前 ${a}px と直後 ${b}px のカーソルの位置がほとんど同じ`);
      },
    },
    {
      name: "句読点の前後で矢印キーで動き、Backspace・Delete で消せる",
      async run({ page }) {
        const before = await startEditing(page, "body");
        const pos = before.indexOf("。") + 1;
        const set = (n: number) => page.evaluate((n) => window.playground.canvas.text.setSelection(n, n), n);
        const caret = async () => ((await selection(page)) as { focus: number }).focus;
        await set(pos);
        const moves: number[] = [];
        for (const key of ["ArrowLeft", "ArrowLeft", "ArrowRight", "ArrowRight", "ArrowRight"]) {
          await page.keyboard.press(key);
          moves.push(await caret());
        }
        expectEqual(moves, [pos - 1, pos - 2, pos - 1, pos, pos + 1], "矢印キーでの位置");
        await set(pos);
        await page.keyboard.press("Backspace");
        expectEqual(await titleText(page, "body"), before.slice(0, pos - 1) + before.slice(pos), "句読点の直後での Backspace");
        await page.keyboard.press("Control+z");
        await set(pos - 1);
        await page.keyboard.press("Delete");
        expectEqual(await titleText(page, "body"), before.slice(0, pos - 1) + before.slice(pos), "句読点の直前での Delete");
      },
    },
    {
      name: "英字の入力・改行・削除・Undo（beforeinput から操作になる）",
      async run({ page }) {
        const before = await startEditing(page);
        await page.keyboard.type("ab");
        await page.keyboard.press("Enter");
        await page.keyboard.type("c");
        await page.keyboard.press("Shift+Enter");
        await page.keyboard.type("d");
        await page.keyboard.press("Backspace");
        expectEqual(await titleText(page), `${before}ab\nc<br>`, "文書");
        await page.keyboard.press("Control+z");
        expectEqual(await titleText(page), `${before}ab\nc<br>d`, "1回目の Undo（削除を戻す）");
        await page.keyboard.press("Control+z");
        expectEqual(await titleText(page), before, "2回目の Undo（続けた入力をまとめて戻す）");
      },
    },
  ];

  const url = serverURL("playground");
  const version = browser.version();
  let failed = 0;

  for (const check of checks) {
    const page = await context.newPage();
    const errors: string[] = [];
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(url);
    await page.locator(".pg-canvas .cx-slide").waitFor();
    const cdp = await page.context().newCDPSession(page);
    try {
      await check.run({ page, cdp });
      if (errors.length) throw new Error(`ページのエラー: ${errors.join(" / ")}`);
      console.log(`ok  ${check.name}`);
    } catch (error) {
      failed++;
      console.log(`NG  ${check.name}\n    ${(error as Error).message}`);
    }
    await page.close();
  }

  console.log(`\n${checks.length - failed} / ${checks.length} 件が成功（Chromium ${version} の IME の模擬）`);
  if (failed) throw new Error(`${failed} 件のIME検証が失敗しました`);
});

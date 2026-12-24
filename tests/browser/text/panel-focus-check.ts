import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
  type TableElement,
} from "@ptica/extension-office/model";
import { expect, type Page } from "playwright/test";
import { openFields, settled } from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({
  viewport: { width: 1400, height: 1000 },
  launchOptions: measurementFonts,
});

test("panel-focus-check", async ({ context }) => {
  // 文字の編集中に書式パネル・バブルを操作しても、カーソル（フォーカスと文字範囲）を保ち、続けて操作・入力できることを確かめる。

  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(400000, 400000, 6000000, 2000000),
        createTextBody(["一行目", "二行目", "三行目"].map((t) => createParagraph([createTextRun(t)]))),
      ),
      createTable("tb", createFrame(400000, 3000000, 6000000, 1200000), 2, 2),
    ]),
  );
  const url = serverURL("playground");

  const page = await context.newPage();
  const errors: string[] = [];
  page.on("pageerror", (error) => errors.push(error.message));
  await page.goto(url);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck);
  // Lets the panel and the text editor take in each change before the check reads the state.
  const settle = () => page.waitForTimeout(250);
  const state = () =>
    page.evaluate(() => {
      const p = window.playground;
      const text = (p.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).text!;
      const { mode } = p.canvas.state;
      return {
        editing: mode.kind === "text" ? mode.elementId : null,
        selection: mode.kind === "text" ? mode.selection : null,
        inEditor: !!document.activeElement?.closest('[contenteditable="true"]'),
        focus: document.activeElement?.getAttribute("aria-label") ?? null,
        paragraphs: text.paragraphs.map((q) => ({
          bullet: q.bullet.kind,
          level: q.level,
          align: q.align,
          text: q.inlines.map((i) => (i.type === "text" ? i.text : "")).join(""),
        })),
      };
    });
  await page.evaluate(() => {
    const p = window.playground;
    p.canvas.select(["t"]);
    p.canvas.startEditing("t");
    p.canvas.text.setSelection(5, 5); // In the middle of the second line
  });
  await settle();
  const select = async (label: string, index: number) => {
    const field = page.getByLabel(label, { exact: true });
    await field.selectOption(await field.evaluate((n, i) => (n as HTMLSelectElement).options[i]?.value ?? "", index));
  };
  const mark = async (name: string) => {
    const choices = await openFields(page, "記号の種類・色・開始番号");
    await choices.getByRole("radio", { name, exact: true }).click();
    // The choices stay open until Escape, which goes back to the text.
    await page.keyboard.press("Escape");
  };
  const steps: [string, () => Promise<void>][] = [
    ["記号", () => page.getByRole("radio", { name: "記号", exact: true }).click()],
    ["a mark in the choices of the bullets", () => mark("○")],
    ["番号", () => page.getByRole("radio", { name: "番号", exact: true }).click()],
    ["a form of the numbers", () => mark("1)")],
    ["階層を下げる", () => page.getByRole("button", { name: "段を下げる", exact: true }).click()],
    ["中央揃え", () => page.locator(".pg-properties").getByRole("radio", { name: "中央揃え", exact: true }).click()],
    ["太字", () => page.locator('.pg-properties [aria-label="太字"]').locator("xpath=..").click()],
    ["the font", () => select("フォント", 1)],
    ["文字の詳細", () => page.locator('.pg-properties details[data-details="文字の詳細"] > summary').click()],
    ["a section that closes", () => page.locator('.pg-properties [data-section="text-box"] .pg-section-head').click()],
    ["a section that opens", () => page.locator('.pg-properties [data-section="text-box"] .pg-section-head').click()],
    [
      "文字の色",
      async () => {
        await page.locator(".pg-inspector").getByLabel("文字の色", { exact: true }).click();
        await page.locator(".pg-color-picker").getByRole("radio", { name: "テーマの色 アクセント 2", exact: true }).click();
        // The picker stays open for another color until Escape.
        await page.keyboard.press("Escape");
      },
    ],
    ["バブルの太字", () => page.locator('.pg-bubble [aria-label="太字"]').click()],
  ];
  for (const [name, run] of steps) {
    await run();
    await settle();
    const now = await state();
    assert.equal(now.editing, "t", `${name}: 文字の編集を続ける`);
    assert.ok(now.inEditor, `${name}: フォーカスを文字の編集に戻す（${now.focus}）`);
    assert.deepEqual(now.selection, { anchor: 5, focus: 5 }, `${name}: カーソルの位置を保つ`);
  }
  let now = await state();
  assert.deepEqual(now.paragraphs[1], { bullet: "number", level: 1, align: "center", text: "二行目" });
  assert.deepEqual(now.paragraphs[0], { bullet: "none", level: 0, align: "left", text: "一行目" }, "カーソルの行だけを変える");
  await page.keyboard.type("X");
  now = await state();
  assert.equal(now.paragraphs[1]!.text, "二X行目", "操作の後もそのまま入力できる");

  // 範囲選択（一行目〜二行目）では、選んだ段落に続けて別の種類を指定できる。
  await page.evaluate(() => window.playground.canvas.text.setSelection(1, 5));
  await settle();
  await page.getByRole("radio", { name: "記号", exact: true }).click();
  await settle();
  now = await state();
  assert.deepEqual(now.selection, { anchor: 1, focus: 5 });
  assert.deepEqual(
    now.paragraphs.map((q) => q.bullet),
    ["char", "char", "none"],
  );
  // キーボードで選ぶときは、操作した欄にフォーカスを残す（読み上げと連続操作のため）。
  await page.getByRole("radio", { name: "記号", exact: true }).focus();
  await page.keyboard.press("ArrowRight");
  await settle();
  now = await state();
  assert.equal(now.focus, "番号");
  assert.deepEqual(
    now.paragraphs.map((q) => q.bullet),
    ["number", "number", "none"],
  );

  // A format chosen at the caret is for what is typed there next, and moving the caret drops it, as in PowerPoint.
  const panel = page.locator(".pg-properties");
  const runs = () =>
    page.evaluate(() => {
      const [paragraph] = (window.playground.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).text!.paragraphs;
      return paragraph!.inlines.map(({ style, ...inline }) => [
        inline.type === "text" ? inline.text : "",
        style.bold,
        style.size,
        style.baseline,
        style.fonts.eastAsian.value,
      ]);
    });
  const caret = async (at: number) => {
    await page.evaluate((at) => window.playground.canvas.text.setSelection(at, at), at);
    await settle();
  };
  await caret(1);
  const [[, bold, size, baseline, family]] = (await runs()) as [[string, boolean, number, number, string]];
  await panel.locator('[aria-label="太字"]').locator("xpath=..").click();
  await panel.getByLabel("文字の大きさ(pt)", { exact: true }).fill("40");
  await panel.getByLabel("文字の大きさ(pt)", { exact: true }).press("Enter");
  await select("フォント", 0);
  await panel.getByRole("radio", { name: "上付き", exact: true }).click();
  await settle();
  assert.equal(await panel.locator('[aria-label="太字"]').isChecked(), !bold, "the panel shows what is typed next");
  await page.keyboard.type("AB");
  await settle();
  assert.deepEqual(await runs(), [
    ["一", bold, size, baseline, family],
    ["AB", !bold, 4000, 30000, "major"],
    ["行目", bold, size, baseline, family],
  ]);
  await caret(4);
  await panel.locator('[aria-label="太字"]').locator("xpath=..").click();
  await page.keyboard.press("ArrowRight");
  await settle();
  assert.equal(await panel.locator('[aria-label="太字"]').isChecked(), bold);
  await page.keyboard.type("C");
  await settle();
  assert.deepEqual((await runs())[2], ["行目C", bold, size, baseline, family]);

  // 表のセルの編集でも同じ。
  await page.evaluate(() => {
    const p = window.playground;
    p.canvas.exitMode("text");
    p.canvas.select(["tb"]);
    p.canvas.startEditing("tb", { cellId: "tb.r0c0" });
  });
  await page.keyboard.type("セル");
  await settle();
  await page.locator(".pg-properties").getByRole("radio", { name: "中央揃え", exact: true }).click();
  await settle();
  await page.keyboard.type("A");
  const cell = await page.evaluate(() => {
    const p = window.playground;
    const c = (p.canvas.editor.deck.slides[0]!.elements[1] as TableElement).cells[0]!;
    const { mode } = p.canvas.state;
    return {
      editing: mode.kind === "text" ? mode.elementId : null,
      align: c.text.paragraphs[0]!.align,
      text: c.text.paragraphs[0]!.inlines.map((i) => (i.type === "text" ? i.text : "")).join(""),
    };
  });
  assert.deepEqual(cell, { editing: "tb", align: "center", text: "セルA" });
  assert.deepEqual(errors, []);
  console.log(
    "書式パネル: 文字の編集中のボタン・ラジオ・トグル・選択欄・色・タブ・詳細・バブルでカーソルを保ち、続けて操作・入力できる: 合格",
  );
});

/** What has the keyboard: the text that is edited, or a control, by its name. */
const TEXT = "the text";
const focused = (page: Page): Promise<string> =>
  page.evaluate((text) => {
    const { activeElement } = document;
    if (activeElement?.closest('.pg-canvas [contenteditable="true"]')) return text;
    return activeElement?.getAttribute("aria-label") ?? activeElement?.tagName ?? "nothing";
  }, TEXT);

/** Has the slide and the panel drawn again, as for a change of others, and waits until the panel shows it. */
async function drawnAgain(page: Page): Promise<void> {
  await page.evaluate(() => {
    document.querySelector(".pg-properties [data-section]")!.setAttribute("data-before", "");
    window.playground.canvas.view.refresh();
  });
  await page.locator(".pg-properties [data-before]").waitFor({ state: "detached" });
  await settled(page);
}

type Run = (changes: boolean) => Promise<void>;
/** One way to set a value, and what has the keyboard after it. */
type Way = readonly [name: string, focus: string, run: Run];

/** The ways to set a value in the panel and in the bubble. With changes false, the text already has the value. */
function ways(page: Page): Way[] {
  const panel = page.locator(".pg-properties"),
    bubble = page.locator(".pg-bubble"),
    popover = page.locator(".pg-bubble-popover"),
    list = page.locator(".pg-list-popover"),
    colors = page.locator(".pg-color-picker"),
    // The path to the text ends before that.
    blank = page.locator(".pg-scope-bar");
  const size = panel.getByLabel("文字の大きさ(pt)", { exact: true }),
    font = panel.getByLabel("フォント", { exact: true }),
    color = panel.getByLabel("文字の色", { exact: true }),
    bold = panel.getByLabel("太字", { exact: true });
  const align = (name: string) => panel.getByRole("radio", { name, exact: true });
  const swatch = (changes: boolean) =>
    colors.getByRole("radio", { name: changes ? "テーマの色 アクセント 2" : "テーマの色 濃色 1", exact: true });
  const keys = async (...names: (string | false)[]) => {
    for (const name of names) if (name) await page.keyboard.press(name);
  };
  const typeSize = async (changes: boolean) => {
    await size.focus();
    await page.keyboard.type(changes ? "33" : "18");
  };
  const inBubble = async (...names: (string | false)[]) => keys("Alt+F10", "Home", ...names);
  return [
    [
      "a size and Tab",
      "文字の色",
      async (changes) => {
        await typeSize(changes);
        await keys("Tab");
      },
    ],
    [
      "a size and Shift+Tab",
      "フォント",
      async (changes) => {
        await typeSize(changes);
        await keys("Shift+Tab");
      },
    ],
    [
      "a size and Enter",
      "文字の大きさ(pt)",
      async (changes) => {
        await typeSize(changes);
        await keys("Enter");
      },
    ],
    [
      "a size by arrows",
      "文字の大きさ(pt)",
      async (changes) => {
        await size.focus();
        await keys("ArrowUp", !changes && "ArrowDown");
      },
    ],
    [
      "a size from the list by keys",
      "文字の大きさ(pt)",
      async (changes) => {
        await size.focus();
        await keys("Alt+ArrowDown", changes && "ArrowDown", "Enter");
      },
    ],
    [
      "a toggle by keys",
      "太字",
      async (changes) => {
        await bold.focus();
        await keys("Space", !changes && "Space");
      },
    ],
    [
      "a choice by keys",
      "中央揃え",
      async (changes) => {
        await align("左揃え").focus();
        await keys("ArrowRight");
        if (!changes) await keys("Space");
      },
    ],
    [
      "a font by keys",
      "フォント",
      async (changes) => {
        await font.focus();
        await keys("Enter", changes && "ArrowDown", "Enter");
      },
    ],
    [
      "a color by keys",
      "文字の色",
      async (changes) => {
        await color.focus();
        await keys("Enter", changes && "ArrowRight", "Enter");
        await expect(colors).toBeVisible();
        await keys("Escape");
      },
    ],
    [
      "a size and a press on a toggle",
      TEXT,
      async (changes) => {
        await size.click();
        await page.keyboard.type(changes ? "33" : "18");
        await bold.locator("xpath=..").click();
      },
    ],
    [
      "a size and a press beside the fields",
      TEXT,
      async (changes) => {
        await size.click();
        await page.keyboard.type(changes ? "33" : "18");
        await blank.click({ position: { x: 250, y: 5 } });
      },
    ],
    [
      "a size from the list with the pointer",
      TEXT,
      async (changes) => {
        await panel.getByRole("button", { name: "文字の大きさ(pt)の候補", exact: true }).click();
        await list.getByRole("option", { name: changes ? "20 pt" : "18 pt", exact: true }).click();
      },
    ],
    [
      "a size by dragging its name",
      TEXT,
      async (changes) => {
        const { x, y } = (await panel.locator(".pg-scrub").first().boundingBox())!;
        await page.mouse.move(x + 4, y + 4);
        await page.mouse.down();
        await page.mouse.move(x + 14, y + 4);
        if (!changes) await page.mouse.move(x + 4, y + 4);
        await page.mouse.up();
      },
    ],
    [
      "a toggle with the pointer",
      TEXT,
      async (changes) => {
        for (let presses = changes ? 1 : 2; presses > 0; presses--) await bold.locator("xpath=..").click();
      },
    ],
    ["a choice with the pointer", TEXT, (changes) => align(changes ? "中央揃え" : "左揃え").click()],
    [
      "a font with the pointer",
      TEXT,
      async (changes) => {
        await font.click();
        await list.locator(`[role="option"][aria-selected="${!changes}"]`).first().click();
      },
    ],
    [
      "a color with the pointer and Escape",
      TEXT,
      async (changes) => {
        await color.click();
        await swatch(changes).click();
        await expect(swatch(changes)).toBeFocused();
        await keys("Escape");
      },
    ],
    [
      "a color with the pointer and a press outside",
      TEXT,
      async (changes) => {
        await color.click();
        await swatch(changes).click();
        await blank.click({ position: { x: 250, y: 5 } });
        await expect(colors).toBeHidden();
      },
    ],
    [
      "a color after a press beside the colors",
      TEXT,
      async (changes) => {
        await color.click();
        await colors.locator("h3").first().click();
        await swatch(changes).click();
        await colors.locator("h3").first().click();
        await keys("Escape");
        await expect(colors).toBeHidden();
      },
    ],
    ["a toggle of the bubble by keys", "太字", (changes) => inBubble("ArrowRight", "Enter", !changes && "Enter")],
    [
      "a size of the bubble by keys",
      "大きさ",
      async (changes) => {
        await inBubble("Enter");
        await page.keyboard.type(changes ? "33" : "18");
        await keys("Enter");
        expect(await focused(page)).toBe("文字の大きさ(pt)");
        await keys("Escape");
      },
    ],
    [
      "a toggle of the bubble with the pointer",
      TEXT,
      async (changes) => {
        for (let presses = changes ? 1 : 2; presses > 0; presses--) await bubble.getByRole("button", { name: "太字", exact: true }).click();
      },
    ],
    [
      "a size of the bubble with the pointer",
      TEXT,
      async (changes) => {
        await bubble.getByRole("button", { name: "大きさ", exact: true }).click();
        await popover.getByRole("option", { name: changes ? "20 pt" : "18 pt", exact: true }).click();
        expect(await focused(page)).toBe("文字の大きさ(pt)");
        await keys("Escape");
      },
    ],
    [
      "a color of the bubble with the pointer",
      TEXT,
      async (changes) => {
        await bubble.getByRole("button", { name: "文字の色", exact: true }).click();
        await swatch(changes).click();
        await expect(swatch(changes)).toBeFocused();
        await keys("Escape");
      },
    ],
  ];
}

/** Shows a text box and a table with 甲乙丙 in the box and the first cell, and edits one of them, or selects the box. */
async function open(page: Page, id: "box" | "table", selection?: { anchor: number; focus: number }): Promise<void> {
  const text = () => createTextBody([createParagraph([createTextRun("甲乙丙")])]);
  const table = createTable("table", createFrame(400000, 3000000, 6000000, 1200000), 2, 2);
  table.cells[0]!.text = text();
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTextBox("box", createFrame(400000, 400000, 6000000, 1200000), text()), table]));
  await page.evaluate(
    ({ deck, id, selection }) => {
      const { playground } = window;
      playground.replaceDocument(deck, {});
      playground.canvas.select([id]);
      if (!selection) return;
      playground.canvas.startEditing(id, id === "table" ? { cellId: "table.r0c0" } : {});
      playground.canvas.text.setSelection(selection.anchor, selection.focus);
    },
    { deck, id, selection },
  );
  await drawnAgain(page);
}

for (const [name, id, selection] of [
  ["at a caret in a cell", "table", { anchor: 3, focus: 3 }],
  ["for a selection", "box", { anchor: 0, focus: 3 }],
] as const)
  test(`a value set ${name} leaves the keyboard where the person works`, async ({ page }) => {
    await page.goto(serverURL("playground"));
    await page.waitForFunction(() => window.playground);
    for (const [way, focus, run] of ways(page))
      for (const changes of [true, false]) {
        await open(page, id, selection);
        await run(changes);
        await drawnAgain(page);
        const { mode, shown } = await page.evaluate(() => ({
          mode: window.playground.canvas.state.mode,
          shown: getSelection()!.toString(),
        }));
        const now = { focus: await focused(page), selection: mode.kind === "text" ? mode.selection : null };
        expect(now, `${way}, ${changes ? "another value" : "the same value"}`).toEqual({ focus, selection });
        // A button that has the focus leaves the selection in sight.
        if (selection.focus !== selection.anchor && [TEXT, "太字"].includes(focus)) expect(shown, way).toBe("甲乙丙");
      }
  });

for (const [name, selection] of [
  ["while text is edited", { anchor: 0, focus: 3 }],
  ["of a selected element", undefined],
] as const)
  test(`a press on a control applies after the value typed before it ${name}`, async ({ page }) => {
    await page.goto(serverURL("playground"));
    await page.waitForFunction(() => window.playground);
    await open(page, "box", selection);
    const style = () =>
      page.evaluate(() => {
        const [paragraph] = (window.playground.canvas.editor.deck.slides[0]!.elements[0] as ShapeElement).text!.paragraphs;
        const { size, color } = paragraph!.inlines[0]!.style;
        return { align: paragraph!.align, size, color: color.value };
      });
    const panel = page.locator(".pg-properties");
    await panel.getByLabel("文字の大きさ(pt)", { exact: true }).click();
    await page.keyboard.type("33");
    await panel.getByRole("radio", { name: "中央揃え", exact: true }).hover();
    await page.mouse.down();
    // The person holds the button down for longer than the panel takes to show the size.
    await page.evaluate(() => new Promise((resolve) => setTimeout(resolve, 200)));
    await settled(page);
    await page.mouse.up();
    await expect.poll(style).toMatchObject({ align: "center", size: 3300 });

    await drawnAgain(page);
    await panel.getByLabel("文字の色", { exact: true }).click();
    const colors = page.locator(".pg-color-picker");
    await colors.getByLabel("色コード", { exact: true }).fill("#FF0000");
    await colors.getByRole("radio", { name: "テーマの色 アクセント 2", exact: true }).click();
    await expect.poll(style).toMatchObject({ color: "accent2" });
    expect(await focused(page)).toBe("テーマの色 アクセント 2");
  });

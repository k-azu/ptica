import assert from "node:assert/strict";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import type { Page } from "playwright";
import { expect } from "playwright/test";
import { PNG } from "pngjs";
import {
  clickEditorButton,
  expandPropertyDetails,
  openMasterEditor,
  panelField,
  panelToggle,
  setColorCode,
  takeTool,
} from "../../playwright/editor-controls.ts";
import { measurementFonts, serverURL, test } from "../../playwright/fixtures.ts";

test.use({ viewport: { width: 1280, height: 800 }, launchOptions: measurementFonts });

/** The themes of VS Code, with the contrast that text needs in each. */
const THEMES = { light: 4.5, dark: 4.5, "hc-dark": 7, "hc-light": 7 };

function deck() {
  const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("one", [
      createTextBox("text", createFrame(1000000, 500000, 6000000, 800000), text("四半期の計画")),
      createShape("shape", "roundRect", createFrame(1000000, 1800000, 3000000, 1200000), { text: text("調査") }),
      createTable("table", createFrame(5000000, 1800000, 5000000, 1500000), 3, 3),
    ]),
    ...Array.from({ length: 29 }, (_, i) => createSlide(`slide-${i}`)),
  ];
  deck.sections = [{ id: "section", name: "はじめに", slideIds: deck.slides.map((slide) => slide.id) }];
  return deck;
}
async function open(page: Page, theme: string): Promise<void> {
  await page.goto(`${serverURL("playground")}&theme=${theme}`);
  await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), deck());
  await select(page, "text");
}
const frames = (page: Page) =>
  page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
async function select(page: Page, ...ids: string[]): Promise<void> {
  await page.evaluate((ids) => window.playground.canvas.select(ids), ids);
  await frames(page);
}
const openMenu = (page: Page, name: string) => page.locator(`.pg-menu > summary[aria-label="${name}"]`).click();
const panelTab = (page: Page, name: string) => page.locator(".pg-tab").filter({ hasText: name }).click();
const closeWithEscape = async (page: Page) => page.keyboard.press("Escape");

/** The parts of the UI, each opened as a person does. A part closes what it opened. */
const PARTS: Record<string, (page: Page, look: () => Promise<void>) => Promise<void>> = {
  "the header, the slide list and the panel of a text": (_page, look) => look(),
  "the panel of a shape, with every section and fold open": async (page, look) => {
    await select(page, "shape");
    await expandPropertyDetails(page);
    const panel = page.locator(".pg-tab-panel:visible");
    const height = await panel.evaluate((node) => node.clientHeight);
    const all = await panel.evaluate((node) => node.scrollHeight);
    for (let top = 0; top < all; top += height) {
      await panel.evaluate((node, top) => node.scrollTo({ top }), top);
      await look();
    }
  },
  "the lists of the panel, one with a search and one with pictures": async (page, look) => {
    await select(page, "shape");
    await setColorCode(page, "線の色", "112233");
    for (const label of ["フォント", "線の種類"]) {
      await (await panelField(page, label)).click();
      await page.locator(".pg-list-popover").waitFor();
      await look();
      await closeWithEscape(page);
    }
  },
  "a value that a field cannot take, in the panel and in the bubble": async (page, look) => {
    await select(page, "shape");
    await (await panelField(page, "回転(度)")).fill("999");
    await (await panelField(page, "位置X(cm)")).fill("");
    await (await panelField(page, "位置Y(cm)")).focus();
    await expect(page.locator(".pg-field-problem")).toHaveCount(2);
    await look();
    await select(page, "text");
    await page.locator('.pg-bubble [aria-label="大きさ"]').click();
    const size = page.locator('.pg-bubble-popover [aria-label="文字の大きさ(pt)"]');
    await size.fill("9999");
    await size.press("Tab");
    await expect(page.locator(".pg-bubble-popover .pg-field-problem")).toBeVisible();
    await look();
    await closeWithEscape(page);
  },
  "the panel and the bubble of table cells whose values differ": async (page, look) => {
    await page.locator(".pg-canvas .cx-cell").first().click();
    await page.locator('.pg-bubble [aria-label="斜体"]').click();
    await page
      .locator(".pg-canvas .cx-cell")
      .nth(4)
      .click({ modifiers: ["Shift"] });
    await look();
    for (const name of ["罫線", "行と列", "揃え"]) {
      await page.locator(`.pg-bubble [aria-label="${name}"]`).click();
      await look();
      await closeWithEscape(page);
    }
  },
  "the bubble under the keyboard": async (page, look) => {
    await select(page, "shape");
    await page.locator(".pg-canvas").focus();
    await page.keyboard.press("Alt+F10");
    await expect(page.locator(".pg-bubble-tip")).toBeVisible();
    await look();
    await closeWithEscape(page);
  },
  "the settings of the slide and the document": async (page, look) => {
    await select(page);
    await look();
    await page.locator(".pg-scope").first().click();
    await look();
  },
  menus: async (page, look) => {
    for (const menu of ["ファイル", "書き出す", "表示", "発表の始め方"]) {
      await openMenu(page, menu);
      await look();
      await closeWithEscape(page);
    }
  },
  "the insert tools": async (page, look) => {
    for (const tool of ["図形", "表", "グラフ", "そのほか"]) {
      await takeTool(page, tool);
      await look();
      await closeWithEscape(page);
    }
    await takeTool(page, "テキスト");
    await look();
    await closeWithEscape(page);
  },
  "the color picker": async (page, look) => {
    await select(page, "shape");
    await page.locator('.pg-bubble [aria-label="塗り"]').click();
    const kinds = page.locator(".pg-color-picker").getByRole("radiogroup", { name: "塗りの種類" }).getByRole("radio");
    for (const kind of ["単色", "グラデーション", "柄", "画像", "なし"]) {
      await kinds.filter({ hasText: kind }).click();
      await look();
    }
    await closeWithEscape(page);
  },
  "the search": async (page, look) => {
    await page.locator(".pg-canvas").focus();
    await page.keyboard.press("Control+h");
    await page.keyboard.type("調査");
    await look();
    await closeWithEscape(page);
  },
  "the context menu": async (page, look) => {
    await select(page, "shape");
    await page.locator(".pg-canvas").focus();
    await page.keyboard.press("Shift+F10");
    await look();
    await closeWithEscape(page);
  },
  "a failure in a notice, and the guidance of the format brush": async (page, look) => {
    await page.evaluate(() => {
      window.playground.notify({ kind: "error", text: "書き出せませんでした。" });
      window.playground.canvas.setFormatBrush("sticky");
    });
    await look();
    await page.evaluate(() => window.playground.canvas.setFormatBrush(null));
    await page.getByRole("button", { name: "閉じる", exact: true }).click();
  },
  "the notes and the changes of the AI": async (page, look) => {
    await panelTab(page, "ノート");
    await look();
    await panelTab(page, "AI");
    await page.evaluate(() =>
      window.playground.callTool("edit_deck", {
        baseVersion: window.playground.canvas.editor.version,
        title: "見出しを短くする",
        edits: [{ type: "setPlainText", elementId: "text", text: "計画" }],
      }),
    );
    await page.getByRole("button", { name: "確認する", exact: true }).first().waitFor();
    await look();
    await page.getByRole("button", { name: "確認する", exact: true }).first().click();
    await page.locator(".pg-compare-card").first().waitFor();
    await look();
    await closeWithEscape(page);
    await panelTab(page, "デザイン");
  },
  "the list of layouts and the editing of masters": async (page, look) => {
    await clickEditorButton(page, "レイアウトから追加");
    await look();
    await page.locator("dialog[open]").getByRole("button", { name: "閉じる", exact: true }).click();
    await openMasterEditor(page);
    await look();
    await page.locator("dialog[open]").getByRole("button", { name: "変更を破棄して終了", exact: true }).click();
  },
  "the page of a document without slides": async (page, look) => {
    await page.evaluate((deck) => window.playground.replaceDocument(deck, {}), createEmptyDeck());
    await page.getByText("まだスライドがありません").waitFor();
    await look();
  },
};

type Rgb = readonly number[];
const luminance = (color: Rgb) => {
  const [r, g, b] = color.map((value) => (value / 255 <= 0.03928 ? value / 255 / 12.92 : ((value / 255 + 0.055) / 1.055) ** 2.4));
  return 0.2126 * r! + 0.7152 * g! + 0.0722 * b!;
};
const contrast = (a: Rgb, b: Rgb) => {
  const [low, high] = [luminance(a), luminance(b)].sort((x, y) => x - y);
  return (high! + 0.05) / (low! + 0.05);
};

/** The text that a person can read now, outside the slides. A disabled control may be faint, so it is left out. */
const shownText = (page: Page) =>
  page.evaluate(() => {
    const canvas = document.createElement("canvas");
    canvas.width = canvas.height = 1;
    const context = canvas.getContext("2d", { willReadFrequently: true })!;
    const rgba = (color: string) => {
      context.clearRect(0, 0, 1, 1);
      context.fillStyle = color;
      context.fillRect(0, 0, 1, 1);
      return [...context.getImageData(0, 0, 1, 1).data];
    };
    const found: { text: string; size: number; color: number[]; opacity: number; x: number; y: number; width: number; height: number }[] =
      [];
    const add = (element: Element, text: string, rect: DOMRect, style: CSSStyleDeclaration) => {
      const x = Math.max(0, Math.ceil(rect.x)),
        y = Math.max(0, Math.ceil(rect.y));
      const width = Math.min(innerWidth, Math.floor(rect.right)) - x,
        height = Math.min(innerHeight, Math.floor(rect.bottom)) - y;
      if (!text.trim() || width < 2 || height < 2) return;
      const top = document.elementFromPoint(x + width / 2, y + height / 2);
      if (!top || !(top.contains(element) || element.contains(top))) return;
      let opacity = 1;
      for (let node: Element | null = element; node; node = node.parentElement) opacity *= Number(getComputedStyle(node).opacity);
      found.push({
        text: text.trim().slice(0, 40),
        size: Number.parseFloat(style.fontSize),
        color: rgba(style.color),
        opacity,
        x,
        y,
        width,
        height,
      });
    };
    const texts = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    for (let node = texts.nextNode(); node; node = texts.nextNode()) {
      const element = node.parentElement!;
      if (element.closest(".cx-slide, .cx-handles, option, style, script, :disabled, [aria-disabled='true']")) continue;
      if (!element.checkVisibility({ opacityProperty: true, visibilityProperty: true })) continue;
      const range = document.createRange();
      range.selectNodeContents(node);
      for (const rect of range.getClientRects()) add(element, node.textContent!, rect, getComputedStyle(element));
    }
    for (const field of document.querySelectorAll<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>("input, select, textarea")) {
      if (field.disabled || !field.checkVisibility({ opacityProperty: true, visibilityProperty: true })) continue;
      if (["checkbox", "radio", "range", "color"].includes(field.type)) continue;
      const hint = !field.value && "placeholder" in field ? field.placeholder : "";
      const shown = field instanceof HTMLSelectElement ? (field.selectedOptions[0]?.text ?? "") : field.value || hint;
      add(field, shown, field.getBoundingClientRect(), getComputedStyle(field, hint ? "::placeholder" : undefined));
    }
    return found;
  });

/** The color that covers the most of a part of the screen, as it was drawn. */
function ground(screen: PNG, { x, y, width, height }: { x: number; y: number; width: number; height: number }): Rgb {
  const counts = new Map<string, number>();
  for (let row = y; row < y + height; row++)
    for (let column = x; column < x + width; column++) {
      const at = (row * screen.width + column) * 4;
      const color = screen.data.subarray(at, at + 3).join();
      counts.set(color, (counts.get(color) ?? 0) + 1);
    }
  return [...counts]
    .sort((a, b) => b[1] - a[1])[0]![0]
    .split(",")
    .map(Number);
}

/** Every text is at least 12px and stands out from what is drawn behind it, in each theme. */
test("theme-check", async ({ page }) => {
  await page.emulateMedia({ reducedMotion: "reduce" });
  const problems = new Set<string>();
  for (const [theme, needed] of Object.entries(THEMES)) {
    await open(page, theme);
    let read = 0;
    for (const [part, visit] of Object.entries(PARTS))
      await test.step(`${theme}: ${part}`, () =>
        visit(page, async () => {
          await frames(page);
          const texts = await shownText(page);
          read += texts.length;
          // The screen without its text shows the real ground, whatever draws it. The shadow of what opened lies over a text
          // as well as over its ground, so it is left out of both.
          const hidden = await page.addStyleTag({
            content:
              "*, ::placeholder { color: transparent !important; -webkit-text-fill-color: transparent !important; caret-color: transparent !important; box-shadow: none !important; }",
          });
          const screen = PNG.sync.read(await page.screenshot());
          await hidden.evaluate((style) => (style as HTMLElement).remove());
          for (const text of texts) {
            const behind = ground(screen, text);
            const alpha = (text.color[3]! / 255) * text.opacity;
            const drawn = behind.map((value, i) => text.color[i]! * alpha + value * (1 - alpha));
            const ratio = contrast(drawn, behind);
            if (text.size < 12) problems.add(`${theme}, ${part}: "${text.text}" is ${text.size}px`);
            // The 0.05 is for the rounding of blended colors.
            if (ratio < needed - 0.05) problems.add(`${theme}, ${part}: "${text.text}" has ${ratio.toFixed(2)}:1 on ${behind.join()}`);
          }
        }));
    assert.ok(read > 400, `only ${read} texts were found in ${theme}`);
  }
  assert.deepEqual([...problems], []);
});

for (const theme of Object.keys(THEMES))
  test(`${theme}: the keyboard focus looks the same on every kind of control`, async ({ page }) => {
    await page.emulateMedia({ reducedMotion: "reduce" });
    await open(page, theme);
    const rings = new Map<string, string[]>();
    const walk = async () => {
      for (let i = 0; i < 160; i++) {
        await page.keyboard.press("Tab");
        const focus = await page.evaluate(() => {
          const element = document.activeElement;
          if (!element || element === document.body) return "end";
          if (element.closest(".cx-slide, .cx-handles")) return;
          const seen = window as unknown as { seenFocus?: Set<Element> };
          seen.seenFocus ??= new Set();
          // Tab goes over the elements of the slide while the focus stays on the slide.
          if (seen.seenFocus.has(element)) return element.matches(".pg-canvas") ? undefined : "end";
          seen.seenFocus.add(element);
          const kind = [element.localName, element.getAttribute("type"), element.getAttribute("role"), element.getAttribute("aria-pressed")]
            .filter(Boolean)
            .join(" ");
          const name = element.getAttribute("aria-label") ?? element.textContent!.trim();
          // The frame around a field can show the ring in place of the field.
          for (let node: Element | null = element; node && node !== document.body; node = node.parentElement) {
            const style = getComputedStyle(node);
            if (style.outlineStyle === "none" || !Number.parseFloat(style.outlineWidth)) continue;
            return { kind, name, ring: `${style.outlineWidth} ${style.outlineStyle} ${style.outlineColor} at ${style.outlineOffset}` };
          }
          return { kind, name, ring: "none" };
        });
        if (focus === "end") break;
        if (focus) rings.set(focus.ring, [...(rings.get(focus.ring) ?? []), `${focus.kind}: ${focus.name}`]);
      }
    };
    await walk();
    await select(page, "shape");
    await expandPropertyDetails(page);
    await page.getByRole("tab", { name: "デザイン", exact: true }).focus();
    await walk();
    const seen = [...rings].map(([ring, names]) => `${ring}: ${names.slice(0, 8).join(", ")}`);
    assert.equal(rings.size, 1, seen.join("\n"));
    const kinds = new Set([...rings.values()].flat().map((name) => name.split(":")[0]));
    const expected = [
      "button button",
      "button button tab",
      "button button radio",
      "input text",
      "input color",
      "input checkbox button false",
      "select",
      "summary",
    ];
    for (const kind of expected) assert.ok(kinds.has(kind), `the walk did not reach ${kind}: ${[...kinds].join(", ")}`);
  });

/** The transitions and animations that run now and take time. */
const moving = (page: Page) =>
  page.evaluate(() =>
    document
      .getAnimations()
      .filter((animation) => Number(animation.effect!.getComputedTiming().activeDuration) > 0)
      .map((animation) => ((animation.effect as KeyframeEffect).target as Element).className),
  );
for (const setting of ["the system", "VS Code"])
  test(`nothing moves when ${setting} asks for less motion`, async ({ page }) => {
    await open(page, "light");
    await panelToggle(page).click();
    expect(await moving(page), "the ground of a button fades when it goes off").not.toEqual([]);
    if (setting === "the system") await page.emulateMedia({ reducedMotion: "reduce" });
    else await page.evaluate(() => document.body.classList.add("vscode-reduce-motion"));
    await page.waitForTimeout(300);
    const still = async (action: string) => expect(await moving(page), action).toEqual([]);
    await panelToggle(page).click();
    await still("opening the panel");
    await openMenu(page, "表示");
    await still("opening a menu");
    await closeWithEscape(page);
    await page.evaluate(() => window.playground.notify({ text: "保存しました" }));
    await still("showing a notice");
    // A slide out of sight in the list comes into view at once, not by scrolling there.
    const list = page.locator(".pg-slides");
    const scrolled = () => list.evaluate((node) => node.scrollTop);
    await page.evaluate(() => window.playground.canvas.selectSlide(29));
    await frames(page);
    const at = await scrolled();
    assert.ok(at > 0, "the list scrolled");
    await page.waitForTimeout(200);
    assert.equal(await scrolled(), at);
    await still("scrolling the slide list");
  });

test("a narrow window keeps every control of the search inside its panel", async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 640 });
  await open(page, "light");
  await page.locator(".pg-canvas").focus();
  await page.keyboard.press("Control+h");
  const panel = (await page.locator(".pg-find").boundingBox())!;
  for (const control of await page.locator(".pg-find :is(button, input)").all()) {
    const box = (await control.boundingBox())!;
    assert.ok(box.x >= panel.x && box.x + box.width <= panel.x + panel.width, (await control.getAttribute("aria-label")) ?? "check box");
  }
});

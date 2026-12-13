// @vitest-environment happy-dom

import { officeExtension } from "@ptica/extension-office";
import { ExtensionRegistry } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createSlide, type ShapeElement } from "@ptica/extension-office/model";
import { createOfficeRenderers } from "@ptica/extension-office/renderer";
import { createSlideSdk } from "@ptica/sdk";
import { expect, it, vi } from "vitest";
import { officeUi } from "./office-ui.ts";
import { StandardEditor } from "./standard-editor.ts";

// Renders the full editor in happy-dom, where style updates take most of the time.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

it("ギャラリーで選ぶだけで図形を挿入し、Undo/Redoで戻せる", async () => {
  const root = document.createElement("div"),
    deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  document.body.append(root);
  const ui = new StandardEditor(root, {
    deck,
    sdk: createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }),
    uiExtensions: officeUi,
  });
  try {
    const menu = root.querySelector<HTMLDetailsElement>('details[data-command-menu="図形"]')!;
    expect([...menu.querySelectorAll("button")].map((button) => button.textContent)).toEqual(["SmartArtのベン図を挿入", "自由曲線を描く"]);
    expect(menu.querySelectorAll("[data-geometry]")).toHaveLength(0);
    menu.open = true;
    await vi.waitFor(() => expect(menu.querySelectorAll("button svg")).toHaveLength(188));
    const first = menu.querySelector(".pg-shape-gallery button");
    root.querySelector<HTMLButtonElement>('[data-geometry="rightArrow"]')!.click();
    expect(menu.open).toBe(false);
    expect((ui.canvas.editor.drawingDeck().slides[0]!.elements[0] as ShapeElement).geometry).toBe("rightArrow");
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(deck);
    ui.canvas.redo();
    expect(ui.canvas.editor.deck.slides[0]!.elements).toHaveLength(1);
    menu.querySelector("summary")!.click();
    await vi.waitFor(() => expect(menu.open).toBe(true));
    expect(menu.querySelectorAll("button svg")).toHaveLength(188);
    expect(menu.querySelector(".pg-shape-gallery button")).toBe(first);
  } finally {
    ui.dispose();
    root.remove();
  }
});

it.each(["ツールバー", "右クリック"])("%sから初めて開く図形一覧を生成する", (entry) => {
  const root = document.createElement("div");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  document.body.append(root);
  const ui = new StandardEditor(root, {
    deck,
    sdk: createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }),
    uiExtensions: officeUi,
  });
  try {
    const menu = root.querySelector<HTMLDetailsElement>('details[data-command-menu="図形"]')!;
    expect([...menu.querySelectorAll("button")].map((button) => button.textContent)).toEqual(["SmartArtのベン図を挿入", "自由曲線を描く"]);
    expect(menu.querySelectorAll("[data-geometry]")).toHaveLength(0);
    if (entry === "ツールバー") menu.querySelector("summary")!.click();
    else {
      root.querySelector(".pg-stage")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
      const item = [...root.querySelectorAll<HTMLElement>('[role="menuitem"]')].find((node) => node.textContent === "図形を挿入")!;
      item.click();
      expect(document.activeElement).toBe(menu.querySelector("input"));
    }
    expect(menu.open).toBe(true);
    expect(menu.querySelectorAll("button svg")).toHaveLength(188);
    const gallery = menu.querySelector<HTMLElement>(".pg-shape-gallery")!;
    expect(gallery.querySelectorAll("button")).toHaveLength(188);
    const search = gallery.querySelector("input")!;
    search.value = "rightArrow";
    search.dispatchEvent(new Event("input"));
    search.focus();
    search.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
    expect(document.activeElement).toBe(gallery.querySelector('[data-geometry="rightArrow"]'));
  } finally {
    ui.dispose();
    root.remove();
  }
});

it("既定のギャラリーで三角形を選び、確定・Undoを基本Editorで行う", async () => {
  const root = document.createElement("div"),
    deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  document.body.append(root);
  const ui = new StandardEditor(root, { deck });
  try {
    expect(ui.canvas.editor.drawingProfile).toBe("basic");
    const menu = root.querySelector<HTMLDetailsElement>('details[data-command-menu="図形"]')!;
    menu.open = true;
    await vi.waitFor(() => expect(menu.querySelector('[data-geometry="triangle"]')).not.toBeNull());
    expect(menu.querySelector('[data-geometry="rightArrow"]')).toBeNull();
    menu.querySelector<HTMLButtonElement>('[data-geometry="triangle"]')!.click();
    expect(ui.canvas.editor.deck.slides[0]?.elements[0]).toMatchObject({ geometry: "triangle" });
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(deck);
    menu.open = true;
    menu.querySelector<HTMLButtonElement>('[data-geometry="autoConnector"]')!.click();
    expect(ui.canvas.editor.deck.slides[0]?.elements[0]).toMatchObject({ geometry: "line", routing: "auto", connectorPath: { axis: "x" } });
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(deck);
  } finally {
    ui.dispose();
    root.remove();
  }
});

it("Office描画にホストの拡張を足してもグラフとSmartArtを使える", () => {
  const root = document.createElement("div");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const ui = new StandardEditor(root, {
    deck,
    uiExtensions: officeUi,
    sdk: createSlideSdk(
      { ...officeExtension, renderers: createOfficeRenderers() },
      {
        id: "example.test",
        model: new ExtensionRegistry({ groups: [{ id: "example.test", version: 1, validate: () => [] }] }),
      },
    ),
  });
  try {
    expect(ui.canvas.editor.extensions.groupDefinition("example.test")).toBeDefined();
    expect(root.querySelector<HTMLElement>('[data-command-menu="グラフ"]')?.hidden).toBe(false);
    expect(root.textContent).toContain("SmartArtのベン図を挿入");
  } finally {
    ui.dispose();
  }
});

it("Office向けUIを登録しない標準UIは、Office描画の文書でも基本の図形・表・文字だけを出す", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  const root = document.createElement("div"),
    deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  document.body.append(root);
  // モデルはOffice拡張を含んでも、画面にはUI拡張として登録したものだけが出る。
  const ui = new StandardEditor(root, { deck, sdk: createSlideSdk({ ...officeExtension, renderers: createOfficeRenderers() }) });
  try {
    const menu = root.querySelector<HTMLDetailsElement>('details[data-command-menu="図形"]')!;
    expect([...menu.querySelectorAll("button")]).toHaveLength(0);
    expect(root.querySelector('details[data-command-menu="グラフ"]')).toBeNull();
    menu.open = true;
    await vi.waitFor(() => expect(menu.querySelector('[data-geometry="ellipse"]')).not.toBeNull());
    expect(menu.querySelector('[data-geometry="star5"]')).toBeNull();
    menu.querySelector<HTMLButtonElement>('[data-geometry="ellipse"]')!.click();
    ui.canvas.tables.insert();
    ui.canvas.insertBasic("text");
    expect(ui.canvas.editor.deck.slides[0]!.elements.map((el) => el.type)).toEqual(["shape", "table", "shape"]);
    const shape = ui.canvas.editor.deck.slides[0]!.elements[0]!;
    ui.canvas.exitMode("text");
    ui.canvas.select([shape.id]);
    await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
    // 基本要素の書式パネルは組み込みの欄だけで動く。
    expect(root.querySelector('.pg-inspector [aria-label="塗りの種類"]')).not.toBeNull();
    expect(root.textContent).not.toContain("頂点を編集");
    ui.canvas.undo();
    ui.canvas.undo();
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(deck);
  } finally {
    ui.dispose();
    root.remove();
  }
});

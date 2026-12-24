// @vitest-environment happy-dom

import { ExtensionRegistry } from "@ptica/core/app-api";
import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import { addChart, chartFromTsv } from "@ptica/extension-chart";
import { createVennDiagram } from "@ptica/extension-smartart";
import { expect, it, vi } from "vitest";
import {
  createEmptyDeck,
  createFrame,
  createFreeform,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  type ShapeElement,
} from "./model.ts";
import { officeEditorExtension } from "./ui.ts";

it("inserts the shape picked in the gallery, and undoes and redoes it", async () => {
  const root = document.createElement("div"),
    deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  document.body.append(root);
  const ui = new StandardEditor(root, {
    deck,
    sdk: createEditorSdk(officeEditorExtension),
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

it.each(["ツールバー", "右クリック"])("builds the shape gallery the first time it opens from the %s", (entry) => {
  const root = document.createElement("div");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  document.body.append(root);
  const ui = new StandardEditor(root, {
    deck,
    sdk: createEditorSdk(officeEditorExtension),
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

it("offers charts and SmartArt when the host adds an extension to the Office bundle", () => {
  const root = document.createElement("div");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const ui = new StandardEditor(root, {
    deck,
    sdk: createEditorSdk(officeEditorExtension, {
      id: "example.test",
      model: new ExtensionRegistry({ groups: [{ id: "example.test", version: 1, validate: () => [] }] }),
    }),
  });
  try {
    expect(ui.canvas.editor.extensions.groupDefinition("example.test")).toBeDefined();
    expect(root.querySelector<HTMLElement>('[data-command-menu="グラフ"]')?.hidden).toBe(false);
    expect(root.textContent).toContain("SmartArtのベン図を挿入");
  } finally {
    ui.dispose();
  }
});

it("gives the controls of each format panel their own accessible names", async () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("shape", "roundRect", createFrame(0, 0, 2000000, 1000000)),
      createTextBox("text", createFrame(0, 1200000, 3000000, 800000), createTextBody([])),
      createTable("table", createFrame(3000000, 0, 3000000, 1000000), 2, 2),
      createFreeform(
        "free",
        [
          { x: 6000000, y: 3000000 },
          { x: 7000000, y: 3000000 },
          { x: 6500000, y: 4000000 },
        ],
        true,
      ),
    ]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  const ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeEditorExtension) });
  try {
    ui.canvas.insertElement(createVennDiagram("venn", createFrame(0, 2500000, 3000000, 3000000)), "venn");
    const tsv = "項目\t系列 A\tB\nA\t10\t1\nB\t20\t2";
    const chart = chartFromTsv(tsv, "bar", "グラフ");
    ui.canvas.editStructure(() => addChart(ui.canvas.editor.deck, "s", "chart", createFrame(6000000, 0, 3000000, 2000000), chart), {
      label: "グラフを挿入",
    });
    // A name says which control it is, together with the name of the group around it: なし of the bullets and なし of the lines.
    const repeated = () => {
      const names = [...root.querySelectorAll(".pg-properties [aria-label]")]
        .filter((node) => node.matches("input, select, textarea, button, [role]"))
        .map((node) => {
          const group = node.parentElement!.closest(":is([role=group], [role=radiogroup], [role=toolbar], [role=listbox])[aria-label]");
          return [group, node].map((named) => named?.getAttribute("aria-label")).join(" ");
        });
      return names.filter((name, i) => names.indexOf(name) !== i);
    };
    const selections = [[], ["shape"], ["text"], ["table"], ["free"], ["venn"], ["chart"], ["shape", "text"]];
    for (const ids of selections) {
      ui.canvas.select(ids);
      expect(repeated(), ids.join(",") || "slide").toEqual([]);
    }
    ui.showScope("document");
    expect(repeated(), "document").toEqual([]);
  } finally {
    ui.dispose();
    root.remove();
  }
});

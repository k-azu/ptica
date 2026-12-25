// @vitest-environment happy-dom

import { ExtensionRegistry } from "@ptica/core/app-api";
import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import { addChart, chartFromTsv } from "@ptica/extension-chart";
import { createVennDiagram } from "@ptica/extension-smartart";
import { expect, it } from "vitest";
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

it("offers every shape, and undoes and redoes one that the person put on the slide", () => {
  const root = document.createElement("div"),
    deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  document.body.append(root);
  const ui = new StandardEditor(root, {
    deck,
    sdk: createEditorSdk(officeEditorExtension),
  });
  try {
    root.querySelector<HTMLButtonElement>('.pg-toolbar [aria-label="図形を挿入"]')!.click();
    const popover = root.querySelector(".pg-shape-popover")!;
    expect(popover.querySelectorAll("[data-shape] svg")).toHaveLength(179);
    expect(popover.lastElementChild!.textContent).toBe("自由曲線を描く");
    popover.querySelector<HTMLButtonElement>('[data-shape="rightArrow"]')!.click();
    expect(root.querySelector(".pg-shape-popover")).toBeNull();
    root.querySelector(".pg-canvas")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    expect((ui.canvas.editor.drawingDeck().slides[0]!.elements[0] as ShapeElement).geometry).toBe("rightArrow");
    ui.canvas.undo();
    expect(ui.canvas.editor.deck).toEqual(deck);
    ui.canvas.redo();
    expect(ui.canvas.editor.deck.slides[0]!.elements).toHaveLength(1);
  } finally {
    ui.dispose();
    root.remove();
  }
});

it("opens the shape gallery from the menu of the slide, with the focus in its search", () => {
  const root = document.createElement("div");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  document.body.append(root);
  const ui = new StandardEditor(root, {
    deck,
    sdk: createEditorSdk(officeEditorExtension),
  });
  try {
    root.querySelector(".pg-stage")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
    [...root.querySelectorAll<HTMLElement>('[role="menuitem"]')].find((node) => node.textContent === "図形を挿入")!.click();
    expect(document.activeElement).toBe(root.querySelector(".pg-shape-popover input"));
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
    expect(root.querySelector<HTMLElement>('[aria-label="グラフを挿入"]')?.hidden).toBe(false);
    root.querySelector<HTMLElement>('.pg-toolbar [aria-label="そのほか"]')!.click();
    expect([...root.querySelectorAll('[role="menuitem"]')].map((item) => item.textContent)).toEqual(["SmartArt のベン図"]);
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

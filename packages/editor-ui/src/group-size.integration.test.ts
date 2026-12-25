// @vitest-environment happy-dom
import { contentFrame, locateElement } from "@ptica/core/engine";
import { createEmptyDeck, createFrame, createGroup, createShape, createSlide } from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { setField } from "../../../tests/fixtures/panel.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
const CM = 360000;
const box = (id: string, x: number, y: number) => createShape(id, "rect", createFrame(x * CM, y * CM, 2 * CM, 2 * CM));
function setup() {
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createGroup("group", [box("a", 2, 2), box("b", 8, 4)]),
      createGroup("outer", [box("c", 14, 2), createGroup("inner", [box("d", 18, 2), box("e", 20, 6)])], { rot: 90 * 60000 }),
      box("alone", 2, 12),
    ]),
  ];
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  const field = (label: string) => root.querySelector<HTMLInputElement>(`.pg-properties [aria-label="${label}"]`)!;
  const select = (...ids: string[]) => {
    ui.canvas.select(ids);
    ui.showSection("arrange");
  };
  return { field, select };
}
const size = (id: string) => {
  const { cx, cy } = contentFrame(locateElement(ui.canvas.editor.deck, id)!.element);
  return [Math.round((cx / CM) * 100) / 100, Math.round((cy / CM) * 100) / 100];
};

it("scales a group by its width or its height, and says that the ratio stays", async () => {
  const { field, select } = setup();
  select("group");
  expect(size("group")).toEqual([8, 4]);
  expect([field("横幅(cm)").disabled, field("高さ(cm)").disabled]).toEqual([false, false]);
  expect(field("縦横の比を保つ")).toMatchObject({ checked: true, disabled: true });
  expect(field("縦横の比を保つ").closest("label")!.title).toBe("グループの大きさは、いつも縦横の比を保ちます");
  await setField(field("横幅(cm)"), "12");
  expect([size("group"), size("a")]).toEqual([
    [12, 6],
    [3, 3],
  ]);
  expect(field("高さ(cm)").value).toBe("6.0");
  expect([field("位置X(cm)").value, field("位置Y(cm)").value]).toEqual(["2.0", "2.0"]);
  await setField(field("高さ(cm)"), "3");
  expect([size("group"), size("a")]).toEqual([
    [6, 3],
    [1.5, 1.5],
  ]);
  ui.canvas.undo();
  ui.canvas.undo();
  expect(size("group")).toEqual([8, 4]);
});

it("scales a group in a turned group by the size that the field shows", async () => {
  const { field, select } = setup();
  select("inner");
  expect([field("横幅(cm)").value, field("高さ(cm)").value]).toEqual(["4.0", "6.0"]);
  const place = [field("位置X(cm)").value, field("位置Y(cm)").value];
  await setField(field("横幅(cm)"), "2");
  expect([field("横幅(cm)").value, field("高さ(cm)").value]).toEqual(["2.0", "3.0"]);
  expect([field("位置X(cm)").value, field("位置Y(cm)").value]).toEqual(place);
  expect(size("inner")).toEqual([2, 3]);
});

it("keeps the ratio of all when a group is among the selected elements, and the choice of others", async () => {
  const { field, select } = setup();
  select("group", "alone");
  expect(field("縦横の比を保つ")).toMatchObject({ checked: true, disabled: true });
  await setField(field("横幅(cm)"), "4");
  expect([size("group"), size("alone")]).toEqual([
    [4, 2],
    [4, 4],
  ]);
  select("alone");
  expect(field("縦横の比を保つ")).toMatchObject({ checked: false, disabled: false });
});

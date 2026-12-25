// @vitest-environment happy-dom
import { connectorKind, moveBy } from "@ptica/core/engine";
import { connectorPathPoints, moveShapeAdjustment, shapeAdjustmentHandles } from "@ptica/extension-office/app-api";
import {
  addConnector,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  type Operation,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { afterEach, describe, expect, it } from "vitest";
import { nextFrame as frame } from "../../../tests/fixtures/panel.ts";
import { createEditorSdk } from "./editor-sdk.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
let root: HTMLElement;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});

const BACK = "自動の通り道に戻す";
const line = () => ui.canvas.editor.deck.slides[0]!.elements[2] as ShapeElement;
const run = async (operations: Operation[]) => {
  expect(ui.canvas.editor.transact({ operations }).ok).toBe(true);
  await frame();
};
const bend = () => connectorPathPoints(line())[1]!.x;
async function moveBend() {
  const [handle] = shapeAdjustmentHandles(line());
  await run(moveShapeAdjustment(line(), 0, { ...handle!, x: handle!.x + 400000 }));
}

/** The field of the route in the bubble or in the panel, and what it opens. */
function route(place: "bubble" | "panel") {
  const opener = () =>
    place === "bubble"
      ? root.querySelector<HTMLButtonElement>('.pg-bubble button[aria-label="経路"]')!
      : root.querySelector<HTMLButtonElement>('.pg-inspector [data-field-key="route"]')!;
  const popover = () => root.querySelector<HTMLElement>(place === "bubble" ? ".pg-bubble-popover" : ".pg-fields-popover")!;
  const back = () => [...popover().querySelectorAll("button")].find((node) => node.textContent === BACK)!;
  return {
    opener,
    popover,
    back,
    chosen: () => popover().querySelector('[aria-selected="true"]')!.textContent,
    async choose(name: string) {
      popover().querySelector<HTMLElement>(`[role="option"][aria-label="${name}"]`)!.click();
      await frame();
    },
  };
}

describe.each(["bubble", "panel"] as const)("the route of a line in the %s", (place) => {
  const setup = async () => {
    const deck = createEmptyDeck();
    deck.slides = [
      createSlide("s", [
        createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
        createShape("b", "rect", createFrame(3000000, 2000000, 1000000, 1000000)),
      ]),
    ];
    root = document.createElement("div");
    document.body.append(root);
    ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeEditorExtension) });
    await run(addConnector(deck, "c", "a", "b"));
    ui.canvas.select(["c"]);
    await frame();
    const field = route(place);
    field.opener().click();
    return field;
  };

  it("offers straight, elbow and curve for every connector, with a picture of each", async () => {
    const field = await setup();
    const names = () => [...field.popover().querySelectorAll('[role="option"]')].map((node) => node.textContent);
    expect(names()).toEqual(["直線", "折れ線", "曲線"]);
    const pictures = [...field.popover().querySelectorAll('[role="option"] .pg-line-picture path')].map((node) => node.getAttribute("d")!);
    expect(pictures.map((d) => d.replace(/[^MLC]/g, ""))).toEqual(["ML", "MLLL", "MCC"]);
    for (const [name, kind] of [
      ["曲線", "curved"],
      ["折れ線", "elbow"],
      ["直線", "straight"],
    ] as const) {
      await field.choose(name);
      expect([field.chosen(), connectorKind(line())]).toEqual([name, kind]);
      expect(field.opener().textContent).toContain(name);
    }
    // One that another program made keeps its bends when it changes.
    for (const geometry of ["straightConnector1", "bentConnector4", "curvedConnector5"] as const) {
      await run([{ type: "setElementProps", elementId: "c", props: { geometry, routing: null } }]);
      expect(names()).toHaveLength(3);
      const corners = connectorPathPoints(line());
      await field.choose(geometry.startsWith("curved") ? "折れ線" : "曲線");
      if (geometry !== "straightConnector1") expect(connectorPathPoints(line())).toEqual(corners);
    }
  });

  it.each(["折れ線", "曲線"])(
    "keeps the bend that a person moved on a line that is %s, until the command puts the route back",
    async (kind) => {
      const field = await setup();
      await field.choose(kind);
      expect(bend()).toBe(2000000);
      expect(field.back().disabled).toBe(true);
      expect(field.back().title).toBe(`${BACK}（すでに自動の通り道です）`);
      await moveBend();
      await run(moveBy(ui.canvas.editor.deck, ["b"], 600000, 0));
      expect(bend()).toBe(2400000);
      // The other kind takes the bend over, and gives it back.
      for (const name of [kind === "曲線" ? "折れ線" : "曲線", kind]) {
        await field.choose(name);
        expect([field.chosen(), bend()]).toEqual([name, 2400000]);
      }
      expect(field.back().disabled).toBe(false);

      field.back().focus();
      field.back().click();
      await frame();
      expect(bend()).toBe(2300000);
      expect(field.back().disabled).toBe(true);
      // The command has nothing left to do, and the keys go on with the list.
      expect(document.activeElement).toBe(field.popover().querySelector('[role="listbox"]'));
      ui.canvas.undo();
      await frame();
      expect(bend()).toBe(2400000);
    },
  );

  it("says why a straight line has no route to put back", async () => {
    const field = await setup();
    expect(field.chosen()).toBe("直線");
    expect([field.back().disabled, field.back().title]).toEqual([true, `${BACK}（直線には曲がりがありません）`]);
  });
});

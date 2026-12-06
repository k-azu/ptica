import { createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/extension-office/model";
import { DocumentSession } from "@ptica/host-tools";
import { expect, it } from "vitest";
import { playgroundExtensions } from "../apps/playground/src/extensions.ts";
import { documentSdk } from "../apps/vscode/src/extensions.ts";

it("両ホストでOfficeの図形と塗りのコマンドを使うと解決済みの描画が一致する", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("a", "rect", createFrame(0, 0, 1000000, 1000000))]));
  const playground = playgroundExtensions();
  const session = new DocumentSession(documentSdk(), deck, async () => true);
  const fill = {
    kind: "gradient",
    angle: 0,
    scaled: false,
    path: { kind: "rect", focus: { left: 25000, top: 50000, right: 75000, bottom: 50000 } },
    stops: [
      { position: 0, color: { kind: "rgb", value: "FFFFFF" } },
      { position: 100000, color: { kind: "rgb", value: "112233" } },
    ],
  };
  for (const editor of [playground.sdk.createEditor(playground.sdk.storeDocument(deck)), session.editor]) {
    const operations = editor.command("office.setGeometry", { elementId: "a", shape: { geometry: "rightArrow" } });
    expect(editor.transact({ operations }).ok).toBe(true);
    const paint = editor.command("office.setFill", { target: { elementId: "a" }, fill });
    expect(editor.transact({ operations: paint }).ok).toBe(true);
    expect(editor.drawingDeck().slides[0]!.elements[0]).toMatchObject({ geometry: "rightArrow", fill });
  }
});

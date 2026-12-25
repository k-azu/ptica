import { type ConnectorKind, setConnectorKind } from "@ptica/core/engine";
import { officeExtension } from "@ptica/extension-office";
import { createEmptyDeck, createFrame, createShape, createSlide, type Deck, type ShapeElement } from "@ptica/extension-office/model";
import { createSlideSdk } from "@ptica/sdk";
import { expect, it } from "vitest";
import { DocumentSession } from "./session.ts";

// VS Code hands back the whole document after its own undo and redo.
it.each(["elbow", "straight"] as const)(
  "takes back a curve bent by hand that became %s, and does it again",
  async (kind: ConnectorKind) => {
    const deck = createEmptyDeck();
    const connectorPath = {
      width: 3000000,
      height: 2000000,
      axis: "x" as const,
      points: [
        { x: 0, y: 0 },
        { x: 700000, y: 0 },
        { x: 700000, y: 2000000 },
        { x: 3000000, y: 2000000 },
      ],
    };
    deck.slides.push(createSlide("s", [createShape("c", "curvedConnector3", createFrame(0, 0, 3000000, 2000000), { connectorPath })]));
    let written: Deck = deck;
    const session = new DocumentSession(createSlideSdk(officeExtension), deck, async (next) => {
      written = next;
      return true;
    });
    const line = () => session.editor.deck.slides[0]!.elements[0] as ShapeElement;
    const curve = structuredClone(session.editor.deck);
    await session.apply(setConnectorKind(session.editor.deck, line(), kind), session.editor.version);
    const changed = structuredClone(written);
    for (const next of [curve, changed]) {
      session.ingest(structuredClone(next));
      expect(session.editor.deck).toEqual(next);
    }
  },
);

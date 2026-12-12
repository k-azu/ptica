import { Editor, ExtensionRegistry } from "@ptica/extension-office/app-api";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import { createEmptyDeck, createFrame, createSlide, type GroupElement, validateDeck } from "@ptica/extension-office/model";
import { exportPptx, importPptx } from "@ptica/extension-office/pptx";
import { createVennDiagram, insertSmartArtNode, readSmartArt, smartArtExtension, VENN_LAYOUT_ID } from "@ptica/extension-smartart";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";

// Exports and reimports a Venn diagram for each of one to seven items.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

it("新規のベン図を1〜7項目でネイティブ出力し、再読込後も項目を追加できる", { timeout: HEAVY_TEST_TIMEOUT }, () => {
  for (let count = 1; count <= 7; count++) {
    const deck = createEmptyDeck();
    const group = createVennDiagram(
      "venn",
      createFrame(1000000, 500000, 4000000, 4000000),
      Array.from({ length: count }, (_, i) => `項目${i + 1}\n本文`),
    );
    deck.slides.push(createSlide("s", [group]));
    expect(loadDocument(saveDocument(deck, {})).deck).toEqual(deck);
    const snapshot = structuredClone(deck),
      output = exportPptx(deck),
      files = unzipSync(output.data);
    expect(output.diagnostics).toEqual([]);
    expect(exportPptx(deck).data).toEqual(output.data);
    expect(deck).toEqual(snapshot);
    expect(strFromU8(files["ppt/slides/slide1.xml"]!)).toContain("<dgm:relIds");
    expect(strFromU8(files["ppt/diagrams/layout1.xml"]!)).toContain(VENN_LAYOUT_ID);
    const back = importPptx(output.data),
      imported = back.deck.slides[0]!.elements[0] as GroupElement;
    expect(back.diagnostics).toEqual([]);
    expect(validateDeck(back.deck)).toEqual([]);
    expect(readSmartArt(imported)!.nodes).toHaveLength(count);
    expect(readSmartArt(imported)!.layout).toEqual(readSmartArt(group)!.layout);
    expect(imported.children.map((el) => el.frame)).toEqual(group.children.map((el) => el.frame));
    if (count < 7) {
      const editor = new Editor(back.deck, { extensions: smartArtExtension.model });
      expect(editor.transact({ operations: insertSmartArtNode(editor.deck, imported.id, "new", count, "追加") }).ok).toBe(true);
      const again = importPptx(exportPptx(editor.deck).data);
      expect(again.diagnostics).toEqual([]);
      expect(readSmartArt(again.deck.slides[0]!.elements[0] as GroupElement)!.nodes).toHaveLength(count + 1);
    }
  }
});

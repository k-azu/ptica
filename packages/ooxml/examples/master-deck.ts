import {
  applyMasterLayout,
  createEmptyDeck,
  createFrame,
  createMasterLayout,
  createShape,
  createSlide,
  Editor,
  masterPlaceholder,
  setPlainText,
  upsertMasterLayout,
  upsertSlideMaster,
} from "@ptica/extension-office/model";

export function masterDeck() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"), createSlide("s2"));
  deck.pageNumbering = { enabled: true, start: 1 };
  const editor = new Editor(deck);
  const run = (operations: Parameters<Editor["transact"]>[0]["operations"]) => {
    const result = editor.transact({ operations });
    if (!result.ok) throw new Error(JSON.stringify(result));
  };
  run(
    upsertSlideMaster(editor.deck, {
      id: "m",
      name: "共通",
      background: deck.slides[0]!.background,
      elements: [
        createShape("logo", "ellipse", createFrame(100, 100, 100000, 100000)),
        masterPlaceholder("title", "title"),
        masterPlaceholder("number", "slideNumber", createFrame(100, 4000000, 100000, 100000)),
      ],
    }),
  );
  run(createMasterLayout(editor.deck, "m", "l", "タイトルと画像"));
  run(
    upsertMasterLayout(editor.deck, {
      ...editor.deck.masterLayouts![0]!,
      elements: [
        ...editor.deck.masterLayouts![0]!.elements,
        masterPlaceholder("picture", "picture", createFrame(100, 2000000, 2000000, 1000000)),
      ],
    }),
  );
  run(createMasterLayout(editor.deck, "m", "unused", "未使用のレイアウト"));
  run(applyMasterLayout(editor.deck, "s", "l"));
  run(applyMasterLayout(editor.deck, "s2", "l"));
  run(setPlainText(editor.deck, { elementId: editor.deck.slides[0]!.elements[0]!.id }, "タイトル本文"));
  run(
    upsertSlideMaster(editor.deck, { id: "empty", name: "レイアウトのないマスター", background: deck.slides[0]!.background, elements: [] }),
  );
  return editor.deck;
}

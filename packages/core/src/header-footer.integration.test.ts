import { describe, expect, it } from "vitest";
import {
  createEmptyDeck,
  createMasterLayout,
  createSlide,
  type Deck,
  dateFieldText,
  Editor,
  type HeaderFooter,
  headerFooterElement,
  type Operation,
  setHeaderFooter,
  setPlainText,
  setSlideHeaderFooter,
  validateDeck,
} from "./index.ts";

const settings = (footer: string, date = ""): HeaderFooter => ({
  footer: { enabled: !!footer, text: footer },
  date: { enabled: !!date, mode: "auto", text: date },
});

function editorWith(n = 2): Editor {
  const deck = createEmptyDeck();
  for (let i = 0; i < n; i++) deck.slides.push(createSlide(`s${i}`));
  return new Editor(deck);
}
const commit = (e: Editor, operations: Operation[]) => {
  const result = e.transact({ operations });
  if (!result.ok) throw new Error(result.errors.map((d) => d.message).join(" / "));
};
const texts = (deck: Deck, kind: "footer" | "date") =>
  deck.slides.map((s) =>
    headerFooterElement(s, kind)
      ?.text?.paragraphs[0]?.inlines.map((i) => (i.type === "text" ? i.text : ""))
      .join(""),
  );

describe("フッターと日付", () => {
  it("全スライドへ適用し、変更・無効化・Undoで戻せる", () => {
    const e = editorWith();
    const before = e.deck;
    commit(e, setHeaderFooter(e.deck, settings("社外秘", "2026/11/5")));
    expect(validateDeck(e.deck).filter((d) => d.severity === "error")).toEqual([]);
    expect(texts(e.deck, "footer")).toEqual(["社外秘", "社外秘"]);
    expect(headerFooterElement(e.deck.slides[0]!, "date")?.dateField).toEqual({ type: "datetime1" });
    commit(e, setHeaderFooter(e.deck, settings("部外秘", "2026/11/5")));
    expect(texts(e.deck, "footer")).toEqual(["部外秘", "部外秘"]);
    commit(e, setHeaderFooter(e.deck, settings("")));
    expect(e.deck.slides.every((s) => !headerFooterElement(s, "footer") && !headerFooterElement(s, "date"))).toBe(true);
    while (e.canUndo) e.undo();
    expect(e.deck).toEqual(before);
  });

  it("固定へ変えると自動の日付の指定を外す", () => {
    const e = editorWith(1);
    commit(e, setHeaderFooter(e.deck, settings("", "2026/11/5")));
    commit(e, setHeaderFooter(e.deck, { ...settings(""), date: { enabled: true, mode: "fixed", text: "第3四半期" } }));
    const slot = headerFooterElement(e.deck.slides[0]!, "date")!;
    expect(slot.dateField).toBeUndefined();
    expect(texts(e.deck, "date")).toEqual(["第3四半期"]);
  });

  it("追加したスライドに枠を足し、消した枠は他の編集で復活させない", () => {
    const e = editorWith(2);
    commit(e, setHeaderFooter(e.deck, settings("社外秘")));
    commit(e, setSlideHeaderFooter(e.deck, "s0", "footer", false));
    commit(e, [{ type: "insertSlide", index: 2, slide: createSlide("new") }]);
    expect(texts(e.deck, "footer")).toEqual([undefined, "社外秘", "社外秘"]);
    commit(e, setSlideHeaderFooter(e.deck, "s0", "footer", true));
    expect(texts(e.deck, "footer")).toEqual(["社外秘", "社外秘", "社外秘"]);
  });

  it("追加のUndoで導出した枠も一緒に消える", () => {
    const e = editorWith(1);
    commit(e, setHeaderFooter(e.deck, settings("社外秘")));
    const before = e.deck;
    commit(e, [{ type: "insertSlide", index: 1, slide: createSlide("new") }]);
    e.undo();
    expect(e.deck).toEqual(before);
  });

  it("rejects a valid edit of the text of an automatic date", () => {
    const e = editorWith(1);
    commit(e, setHeaderFooter(e.deck, settings("", "2026/11/5")));
    const id = headerFooterElement(e.deck.slides[0]!, "date")!.id;
    // A schema-valid edit, so that the result comes from the date guard and not from input validation.
    const result = e.transact({ operations: setPlainText(e.deck, id, "Changed") });
    expect(result.ok ? [] : result.errors.map((d) => d.code)).toEqual(["date-field-text"]);
  });

  it("レイアウトの枠の位置と書式を引き継ぎ、レイアウトを当てただけでは枠を足さない", async () => {
    const { masterPlaceholder, applyMasterLayout, createFrame, upsertSlideMaster } = await import("./index.ts");
    const e = editorWith(1);
    const master = {
      id: "m",
      name: "M",
      background: { kind: "none" as const },
      elements: [masterPlaceholder("m.footer", "footer", createFrame(100, 200, 3000, 400))],
    };
    commit(e, upsertSlideMaster(e.deck, master));
    commit(e, createMasterLayout(e.deck, "m", "l", "L"));
    commit(e, applyMasterLayout(e.deck, "s0", "l"));
    expect(headerFooterElement(e.deck.slides[0]!, "footer")).toBeUndefined();
    commit(e, setHeaderFooter(e.deck, settings("社外秘")));
    const slot = headerFooterElement(e.deck.slides[0]!, "footer")!;
    expect(slot.frame).toMatchObject({ x: 100, y: 200, cx: 3000, cy: 400 });
    expect(slot.placeholder?.sourceId).toBeTruthy();
  });

  it("日付の表示は言語で順序が変わり、計算できない種類は保存値に任せる", () => {
    const date = new Date(2026, 10, 5);
    expect(dateFieldText("datetime1", date, "ja-JP")).toBe("2026/11/5");
    expect(dateFieldText("datetime1", date, "en-US")).toBe("11/5/2026");
    expect(dateFieldText("datetime3", date, "ja-JP")).toBeUndefined();
  });
});

describe("非表示スライド", () => {
  it("設定と解除をUndo/Redoで往復できる", () => {
    const e = editorWith(1);
    const before = e.deck;
    commit(e, [{ type: "setSlideProps", slideId: "s0", props: { hidden: true } }]);
    expect(e.deck.slides[0]!.hidden).toBe(true);
    commit(e, [{ type: "setSlideProps", slideId: "s0", props: { hidden: null } }]);
    expect("hidden" in e.deck.slides[0]!).toBe(false);
    e.undo();
    e.undo();
    expect(e.deck).toEqual(before);
  });
});

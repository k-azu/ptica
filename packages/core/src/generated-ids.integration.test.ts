// 自動で足す枠（ページ番号・フッター・日付）のIDが、原本の要素や表の行・列と重ならないことを確かめる。
// 重なると意味の検査（duplicate-id）で変更全体が拒否される。
import { expect, it } from "vitest";
import { Editor } from "./editor.ts";
import { createEmptyDeck, createFrame, createShape, createSlide } from "./factory.ts";
import { setHeaderFooter } from "./header-footer.ts";
import { addStandardMaster } from "./masters.ts";
import { setPageNumbering } from "./page-numbering.ts";
import { createTable } from "./table.ts";

/** 原本に、自動の枠が使いそうなIDの図形を置いた文書。 */
function setup(ids: string[]) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", []));
  const editor = new Editor(deck);
  expect(editor.transact({ operations: addStandardMaster(editor.deck, "master") }).ok).toBe(true);
  const master = editor.deck.masters![0]!;
  const elements = [...master.elements, ...ids.map((id) => createShape(id, "rect", createFrame(0, 0, 10, 10)))];
  expect(editor.transact({ operations: [{ type: "setDeckProps", props: { masters: [{ ...master, elements }] } }] }).ok).toBe(true);
  return editor;
}

it("ページ番号の枠のIDは、原本の要素のIDを避ける", () => {
  const editor = setup(["s-page-number-0"]);
  const result = editor.transact({ operations: setPageNumbering(editor.deck, { enabled: true }) });
  expect(result.ok ? [] : result.errors.map((e) => e.code)).toEqual([]);
});

it("フッターと日付の枠のIDは、原本の要素のIDを避ける", () => {
  const editor = setup(["s-footer", "s-date"]);
  const result = editor.transact({
    operations: setHeaderFooter(editor.deck, {
      footer: { enabled: true, text: "社外秘" },
      date: { enabled: true, mode: "fixed", text: "2026" },
    }),
  });
  expect(result.ok ? [] : result.errors.map((e) => e.code)).toEqual([]);
});

it("ページ番号の枠のIDは、表の行・列のIDを避ける", () => {
  const deck = createEmptyDeck();
  const table = createTable("tbl", createFrame(0, 0, 2000, 2000), 1, 1);
  table.rows[0]!.id = "s-page-number-0";
  deck.slides.push(createSlide("s", [table]));
  const editor = new Editor(deck);
  const result = editor.transact({ operations: setPageNumbering(editor.deck, { enabled: true }) });
  expect(result.ok ? [] : result.errors.map((e) => e.code)).toEqual([]);
});

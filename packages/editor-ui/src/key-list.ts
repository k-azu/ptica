// The list of the keys that work now. Its keys come from the tables that the handlers match.
import { canvasKeys, findKeys, type KeyPress, KeyTable, keyLabel, placingKeys, shapingKeys, textKeys } from "@ptica/canvas";
import { compareSlideKeys } from "./changes/compare-slide.ts";
import { compareKeys } from "./changes/compare-view.ts";
import { iconButton } from "./icon-controls.ts";
import { presentationKeys } from "./presentation.ts";
import { slideListKeys } from "./slide-menu.ts";
import { wayBackKeys } from "./way-back.ts";
import { zoomKeys } from "./zoom-control.ts";

/** Keys that belong together, such as those of undo and redo, and what they do. */
export interface KeyListRow {
  readonly keys: readonly KeyPress[];
  /** On a Mac, a key that it names shows as the Mac names it. */
  readonly action: string;
  /** When the keys work, where the title of the group does not say it. */
  readonly when?: string;
}

/** A group of the key list. Groups with the same title show as one. */
export interface KeyListGroup {
  readonly title: string;
  readonly rows: readonly KeyListRow[];
}

export const editorKeys = new KeyTable({
  keyList: [{ key: "/", mod: true, shift: "any" }],
  bubble: [{ key: "F10", alt: true }],
  nextArea: [{ key: "F6" }],
  previousArea: [{ key: "F6", shift: true }],
  presentFromStart: [{ key: "F5" }],
  present: [{ key: "F5", shift: true }],
  presenter: [{ key: "F5", alt: true }],
});

const row = (keys: readonly KeyPress[], action: string, when?: string): KeyListRow => ({ keys, action, ...(when && { when }) });

const AREAS = row(
  editorKeys.presses("nextArea", "previousArea"),
  "ヘッダー → 一覧 → キャンバス → パネル → ステータスバーの順に移る。Shift で逆に",
);

export const EDITING_KEYS: readonly KeyListGroup[] = [
  {
    title: "文書",
    rows: [
      row(canvasKeys.presses("undo", "redo"), "元に戻す、やり直す"),
      row(canvasKeys.presses("find", "replace"), "検索、置換"),
      row(findKeys.presses("next", "previous"), "次、前を検索", "検索の窓"),
      row(findKeys.presses("close"), "検索を閉じる", "検索の窓"),
      row(editorKeys.presses("keyList"), "キーの一覧"),
    ],
  },
  {
    title: "挿入",
    rows: [
      row(canvasKeys.presses("insertText"), "テキスト", "何も選んでいないとき"),
      row(canvasKeys.presses("insertRectangle", "insertEllipse", "insertLine"), "四角形、楕円、直線", "何も選んでいないとき"),
      row(canvasKeys.presses("insertImage"), "画像", "何も選んでいないとき"),
      row(placingKeys.presses("middle"), "空いた所に置く", "置く所を選ぶとき"),
      row(placingKeys.presses("cancel"), "置かずにやめる", "置く所を選ぶとき"),
    ],
  },
  {
    title: "選んだもの",
    rows: [
      row(canvasKeys.presses("copy", "cut", "paste"), "コピー、切り取り、貼り付け"),
      row(canvasKeys.presses("duplicate"), "複製"),
      row(canvasKeys.presses("delete"), "削除"),
      row(canvasKeys.presses("nudge"), "1px 動かす。Shift で 10px"),
      row(canvasKeys.presses("orderForward", "orderBackward"), "前へ、後ろへ"),
      row(canvasKeys.presses("orderFront", "orderBack"), "いちばん前へ、いちばん後ろへ"),
      row(canvasKeys.presses("copyFormat", "pasteFormat"), "書式をコピー、貼り付け"),
      row(canvasKeys.presses("group"), "グループ化", "2つ以上"),
      row(canvasKeys.presses("ungroup"), "グループ解除", "グループ"),
      row(canvasKeys.presses("next", "previous"), "次、前のものを選ぶ"),
      row(canvasKeys.presses("edit"), "文字を編集する。打ち始めてもよい", "文字のあるもの"),
      row(canvasKeys.presses("edit"), "中のもの、最初のセルを選ぶ", "グループ、表"),
      row(canvasKeys.presses("edit"), "切り抜く、データを開く", "画像、グラフ"),
      row(canvasKeys.presses("adjustShape"), "形を変えるハンドルへ移る。矢印で動かす", "形を変えられる図形"),
      row(shapingKeys.presses("addPoint"), "迂回を足す", "折れ線のハンドル"),
      row(canvasKeys.presses("nudge"), "隣のセルを選ぶ。Shift で範囲を選ぶ", "表のセル"),
      row(canvasKeys.presses("next", "previous"), "次、前のセルを編集する。最後のセルでは行を足す", "表のセル"),
      row(shapingKeys.presses("finish"), "決めて終える", "切り抜き"),
      row(shapingKeys.presses("cancel"), "始める前に戻す", "切り抜き"),
      row(canvasKeys.presses("nudge"), "枠の中の画像を動かす", "切り抜き"),
      row(canvasKeys.presses("objectMenu"), "右クリックのメニュー"),
      row(editorKeys.presses("bubble"), "そばに出る操作へ移る。Esc で戻る"),
      row(canvasKeys.presses("selectAll"), "スライドのものをすべて選ぶ"),
      row(canvasKeys.presses("escape"), "1つ前に戻る。文字の編集、セル、表、選択なしの順"),
    ],
  },
  {
    title: "文字",
    rows: [
      row(textKeys.presses("bold", "italic", "underline"), "太字、斜体、下線", "文字のあるもの、編集中"),
      row(canvasKeys.presses("largerText", "smallerText"), "文字を大きく、小さく", "文字のあるもの、編集中"),
      row(textKeys.presses("indent", "outdent"), "行の先頭で、箇条書きの段を下げる、上げる", "編集中"),
      row(textKeys.presses("levelDown", "levelUp"), "箇条書きの段を下げる、上げる。表のセルでも同じ", "編集中"),
      row(textKeys.presses("link"), "リンク", "編集中"),
      row(textKeys.presses("pastePlain"), "書式なしで貼り付け", "編集中"),
      row(textKeys.presses("finish"), "編集を終える", "編集中"),
    ],
  },
  {
    title: "見え方",
    rows: [
      row(zoomKeys.presses("in", "out"), "拡大、縮小。選んでいるときは Ctrl を足す", "何も選んでいないとき"),
      row(
        zoomKeys.presses("fit", "actual", "selection"),
        "画面に合わせる、100%、選んだものに合わせる。選んでいるときは Ctrl を足す",
        "何も選んでいないとき",
      ),
      row(canvasKeys.presses("pan"), "押しながらドラッグで、見える場所を動かす", "文字のあるものを選んでいないとき"),
      row(canvasKeys.presses("previousSlide", "nextSlide"), "前、次のスライド"),
      AREAS,
    ],
  },
];

/** While a slide shows. */
export const SLIDE_LIST_KEYS: KeyListGroup = {
  title: "スライド一覧",
  rows: [
    row(slideListKeys.presses("select"), "前、次のスライド。Shift で範囲を選ぶ"),
    row(slideListKeys.presses("previous", "next"), "選んだスライドを前、後へ動かす。見出しではセクションを動かす"),
    row(slideListKeys.presses("toggle"), "Tab で移ったスライドを、選択に足す、外す"),
    row(slideListKeys.presses("add"), "スライドを追加"),
    row(canvasKeys.presses("copy", "cut", "paste"), "コピー、切り取り、貼り付け"),
    row(canvasKeys.presses("duplicate"), "複製"),
    row(canvasKeys.presses("delete"), "削除"),
    row(canvasKeys.presses("selectAll"), "すべてのスライドを選ぶ"),
    row(editorKeys.presses("bubble"), "貼り付け方の選択へ移る。Esc で戻る", "ほかの文書のスライドを貼り付けた後"),
    row(slideListKeys.presses("rename"), "セクション名を変更", "セクションの見出し"),
    row(canvasKeys.presses("objectMenu"), "右クリックのメニュー"),
  ],
};

/** While a master or a layout shows. */
export const DESIGN_LIST_KEYS: KeyListGroup = {
  title: "マスターとレイアウトの一覧",
  rows: [
    row(slideListKeys.presses("select"), "上、下のマスターかレイアウト"),
    row(slideListKeys.presses("previous", "next"), "レイアウトを上、下へ動かす"),
    row(slideListKeys.presses("rename"), "名前を変更"),
    row(canvasKeys.presses("duplicate"), "レイアウトを複製"),
    row(canvasKeys.presses("delete"), "削除"),
    row(canvasKeys.presses("objectMenu"), "右クリックのメニュー"),
    row(wayBackKeys.presses("leave"), "編集に戻る", "何も選んでいないとき"),
  ],
};

/** The keys that start a presentation. */
export const PRESENT_KEYS: KeyListGroup = {
  title: "発表",
  rows: [
    row(editorKeys.presses("presentFromStart", "present"), "最初から、このスライドから始める"),
    row(editorKeys.presses("presenter"), "発表者の画面で始める"),
  ],
};

/** The keys in a presentation. */
export const PRESENTATION_KEYS: KeyListGroup = {
  title: "発表",
  rows: [
    row(presentationKeys.presses("next"), "次のスライド"),
    row(presentationKeys.presses("previous"), "前のスライド"),
    row(presentationKeys.presses("first", "last"), "最初、最後のスライド"),
    row(presentationKeys.presses("digit", "go"), "番号を打って、そのスライドへ"),
    row(presentationKeys.presses("hidden"), "次にある非表示のスライドを開く"),
    row(presentationKeys.presses("control"), "次のリンク、ボタンへ移る。Enter で開く、押す"),
    row(presentationKeys.presses("black"), "画面を黒くする、戻す"),
    row(presentationKeys.presses("notesUp", "notesDown"), "ノートを送る", "発表者の画面"),
    row(presentationKeys.presses("end"), "発表を終える"),
  ],
};

/** While a comparison takes the place of the canvas, only these work. */
export const COMPARISON_KEYS: readonly KeyListGroup[] = [
  {
    title: "変更の比較",
    rows: [
      row(compareKeys.presses("outlines"), "変更箇所を囲む"),
      row(wayBackKeys.presses("leave"), "編集に戻る"),
      AREAS,
      row(editorKeys.presses("keyList"), "キーの一覧"),
    ],
  },
  {
    title: "大きく見ているとき",
    rows: [
      row(compareSlideKeys.presses("previous", "next"), "前、次のスライド"),
      row(compareSlideKeys.presses("side"), "変更前と変更後を切り替える"),
      row(compareSlideKeys.presses("pan"), "見える場所を動かす", "拡大しているとき"),
      row(zoomKeys.presses("in", "out"), "拡大、縮小"),
      row(zoomKeys.presses("fit", "actual"), "画面に合わせる、100%"),
      row(compareSlideKeys.presses("close"), "一覧に戻る"),
    ],
  },
];

export class KeyList {
  readonly #place: () => HTMLElement;
  readonly #groups: () => readonly KeyListGroup[];
  #dialog: HTMLDialogElement | undefined;

  /** place gives the element that holds the list, which must not lie behind another one. */
  constructor(place: () => HTMLElement, groups: () => readonly KeyListGroup[]) {
    this.#place = place;
    this.#groups = groups;
  }

  contains(node: Node): boolean {
    return this.#dialog?.contains(node) === true;
  }

  close(): void {
    // A dialog that left the page with what held it sends no event.
    this.#dialog?.remove();
    this.#dialog = undefined;
  }

  /** Opens the list, or closes it when it is open. */
  toggle(): void {
    if (this.#dialog) {
      this.#dialog.close();
      return;
    }
    const place = this.#place();
    const doc = place.ownerDocument;
    const { platform } = doc.defaultView!.navigator;
    const dialog = doc.createElement("dialog");
    dialog.className = "pg-key-list";
    const heading = doc.createElement("h2");
    heading.id = `pg-key-list-${crypto.randomUUID()}`;
    heading.textContent = "キーの一覧";
    dialog.setAttribute("aria-labelledby", heading.id);
    const close = iconButton(doc, "閉じる", "close", () => dialog.close(), { key: "Escape" });
    close.classList.add("pg-icon-button");
    const header = doc.createElement("header");
    header.append(heading, close);
    const body = doc.createElement("div");
    body.className = "pg-key-groups";
    // Takes the focus, so that the arrow keys scroll the list.
    body.tabIndex = 0;
    body.autofocus = true;
    const rows = new Map<string, KeyListRow[]>();
    for (const group of this.#groups()) rows.set(group.title, [...(rows.get(group.title) ?? []), ...group.rows]);
    for (const [title, own] of rows) body.append(section(doc, title, own, platform));
    dialog.append(header, body);
    dialog.addEventListener("close", () => {
      this.#dialog = undefined;
      dialog.remove();
    });
    this.#dialog = dialog;
    place.append(dialog);
    dialog.showModal();
  }
}

function section(doc: Document, title: string, rows: readonly KeyListRow[], platform: string): HTMLElement {
  const element = doc.createElement("section");
  const heading = doc.createElement("h3");
  heading.textContent = title;
  const list = doc.createElement("dl");
  for (const { keys, action, when } of rows) {
    const line = doc.createElement("div");
    const term = doc.createElement("dt");
    for (const key of keys) {
      const node = doc.createElement("kbd");
      node.textContent = keyLabel(key, platform);
      term.append(node, " ");
    }
    const text = doc.createElement("dd");
    text.textContent = action.replaceAll("Ctrl", keyLabel({ key: "", mod: true }, platform).replace(/\+$/, ""));
    if (when) {
      const note = doc.createElement("span");
      note.className = "pg-key-when";
      note.textContent = `（${when}）`;
      text.append(note);
    }
    line.append(term, text);
    list.append(line);
  }
  element.append(heading, list);
  return element;
}

// 描いたテキストの DOM の位置（ノードとオフセット）と、文書のテキストの位置（Core の平坦な位置）の対応。
// テキストの編集（選択範囲・カーソル）に使う。位置の数え方は Core と同じで、段落の区切りと改行を1と数える。
//
// 数えないもの: 箇条書きの記号（.cx-bullet）、段落末の高さ確保用の文字（[data-end]）、ぶら下げ用の空白（[data-hang]）。
//
// ぶら下げる句読点（[data-hang-mark]）は前進幅を 0 にしてあるので、その中にはカーソルを置かない。
// 置くと、カーソルが句読点の手前に描かれ、IME で入力した文字も前進幅が詰まって重なる。

const SKIP = ".cx-bullet, [data-end], [data-hang]";

type Unit = Text | HTMLBRElement;

/** 段落の中の、位置を数える単位（文字のテキストノードと改行）を順に返す。 */
function units(p: Element): Unit[] {
  const out: Unit[] = [];
  const walker = p.ownerDocument.createTreeWalker(p, 0x1 | 0x4 /* SHOW_ELEMENT | SHOW_TEXT */);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (node.nodeType === 3) {
      if (!node.parentElement?.closest(SKIP)) out.push(node as Text);
    } else if ((node as Element).tagName === "BR") out.push(node as HTMLBRElement);
  }
  return out;
}

const unitLength = (u: Unit) => (u.nodeType === 3 ? (u as Text).data.length : 1);

function paragraphs(textRoot: Element): Element[] {
  return [...textRoot.querySelectorAll(":scope > .cx-p")];
}

/** textRoot（renderTextBody が返す .cx-text）の中の DOM の位置を、テキストの位置にする。 */
export function textPositionFromDom(textRoot: Element, node: Node, offset: number): number {
  const ps = paragraphs(textRoot);
  const point = textRoot.ownerDocument.createRange();
  point.setStart(node, offset);
  let base = 0;
  for (const p of ps) {
    const list = units(p);
    const length = list.reduce((n, u) => n + unitLength(u), 0);
    // 段落の終わりが位置より前なら、段落全体を数えて次へ。
    if (point.comparePoint(p, p.childNodes.length) < 0 && !p.contains(node)) {
      base += length + 1;
      continue;
    }
    let count = 0;
    for (const u of list) {
      if (u === node) return base + count + Math.min(offset, unitLength(u));
      // 単位の終わりが位置より前（または同じ）なら、単位全体を数える。
      const end = u.nodeType === 3 ? (u as Text).data.length : 0;
      const container = u.nodeType === 3 ? u : u.parentNode!;
      const endOffset = u.nodeType === 3 ? end : [...container.childNodes].indexOf(u as ChildNode) + 1;
      if (point.comparePoint(container, endOffset) <= 0) count += unitLength(u);
      else break;
    }
    return base + count;
  }
  // 最後の段落より後ろ。
  return Math.max(base - 1, 0);
}

/**
 * テキストの位置を、DOM の位置にする。境目では前の単位の終わりを選ぶ（入力した文字が前の書式を引き継ぐのと同じ）。
 * ただし、ぶら下げる句読点や固定幅のタブの中は選ばない。
 */
/** DOM の位置が、カーソルを置いてはいけない場所（ぶら下げの句読点・空白、箇条書きの記号など）にあるか。 */
export function isAvoidedPosition(node: Node): boolean {
  const el = node.nodeType === 3 ? node.parentElement : (node as Element);
  return Boolean(el?.closest("[data-hang-mark], [data-hang], .cx-bullet, [data-tab]"));
}

export function domFromTextPosition(textRoot: Element, pos: number): { node: Node; offset: number } {
  const ps = paragraphs(textRoot);
  let rest = pos;
  for (const [i, p] of ps.entries()) {
    const list = units(p);
    const length = list.reduce((n, u) => n + unitLength(u), 0);
    if (rest > length && i < ps.length - 1) {
      rest -= length + 1;
      continue;
    }
    for (const u of list) {
      if (u.nodeType === 3) {
        const text = u as Text;
        const mark = text.parentElement?.closest("[data-hang-mark], [data-tab]");
        if (mark) {
          // 句読点の前は span の外に置く。後ろは次の単位の先頭に回す（なければ段落末）。
          if (rest === 0) return { node: mark.parentNode!, offset: [...mark.parentNode!.childNodes].indexOf(mark) };
        } else if (rest <= text.data.length) {
          return { node: text, offset: rest };
        }
        rest -= text.data.length;
      } else {
        if (rest === 0) return { node: u.parentNode!, offset: [...u.parentNode!.childNodes].indexOf(u as ChildNode) };
        rest -= 1;
      }
    }
    // 空の段落や改行の直後は、段落末の高さ確保用の文字の前に置く。
    const end = p.querySelector("[data-end]");
    const endText = end && [...end.childNodes].flatMap((c) => (c.nodeType === 3 ? [c] : [...c.childNodes])).find((c) => c.nodeType === 3);
    return endText ? { node: endText, offset: 0 } : { node: p, offset: p.childNodes.length };
  }
  return { node: textRoot, offset: textRoot.childNodes.length };
}

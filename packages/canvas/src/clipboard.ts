import { type Deck, type SlideElement, slideTheme, type TableElement, type TableRange, type Theme, tableToTsv } from "@ptica/core/app-api";
import { escapeHtml } from "@ptica/renderer/engine";
import { clipboardText, serializeClipboardHtml } from "@ptica/text-editor";

/** ホストは同じ項目の複数形式をまとめてシステムクリップボードへ渡す。 */
export type ClipboardContent = Readonly<Record<string, Blob | Promise<Blob>>>;
/** What another program gets of a copy. The HTML can carry the format of Ptica too. */
export interface ClipboardRepresentation {
  text: string;
  html: string;
}

export function tableClipboard(table: TableElement, theme: Theme, range?: TableRange, document?: string): ClipboardRepresentation {
  const r = range ?? { row: 0, column: 0, rowSpan: table.rows.length, columnSpan: table.columns.length };
  const rows: string[] = [];
  for (let row = r.row; row < r.row + r.rowSpan; row++) {
    rows.push(
      `<tr>${table.cells
        .filter((c) => c.row === row && c.column >= r.column && c.column < r.column + r.columnSpan)
        .map(
          (c) => `<td rowspan="${c.rowSpan}" colspan="${c.columnSpan}">${serializeClipboardHtml(c.text.paragraphs, theme, document)}</td>`,
        )
        .join("")}</tr>`,
    );
  }
  return { text: tableToTsv(table, r), html: `<table>${rows.join("")}</table>` };
}
export function elementsClipboard(elements: readonly SlideElement[], theme: Theme): ClipboardRepresentation {
  const parts = elements.map((el): ClipboardRepresentation => {
    if (el.type === "group") return elementsClipboard(el.children, theme);
    if (el.type === "table") return tableClipboard(el, theme);
    if (el.type === "shape" && el.text)
      return { text: clipboardText(el.text.paragraphs), html: serializeClipboardHtml(el.text.paragraphs, theme) };
    if (el.type === "custom" && Object.keys(el.textSlots ?? {}).length) {
      const bodies = Object.values(el.textSlots!);
      return {
        text: bodies.map((body) => clipboardText(body.paragraphs)).join("\n"),
        html: bodies.map((body) => serializeClipboardHtml(body.paragraphs, theme)).join(""),
      };
    }
    const text = el.description || el.name;
    return { text, html: `<p>${escapeHtml(text)}</p>` };
  });
  return { text: parts.map((p) => p.text).join("\n"), html: parts.map((p) => p.html).join("") };
}
export function slidesClipboard(deck: Deck, ids: string[]): ClipboardRepresentation {
  const parts = deck.slides.filter((s) => ids.includes(s.id)).map((s) => elementsClipboard(s.elements, slideTheme(deck, s)));
  return { text: parts.map((p) => p.text).join("\n\n"), html: parts.map((p) => `<section>${p.html}</section>`).join("") };
}

/** 標準HTMLだけを運ぶWebviewでも構造を復元できるよう、可視本文に内部形式を添える。 */
export function clipboardWithInternal(content: ClipboardRepresentation, internal: string): ClipboardRepresentation {
  return { text: content.text, html: `<div data-ptica-clipboard="${escapeHtml(internal)}">${content.html}</div>` };
}
export function setClipboardData(data: DataTransfer, mime: string, internal: string, content: ClipboardRepresentation): void {
  data.setData(mime, internal);
  data.setData("text/plain", content.text);
  data.setData("text/html", content.html);
}
export function readInternalClipboard(data: Pick<DataTransfer, "getData"> | null, mime: string, prefix: string): string {
  if (!data) return "";
  const direct = data.getData(mime),
    plain = data.getData("text/plain");
  if (direct.startsWith(prefix)) return direct;
  if (plain.startsWith(prefix)) return plain;
  const html = data.getData("text/html");
  // 内部形式はbase64だけ。巨大なHTMLをDOM化せず、既存デコーダの上限と検証を通す。
  if (html.length > 145 * 1024 * 1024) return "";
  const value = /<div\s+data-ptica-clipboard=["'](ptica-(?:elements|slides):[A-Za-z0-9+/=]+)["']/i.exec(html)?.[1] ?? "";
  return value.startsWith(prefix) ? value : "";
}
export function textClipboardContent(content: ClipboardRepresentation): ClipboardContent {
  return { "text/html": new Blob([content.html], { type: "text/html" }), "text/plain": new Blob([content.text], { type: "text/plain" }) };
}

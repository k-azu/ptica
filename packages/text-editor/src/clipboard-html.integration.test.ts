import { DEFAULT_THEME } from "@ptica/core/engine";
// @vitest-environment happy-dom
import { createParagraph, createTextRun, createTextStyle } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { clipboardText, parseClipboardHtml, serializeClipboardHtml } from "./clipboard-html.ts";

it.each(["none", "all", "small"] as const)("大文字指定%sをHTML経由でも文字列を変えずに保持する", (caps) => {
  const source = [createParagraph([createTextRun("Abc Straße", { caps })])];
  const parsed = parseClipboardHtml(document, serializeClipboardHtml(source, DEFAULT_THEME), createTextStyle({ caps: "all" }));
  expect(clipboardText(parsed)).toBe("Abc Straße");
  expect(parsed[0]!.inlines[0]!.style.caps).toBe(caps);
});

it("文字・改行・強調・色・リンク・リストをHTMLから取り込む", () => {
  const parsed = parseClipboardHtml(
    document,
    '<p style="text-align:center"><b>太字</b><span style="color:#123456;font-size:24pt">色</span><br><a href="https://example.com">リンク</a></p><ul><li>項目</li></ul>',
  );
  expect(clipboardText(parsed)).toBe("太字色\nリンク\n項目");
  expect(parsed[0]!.align).toBe("center");
  expect(parsed[0]!.inlines[0]!.style.bold).toBe(true);
  expect(parsed[0]!.inlines[1]!.style).toMatchObject({ size: 2400, color: { kind: "rgb", value: "123456" } });
  expect(parsed[0]!.inlines[3]!.style.link).toEqual({ url: "https://example.com" });
  expect(parsed[1]!.bullet).toMatchObject({ kind: "char", char: "•" });
});
it("スクリプト・非表示要素・画像・危険なリンクを文書へ持ち込まない", () => {
  const parsed = parseClipboardHtml(
    document,
    '<script>alert(1)</script><style>p{color:red}</style><iframe>隠し文字</iframe><div hidden>秘密</div><p style="display:none">非表示</p><img src="https://example.com/tracker"><a href="javascript:alert(1)" onclick="alert(1)">本文</a>',
  );
  expect(clipboardText(parsed)).toBe("本文");
  expect(parsed[0]!.inlines[0]!.style.link).toBeUndefined();
  expect(document.querySelector("img")).toBeNull();
});
it("外部向けHTMLでは文字をエスケープし、書式とテーマ色を往復できる", () => {
  const source = [createParagraph([createTextRun('<&"', { bold: true, italic: true, color: { kind: "theme", value: "accent1" } })])];
  const html = serializeClipboardHtml(source, DEFAULT_THEME);
  expect(html).toContain("&lt;&amp;&quot;");
  const parsed = parseClipboardHtml(document, html);
  expect(clipboardText(parsed)).toBe('<&"');
  expect(parsed[0]!.inlines[0]!.style).toMatchObject({
    bold: true,
    italic: true,
    color: { kind: "rgb", value: DEFAULT_THEME.colors.accent1 },
  });
});
it("大きすぎるHTMLを取り込まない", () => {
  expect(parseClipboardHtml(document, "x".repeat(4 * 1024 * 1024 + 1))).toEqual([]);
});

it("空段落と表の区切りを余計な改行なしで取り込む", () => {
  expect(clipboardText(parseClipboardHtml(document, "<p>A</p><p><br></p><p>B</p>"))).toBe("A\n\nB");
  expect(clipboardText(parseClipboardHtml(document, "<table><tr><td>A</td><td>B</td></tr><tr><td>C</td><td>D</td></tr></table>"))).toBe(
    "A\tB\nC\tD",
  );
});
it("番号の継続と別リストの振り直しを保つ", () => {
  const parsed = parseClipboardHtml(document, '<ol start="3"><li>A</li><li>B</li></ol><ol start="8"><li>C</li></ol>');
  expect(parsed.map((p) => p.bullet)).toMatchObject([
    { kind: "number", startAt: 3, restart: true },
    { kind: "number", startAt: 3, restart: false },
    { kind: "number", startAt: 8, restart: true },
  ]);
  const html = serializeClipboardHtml(parsed, DEFAULT_THEME);
  expect(html.match(/<ol start="\d+">/g)).toEqual(['<ol start="3">', '<ol start="4">', '<ol start="8">']);
});

import { resolvedTextBody } from "@ptica/core/engine";
import { type ChartElement, createChart, isChartElement } from "@ptica/extension-chart";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  type ShapeElement,
  validateDeck,
} from "@ptica/extension-office/model";
import { PptxImportError } from "@ptica/ooxml";
import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../../tests/fixtures/office-sdk.ts";
import { images, deck as sample } from "../../examples/sample-deck.ts";
import { imageHeader } from "./media.ts";
import { NS } from "./xml.ts";

async function modified(change: (parts: Record<string, string | Uint8Array>) => void) {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("slide", [
      createTextBox("text", createFrame(100, 200, 1000000, 2000000), createTextBody([createParagraph([createTextRun("本文")])])),
    ]),
  );
  const parts = Object.fromEntries((await exportPptxParts(deck)).data);
  change(parts);
  return zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
}
const text = (element: ReturnType<typeof importPptx>["deck"]["slides"][number]["elements"][number]) =>
  element.type === "shape"
    ? element.text?.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n")
    : undefined;

describe("編集用文書へのインポート", () => {
  it("本文・改行・位置・図形・共有画像を保持し、入力を変更しない", async () => {
    const bytes = (await exportPptx(sample, { resolveAsset: (a) => images[a.id]! })).data,
      copy = bytes.slice();
    const result = importPptx(bytes);
    expect(result.diagnostics).toEqual([]);
    expect(validateDeck(result.deck)).toEqual([]);
    expect(result.deck.slides.map((s) => s.elements.length)).toEqual([3, 10]);
    expect(result.deck.slides[0]!.elements.map(text)).toEqual(sample.slides[0]!.elements.map(text));
    expect(result.deck.slides[0]!.elements.map((e) => e.frame)).toEqual(sample.slides[0]!.elements.map((e) => e.frame));
    const shape = result.deck.slides[1]!.elements[4]!;
    expect(shape).toMatchObject({ geometry: "roundRect", frame: { rot: 900000, flipH: true } });
    expect(result.deck.assets).toHaveLength(1);
    expect(result.deck.assets[0]).toMatchObject({ uri: "asset:image-1", pixelWidth: 64, pixelHeight: 64 });
    expect(result.images["image-1"]).toEqual(images.gradient);
    expect(result.deck.slides[1]!.elements[8]).toMatchObject({ type: "image", assetId: "image-1", crop: { left: 25000 } });
    expect(result.deck.slides[1]!.elements[9]).toMatchObject({
      type: "group",
      frame: { rot: 21000000 },
      children: [{ type: "shape" }, { type: "shape" }],
    });
    expect(bytes).toEqual(copy);
    expect(importPptx(bytes)).toEqual(result);
  });
  it("idxでレイアウトを選び、typeでマスターを選んで位置と段落書式を解決する", async () => {
    const bytes = await modified((parts) => {
      parts["ppt/slides/slide1.xml"] =
        `<p:sld xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="タイトル"/><p:cNvSpPr/><p:nvPr><p:ph idx="7"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="0"/><a:t>継承した本文</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`;
      parts["ppt/slideLayouts/slideLayout1.xml"] =
        `<p:sldLayout xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph type="ctrTitle" idx="7"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="900000" y="800000"/><a:ext cx="7000000" cy="1000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle><a:lvl1pPr><a:defRPr b="1"/></a:lvl1pPr></a:lstStyle><a:p><a:r><a:t>この例文は取り込まない</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sldLayout>`;
      parts["ppt/slideMasters/slideMaster1.xml"] =
        `<p:sldMaster xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph type="title" idx="99"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr lIns="12345"/><a:lstStyle/></p:txBody></p:sp></p:spTree></p:cSld><p:txStyles><p:titleStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="4400"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle></p:txStyles></p:sldMaster>`;
    });
    const result = importPptx(bytes),
      el = result.deck.slides[0]!.elements[0]!;
    expect(result.deck.slides[0]!.elements).toHaveLength(1);
    expect(el).toMatchObject({
      role: "title",
      frame: { x: 900000, y: 800000, cx: 7000000, cy: 1000000 },
      text: {
        anchor: "middle",
        insets: { left: 12345 },
        paragraphs: [
          {
            align: "center",
            inlines: [
              {
                text: "継承した本文",
                style: {
                  size: 4400,
                  bold: false,
                  color: { kind: "theme", value: "accent1" },
                  fonts: { latin: { kind: "theme", value: "major" } },
                },
              },
            ],
          },
        ],
      },
    });
  });
  it("一部だけ指定した変形で、未指定の位置と回転をレイアウトから継承する", async () => {
    const result = importPptx(
      await modified((parts) => {
        parts["ppt/slides/slide1.xml"] =
          `<p:sld xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph idx="0"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm flipH="1"><a:ext cx="3000000" cy="4000000"/></a:xfrm></p:spPr></p:sp></p:spTree></p:cSld></p:sld>`;
        parts["ppt/slideLayouts/slideLayout1.xml"] =
          `<p:sldLayout xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph idx="0"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm rot="60000"><a:off x="100" y="200"/><a:ext cx="1000000" cy="2000000"/></a:xfrm></p:spPr></p:sp></p:spTree></p:cSld></p:sldLayout>`;
      }),
    );
    expect(result.deck.slides[0]!.elements[0]!.frame).toEqual({ ...createFrame(100, 200, 3000000, 4000000), rot: 60000, flipH: true });
  });
  it("明示なしの塗り・線を継承値で上書きせず、背景のテーマ参照を解決する", async () => {
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s", [createShape("e", "rect", createFrame(0, 0, 1000000, 1000000), { fill: { kind: "none" }, line: { kind: "none" } })]),
    );
    const result = importPptx((await exportPptx(deck)).data);
    expect(result.deck.slides[0]).toMatchObject({
      background: { kind: "solid", color: { kind: "theme", value: "lt1" } },
      elements: [{ fill: { kind: "none" }, line: { kind: "none" } }],
    });
  });
  it("保存済みの文字縮小率と元の書式を保持し、描画時に一度だけ反映する", async () => {
    const result = importPptx(
      await modified((parts) => {
        parts["ppt/slides/slide1.xml"] = (parts["ppt/slides/slide1.xml"] as string).replace(
          "</a:bodyPr>",
          '<a:normAutofit fontScale="50000"/></a:bodyPr>',
        );
      }),
    );
    expect(result.deck.slides[0]!.elements[0]).toMatchObject({
      text: { autofit: { kind: "shrinkText", fontScale: 50000 }, paragraphs: [{ inlines: [{ style: { size: 1800 } }] }] },
    });
    expect(resolvedTextBody((result.deck.slides[0]!.elements[0] as ShapeElement).text!).paragraphs[0]!.inlines[0]!.style.size).toBe(900);
  });
  it("元の行間と削減値を保持し、描画時に割合の行間だけから差し引く", async () => {
    const withAutofit = async (pPr: string) =>
      importPptx(
        await modified((parts) => {
          parts["ppt/slides/slide1.xml"] = (parts["ppt/slides/slide1.xml"] as string)
            .replace("</a:bodyPr>", '<a:normAutofit fontScale="92500" lnSpcReduction="20000"/></a:bodyPr>')
            .replace(/<a:p>(<a:pPr[^>]*\/>|<a:pPr[^>]*>.*?<\/a:pPr>)?/, `<a:p>${pPr}`);
        }),
      );
    const percent = await withAutofit('<a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr>');
    expect(percent.deck.slides[0]!.elements[0]).toMatchObject({
      text: {
        autofit: { kind: "shrinkText", fontScale: 92500, lineSpacingReduction: 20000 },
        paragraphs: [{ lineSpacing: { kind: "percent", value: 150000 }, inlines: [{ style: { size: 1800 } }] }],
      },
    });
    expect(resolvedTextBody((percent.deck.slides[0]!.elements[0] as ShapeElement).text!)).toMatchObject({
      paragraphs: [{ lineSpacing: { kind: "percent", value: 130000 }, inlines: [{ style: { size: 1700 } }] }],
    });
    expect(percent.diagnostics.map((d) => d.code)).not.toContain("approximated-autofit-spacing");
    const points = await withAutofit('<a:pPr><a:lnSpc><a:spcPts val="2400"/></a:lnSpc></a:pPr>');
    expect(points.deck.slides[0]!.elements[0]).toMatchObject({ text: { paragraphs: [{ lineSpacing: { kind: "points", value: 2400 } }] } });
    expect(points.diagnostics.map((d) => d.code)).not.toContain("approximated-autofit-spacing");
  });
  it("未対応要素は元の枠の代替表示と診断を返す", async () => {
    const result = importPptx(
      await modified((parts) => {
        parts["ppt/slides/slide1.xml"] = (parts["ppt/slides/slide1.xml"] as string)
          .replace("<p:sp>", "<p:graphicFrame>")
          .replace("</p:sp>", "</p:graphicFrame>");
      }),
    );
    expect(result.diagnostics).toMatchObject([{ code: "unsupported-element", action: "missing" }]);
    expect(result.deck.slides[0]!.elements[0]).toMatchObject({ frame: { x: 100, y: 200, cx: 1000000, cy: 2000000 } });
  });
  it("fails past the output element and character limits, and on a result that the document model rejects", async () => {
    const bytes = (await exportPptx(sample, { resolveAsset: (a) => images[a.id]! })).data;
    expect(() => importPptx(bytes, { limits: { elements: 1 } })).toThrow(/output elements/);
    expect(() => importPptx(bytes, { limits: { textCharacters: 1 } })).toThrow(/output characters/);
    const invalid = await modified((parts) => {
      parts["ppt/presentation.xml"] = (parts["ppt/presentation.xml"] as string).replace('cx="12192000"', 'cx="10"');
    });
    expect(() => importPptx(invalid)).toThrow(/does not satisfy the document model/);
  });
  it("取り込んだ文書をEditorで編集してUndo・Redoできる", async () => {
    const result = importPptx(await modified(() => {})),
      editor = new Editor(result.deck);
    const element = editor.deck.slides[0]!.elements[0]!;
    expect(
      editor.transact({
        operations: [
          { type: "replaceText", elementId: element.id, from: 0, to: 2, paragraphs: [createParagraph([createTextRun("編集済み")])] },
        ],
      }).ok,
    ).toBe(true);
    expect(text(editor.deck.slides[0]!.elements[0]!)).toBe("編集済み");
    expect(editor.undo()?.ok).toBe(true);
    expect(text(editor.deck.slides[0]!.elements[0]!)).toBe("本文");
    expect(editor.redo()?.ok).toBe(true);
    expect(text(editor.deck.slides[0]!.elements[0]!)).toBe("編集済み");
  });
});

it("reads PNG and JPEG dimensions without decoding and reports a malformed or oversized header", () => {
  const codes: string[] = [];
  const warn = (code: string) => void codes.push(code);
  expect(imageHeader(images.gradient!, warn)).toEqual({ mimeType: "image/png", pixelWidth: 64, pixelHeight: 64 });
  expect(imageHeader(new Uint8Array([255, 216, 255, 192, 0, 11, 8, 0, 12, 0, 34, 1, 1, 17, 0, 255, 217]), warn)).toEqual({
    mimeType: "image/jpeg",
    pixelWidth: 34,
    pixelHeight: 12,
  });
  expect(codes).toEqual([]);
  expect(imageHeader(new Uint8Array([255, 216, 255, 192, 0, 11, 8]), warn)).toBeUndefined();
  expect(imageHeader(new Uint8Array([0, 1, 2, 3]), warn)).toBeUndefined();
  const huge = images.gradient!.slice();
  new DataView(huge.buffer).setUint32(16, 1000001);
  expect(imageHeader(huge, warn)).toBeUndefined();
  expect(codes).toEqual(["invalid-media", "unsupported-media", "invalid-media"]);
});

describe("入力枠の継承の規則", () => {
  const P = `xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"`;
  const sp = (ph: string, body = "", xfrm = "") =>
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="枠"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr>${xfrm}</p:spPr>${body ? `<p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody>` : ""}</p:sp>`;
  const tree = (root: string, shapes: string, extra = "") =>
    `<p:${root} ${P}><p:cSld><p:spTree>${shapes}</p:spTree></p:cSld>${extra}</p:${root}>`;
  const xfrm = (x: number) => `<a:xfrm><a:off x="${x}" y="100"/><a:ext cx="2000000" cy="1000000"/></a:xfrm>`;
  // マスターの文字スタイルは、本文・タイトル・その他を別の大きさにして、どれを継承したかを見分ける。
  const txStyles = `<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="4400"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="2800"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1000"/></a:lvl1pPr></p:otherStyle></p:txStyles>`;
  const master = tree("sldMaster", sp('<p:ph type="title"/>', "", xfrm(111)) + sp('<p:ph type="body" idx="1"/>', "", xfrm(222)), txStyles);
  const run = "<a:p><a:r><a:t>本文</a:t></a:r></a:p>";
  const imported = async (slideShapes: string, layoutShapes = "") =>
    importPptx(
      await modified((parts) => {
        parts["ppt/slideMasters/slideMaster1.xml"] = master;
        parts["ppt/slideLayouts/slideLayout1.xml"] = tree("sldLayout", layoutShapes);
        parts["ppt/slides/slide1.xml"] = tree("sld", slideShapes);
      }),
    ).deck.slides[0]!.elements[0]!;
  const size = (el: Awaited<ReturnType<typeof imported>>) =>
    el.type === "shape" && el.text?.paragraphs[0]?.inlines[0]?.type === "text" ? el.text.paragraphs[0].inlines[0].style.size : undefined;

  it("同じレイアウト枠を使う複数の入力枠も本文と解決済みの書式を保持する", async () => {
    const bytes = await modified((parts) => {
      parts["ppt/slideMasters/slideMaster1.xml"] = master;
      parts["ppt/slideLayouts/slideLayout1.xml"] = tree("sldLayout", sp('<p:ph type="subTitle" idx="1"/>', "", xfrm(333)));
      parts["ppt/slides/slide1.xml"] = tree(
        "sld",
        sp('<p:ph type="subTitle" idx="1"/>', run) +
          sp('<p:ph type="subTitle" idx="1"/>', run.replace("本文", "二つ目"), xfrm(444)).replace('id="2"', 'id="3"'),
      );
    });
    const result = importPptx(bytes);
    expect(validateDeck(result.deck)).toEqual([]);
    const [first, second] = result.deck.slides[0]!.elements;
    expect(first!.placeholder!.sourceId).toBe(result.deck.masterLayouts![0]!.elements[0]!.id);
    expect(second!.placeholder).toEqual({ kind: "body" });
    expect([text(first!), text(second!)]).toEqual(["本文", "二つ目"]);
    expect([first!.frame.x, second!.frame.x, size(first!), size(second!)]).toEqual([333, 444, 2800, 2800]);
    expect(result.diagnostics).toContainEqual(
      expect.objectContaining({
        code: "unsupported-duplicate-placeholder",
        source: { part: "ppt/slides/slide1.xml", slideNumber: 1, elementId: second!.id },
      }),
    );
    const reimported = importPptx((await exportPptx(result.deck)).data);
    expect(reimported.deck.slides[0]!.elements.map(text)).toEqual(["本文", "二つ目"]);
  });

  it("副題と内容の入力枠は、マスターの本文の位置と bodyStyle を継承する", async () => {
    for (const type of ["subTitle", "pic", "tbl", "chart", "obj"]) {
      const el = await imported(sp(`<p:ph type="${type}" idx="9"/>`, run));
      expect([type, el.frame.x, size(el)]).toEqual([type, 222, 2800]);
    }
  });

  it("タイトルは titleStyle、テキストボックスは otherStyle を使う", async () => {
    expect(size(await imported(sp('<p:ph type="ctrTitle"/>', run)))).toBe(4400);
    const box = `<p:sp><p:nvSpPr><p:cNvPr id="3" name="文字"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(5)}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${run}</p:txBody></p:sp>`;
    expect(size(await imported(box))).toBe(1000);
  });

  it("idx が一致しない ctrTitle は、レイアウトの title を同じ枠として継承する", async () => {
    const el = await imported(sp('<p:ph type="ctrTitle" idx="4294967295"/>', run), sp('<p:ph type="title"/>', "", xfrm(333)));
    expect([el.frame.x, size(el)]).toEqual([333, 4400]);
  });

  it("idx が一致しない本文は、種類でレイアウトを選ばず、マスターの本文を継承する", async () => {
    const layout = sp('<p:ph type="body" idx="1"/>', "", xfrm(444)) + sp('<p:ph type="body" idx="2"/>', "", xfrm(555));
    const el = await imported(sp('<p:ph type="body" idx="7"/>', run), layout);
    expect([el.frame.x, size(el)]).toEqual([222, 2800]);
  });
});

describe("ページ番号のフィールド", () => {
  const P = `xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"`;
  const box = (body: string) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="3" name="文字"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="500000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${body}</a:p></p:txBody></p:sp>`;
  const mixed = '<a:r><a:t>ページ </a:t></a:r><a:fld id="{1}" type="slidenum"><a:t>99</a:t></a:fld>';

  it("文字と混在する番号は、保存値ではなく firstSlideNum から数えた位置を表示し、原本には焼き込まない", async () => {
    const result = importPptx(
      await modified((parts) => {
        parts["ppt/presentation.xml"] = parts["ppt/presentation.xml"]!.toString().replace(
          "<p:presentation ",
          '<p:presentation firstSlideNum="5" ',
        );
        parts["ppt/slides/slide1.xml"] = `<p:sld ${P}><p:cSld><p:spTree>${box(mixed)}</p:spTree></p:cSld></p:sld>`;
        parts["ppt/slideMasters/slideMaster1.xml"] = parts["ppt/slideMasters/slideMaster1.xml"]!.toString().replace(
          "</p:spTree>",
          `${box(mixed)}</p:spTree>`,
        );
      }),
    );
    expect(text(result.deck.slides[0]!.elements[0]!)).toBe("ページ 5");
    expect(result.deck.masters![0]!.elements.map(text)).toContain("ページ 99");
    expect(result.diagnostics.some((d) => d.code === "unsupported-field")).toBe(true);
  });

  it("番号以外のフィールドは保存済みの表示文字列を使う", async () => {
    const result = importPptx(
      await modified((parts) => {
        parts["ppt/slides/slide1.xml"] =
          `<p:sld ${P}><p:cSld><p:spTree>${box('<a:fld id="{2}" type="datetime1"><a:t>2026/11/04</a:t></a:fld>')}</p:spTree></p:cSld></p:sld>`;
      }),
    );
    expect(text(result.deck.slides[0]!.elements[0]!)).toBe("2026/11/04");
  });
});

describe("壊れた入力と決定性", () => {
  it("空・ZIPでない・途中で切れた入力は、理由を示す PptxImportError にする", async () => {
    const valid = (await exportPptx(sample, { resolveAsset: (a) => images[a.id]! })).data;
    for (const bytes of [new Uint8Array(), strToU8("これはPPTXではありません"), valid.slice(0, Math.floor(valid.length / 2))]) {
      let error: unknown;
      try {
        importPptx(bytes);
      } catch (e) {
        error = e;
      }
      expect(error).toBeInstanceOf(PptxImportError);
      expect((error as PptxImportError).message.length).toBeGreaterThan(0);
    }
  });

  it("同じ入力から同じ文書のJSONと、同じPPTXのバイト列を出す", async () => {
    const bytes = (await exportPptx(sample, { resolveAsset: (a) => images[a.id]! })).data;
    const first = importPptx(bytes),
      second = importPptx(bytes);
    expect(JSON.stringify(second.deck)).toBe(JSON.stringify(first.deck));
    expect(second.diagnostics).toEqual(first.diagnostics);
    const out = async (r: typeof first) => (await exportPptx(r.deck, { resolveAsset: (a) => r.images[a.id]! })).data;
    expect(await out(second)).toEqual(await out(first));
  });
});

describe("発表者ノート", () => {
  const P = `xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"`;
  const ph = (type: string, body: string) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="${type}"/><p:cNvSpPr/><p:nvPr><p:ph type="${type}"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp>`;

  it("書き出したノートを同じ文字で取り込む", async () => {
    const deck = createEmptyDeck();
    deck.slides.push({ ...createSlide("s"), notes: "一行目\n\t二行目\n\n四行目" });
    const result = importPptx((await exportPptx(deck)).data);
    expect(result.deck.slides[0]!.notes).toBe("一行目\n\t二行目\n\n四行目");
    expect(result.diagnostics.filter((d) => d.code.startsWith("notes"))).toEqual([]);
  });

  it("本文の枠だけを読み、改行・フィールドを文字にし、書式が失われることを診断する", async () => {
    const deck = createEmptyDeck();
    deck.slides.push({ ...createSlide("s"), notes: "仮" });
    const parts = Object.fromEntries((await exportPptxParts(deck)).data);
    parts["ppt/notesSlides/notesSlide1.xml"] =
      `<p:notes ${P}><p:cSld><p:spTree>${ph("sldNum", '<a:p><a:fld id="{1}" type="slidenum"><a:t>1</a:t></a:fld></a:p>')}${ph(
        "body",
        '<a:p><a:r><a:rPr lang="ja-JP" b="1"/><a:t>太字</a:t></a:r><a:br/><a:r><a:t>改行の後</a:t></a:r></a:p><a:p><a:fld id="{2}" type="datetime1"><a:t>2026/11/04</a:t></a:fld></a:p><a:p><a:endParaRPr lang="ja-JP"/></a:p>',
      )}</p:spTree></p:cSld></p:notes>`;
    const result = importPptx(
      zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))),
    );
    expect(result.deck.slides[0]!.notes).toBe("太字\n改行の後\n2026/11/04");
    expect(result.diagnostics.map((d) => d.code)).toContain("unsupported-notes-formatting");
  });
});

describe("グラフ", () => {
  const chartDeck = (kind: "bar" | "line" | "pie") => {
    const deck = createEmptyDeck();
    deck.slides.push(
      createSlide("s", [
        createChart("c", createFrame(0, 0, 4000000, 3000000), {
          kind,
          title: "売上",
          categories: ["一月", "二月", "三月"],
          series: [
            { name: "東", values: kind === "pie" ? [1, 2.5, 3] : [1, 2.5, -3], color: { kind: "rgb", value: "FF0000" } },
            ...(kind === "pie" ? [] : [{ name: "西", values: [4, 0, 6], color: { kind: "theme" as const, value: "accent2" as const } }]),
          ],
        }),
      ]),
    );
    return deck;
  };

  it.each(["bar", "line", "pie"] as const)("書き出した%sグラフを同じデータで取り込む", async (kind) => {
    const deck = chartDeck(kind);
    const result = importPptx((await exportPptx(deck)).data);
    const el = result.deck.slides[0]!.elements[0]!;
    expect(isChartElement(el)).toBe(true);
    expect(isChartElement(el) && el.data).toEqual((deck.slides[0]!.elements[0] as ChartElement).data);
    expect(result.diagnostics.filter((d) => d.code.includes("chart"))).toEqual([]);
  });

  const withChart = async (edit: (xml: string) => string) => {
    const parts = Object.fromEntries((await exportPptxParts(chartDeck("bar"))).data);
    const name = Object.keys(parts).find((k) => /charts\/chart\d+\.xml$/.test(k))!;
    parts[name] = edit(parts[name]!.toString());
    return importPptx(zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))));
  };

  it("横棒・3D・値のない点は近似して診断する", async () => {
    const result = await withChart((xml) =>
      xml
        .replace("<c:barChart>", "<c:bar3DChart>")
        .replace("</c:barChart>", "</c:bar3DChart>")
        .replace('<c:barDir val="col"/>', '<c:barDir val="bar"/>')
        .replace('<c:pt idx="1"><c:v>2.5</c:v></c:pt>', ""),
    );
    const el = result.deck.slides[0]!.elements[0]!;
    expect(isChartElement(el) && el.data.series[0]!.values).toEqual([1, 0, -3]);
    expect(result.diagnostics.map((d) => d.code)).toEqual(expect.arrayContaining(["unsupported-chart-kind", "unsupported-chart-value"]));
  });

  it("keeps the negative and the empty values of a pie, and one that has nothing to draw", async () => {
    const pie = async (values: string[]) =>
      await withChart((xml) =>
        xml
          .replace(/<c:barChart>[\s\S]*<\/c:barChart>/, (bar) =>
            bar
              .replace("<c:barChart>", "<c:pieChart>")
              .replace("</c:barChart>", "</c:pieChart>")
              .replace(/<c:ser><c:idx val="1"\/>[\s\S]*?<\/c:ser>/, "")
              .replace(
                /<c:numCache>[\s\S]*?<\/c:numCache>/,
                `<c:numCache><c:ptCount val="3"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join("")}</c:numCache>`,
              ),
          )
          .replace(/<c:catAx>[\s\S]*<\/c:valAx>/, ""),
      );
    for (const values of [
      ["1", "-2", "3"],
      ["0", "0", "0"],
    ]) {
      const el = (await pie(values)).deck.slides[0]!.elements[0]!;
      expect(isChartElement(el) && [el.data.kind, el.data.series[0]!.values]).toEqual(["pie", values.map(Number)]);
    }
  });

  it("leaves out a kind that cannot be combined, reads bubbles without sizes, and makes a radar without markers lines", async () => {
    const stock = await withChart((xml) => xml.replace("</c:barChart>", "</c:barChart><c:stockChart/>"));
    const bar = stock.deck.slides[0]!.elements[0]!;
    expect(isChartElement(bar) && bar.data.kind).toBe("bar");
    expect(stock.diagnostics.map((d) => d.code)).toContain("unsupported-chart-kind");
    const kind = async (name: string, edit: (group: string) => string = (g) => g) =>
      await withChart((xml) =>
        xml.replace(/<c:barChart>[\s\S]*<\/c:barChart>/, (group) =>
          edit(
            group
              .replace("<c:barChart>", `<c:${name}>`)
              .replace("</c:barChart>", `</c:${name}>`)
              .replace(/<c:barDir[^>]*\/>|<c:grouping[^>]*\/>|<c:gapWidth[^>]*\/>|<c:overlap[^>]*\/>|<c:invertIfNegative[^>]*\/>/g, ""),
          ),
        ),
      );
    const bubble = await kind("bubbleChart", (g) =>
      g
        .replace(/<c:cat>/g, "<c:xVal>")
        .replace(/<\/c:cat>/g, "</c:xVal>")
        .replace(/<c:val>/g, "<c:yVal>")
        .replace(/<\/c:val>/g, "</c:yVal>"),
    );
    const scatter = bubble.deck.slides[0]!.elements[0]!;
    expect(isChartElement(scatter) && [scatter.data.kind, scatter.data.categories]).toEqual(["bubble", ["一月", "二月", "三月"]]);
    expect(isChartElement(scatter) && scatter.data.xValues).toBeUndefined();
    expect(isChartElement(scatter) && scatter.data.series[0]!.bubbleSizes).toEqual([null, null, null]);
    expect(bubble.diagnostics.map((d) => d.code)).toContain("unsupported-bubble-chart");
    const radar = await kind("radarChart", (g) =>
      g
        .replace("<c:radarChart>", '<c:radarChart><c:radarStyle val="marker"/>')
        .replace(/<\/c:spPr>/g, '</c:spPr><c:marker><c:symbol val="none"/></c:marker>'),
    );
    const element = radar.deck.slides[0]!.elements[0]!;
    expect(isChartElement(element) && [element.data.kind, element.data.radarStyle]).toEqual(["radar", "standard"]);
  });

  it("Coreで表せないグラフは、元の枠に代替表示して診断する", async () => {
    const result = await withChart((xml) => xml.replace(/<c:barChart>[\s\S]*<\/c:barChart>/, "<c:radarChart/>"));
    expect(result.deck.slides[0]!.elements[0]).toMatchObject({ type: "shape" });
    expect(result.diagnostics.map((d) => d.code)).toContain("unsupported-chart");
  });
});

it.each(["1", "true", "0", "false", undefined])("本文の端の段落余白を取り込み・再出力で保持する（%s）", async (value) => {
  const input = await modified((parts) => {
    const key = "ppt/slides/slide1.xml";
    parts[key] = (parts[key] as string).replace("<a:bodyPr", value === undefined ? "<a:bodyPr" : `<a:bodyPr spcFirstLastPara="${value}"`);
  });
  const imported = importPptx(input);
  const expected = value === undefined ? undefined : value === "1" || value === "true";
  for (const deck of [imported.deck, importPptx((await exportPptx(imported.deck)).data).deck]) {
    const el = deck.slides[0]!.elements[0]!;
    if (el.type !== "shape") throw new Error("本文がありません");
    expect(el.text?.paragraphSpacingAtEdges).toBe(expected);
  }
});

it("画像外の余白を含むトリミングも原本の枠と割合を保持して再出力する", async () => {
  const parts = (await exportPptxParts(sample, { resolveAsset: (a) => images[a.id]! })).data;
  const path = "ppt/slides/slide2.xml";
  parts.set(path, (parts.get(path) as string).replace(/<a:srcRect[^>]*\/>/, '<a:srcRect t="-210" b="89621"/>'));
  const bytes = zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
  const imported = importPptx(bytes);
  const image = imported.deck.slides[1]!.elements[8]!;
  expect(image).toMatchObject({ crop: { left: 0, right: 0, top: -210, bottom: 89621 } });
  expect(imported.diagnostics).toEqual([]);
  const out = await exportPptx(imported.deck, { resolveAsset: (a) => imported.images[a.id]! });
  expect(importPptx(out.data).deck.slides[1]!.elements[8]).toMatchObject({ frame: image.frame, crop: { top: -210, bottom: 89621 } });
});

it.each([true, false])("欧文単語内の改行指定%sを取り込み・再出力で保持する", async (value) => {
  const bytes = await modified((parts) => {
    parts["ppt/slides/slide1.xml"] = (parts["ppt/slides/slide1.xml"] as string).replace("<a:pPr ", `<a:pPr latinLnBrk="${value ? 1 : 0}" `);
  });
  const imported = importPptx(bytes);
  const element = imported.deck.slides[0]!.elements[0]!;
  expect(element).toMatchObject({ text: { paragraphs: [{ latinLineBreak: value }] } });
  expect(importPptx((await exportPptx(imported.deck)).data).deck.slides[0]!.elements[0]).toMatchObject({
    text: { paragraphs: [{ latinLineBreak: value }] },
  });
});

it.each([
  ["t", "top"],
  ["ctr", "middle"],
  ["base", "baseline"],
  ["b", "bottom"],
])("keeps the vertical alignment %s of the text in a line through import and export", async (written, value) => {
  const bytes = await modified((parts) => {
    parts["ppt/slides/slide1.xml"] = (parts["ppt/slides/slide1.xml"] as string).replace("<a:pPr ", `<a:pPr fontAlgn="${written}" `);
  });
  const imported = importPptx(bytes);
  expect(imported.deck.slides[0]!.elements[0]!).toMatchObject({ text: { paragraphs: [{ fontAlign: value }] } });
  const exported = await exportPptxParts(imported.deck);
  expect(exported.data.get("ppt/slides/slide1.xml")).toContain(`fontAlgn="${written}"`);
  expect(importPptx((await exportPptx(imported.deck)).data).deck.slides[0]!.elements[0]).toMatchObject({
    text: { paragraphs: [{ fontAlign: value }] },
  });
});

it("reads an automatic vertical alignment of the text in a line as no setting", async () => {
  const bytes = await modified((parts) => {
    parts["ppt/slides/slide1.xml"] = (parts["ppt/slides/slide1.xml"] as string).replace("<a:pPr ", '<a:pPr fontAlgn="auto" ');
  });
  const element = importPptx(bytes).deck.slides[0]!.elements[0]!;
  expect(element.type === "shape" && element.text!.paragraphs[0]).not.toHaveProperty("fontAlign");
});

it("外側の影の色・ぼかし・方向・距離を編集可能な値で保持して再出力する", async () => {
  const bytes = await modified((parts) => {
    parts["ppt/slides/slide1.xml"] = (parts["ppt/slides/slide1.xml"] as string).replace(
      "</p:spPr>",
      '<a:effectLst><a:outerShdw blurRad="292100" dist="139700" dir="2700000" algn="tl" rotWithShape="0"><a:srgbClr val="333333"><a:alpha val="65000"/></a:srgbClr></a:outerShdw></a:effectLst></p:spPr>',
    );
  });
  const imported = importPptx(bytes);
  const shadow = {
    blurRadius: 292100,
    distance: 139700,
    angle: 2700000,
    rotateWithShape: false,
    color: { kind: "rgb", value: "333333", alpha: 65000 },
  };
  expect(imported.deck.slides[0]!.elements[0]).toMatchObject({ shadow });
  expect(imported.diagnostics).toEqual([]);
  const exported = await exportPptx(imported.deck);
  expect(importPptx(exported.data).deck.slides[0]!.elements[0]).toMatchObject({ shadow });
});

it.each([true, false, undefined])("文書の厳密な禁則設定%sを保持して再出力する", async (value) => {
  const bytes = await modified((parts) => {
    if (value !== undefined)
      parts["ppt/presentation.xml"] = (parts["ppt/presentation.xml"] as string).replace(
        "<p:presentation ",
        `<p:presentation strictFirstAndLastChars="${value ? 1 : 0}" `,
      );
  });
  const imported = importPptx(bytes);
  expect(imported.deck.strictFirstAndLastChars).toBe(value);
  expect(importPptx((await exportPptx(imported.deck)).data).deck.strictFirstAndLastChars).toBe(value);
});

it.each([undefined, 0, 1200, 1800])("カーニングの継承と未指定時の無効を保持する（%s）", async (value) => {
  const bytes = await modified((parts) => {
    for (const [key, data] of Object.entries(parts)) if (typeof data === "string") parts[key] = data.replace(/ kern="[^"]*"/g, "");
    if (value !== undefined)
      parts["ppt/slides/slide1.xml"] = (parts["ppt/slides/slide1.xml"] as string).replace("<a:rPr ", `<a:rPr kern="${value}" `);
  });
  const imported = importPptx(bytes);
  const check = (deck: typeof imported.deck) => {
    const el = deck.slides[0]!.elements[0]!;
    if (el.type !== "shape") throw new Error("本文がありません");
    expect(el.text!.paragraphs[0]!.inlines[0]!.style.kerning ?? 1200).toBe(value ?? 0);
  };
  check(imported.deck);
  check(importPptx((await exportPptx(imported.deck)).data).deck);
});

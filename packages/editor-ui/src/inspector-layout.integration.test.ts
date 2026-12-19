import { extendFontCatalog, standardFontCatalog } from "@ptica/core/engine";
// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
function setup() {
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createTextBox("a", createFrame(0, 0, 3000000, 600000), createTextBody([createParagraph([createTextRun("本文")])])),
      createTextBox("b", createFrame(0, 1000000, 3000000, 600000), createTextBody([createParagraph([createTextRun("別")])])),
      createShape("rect", "roundRect", createFrame(0, 2000000, 1000000, 1000000)),
      createShape("line", "line", createFrame(2000000, 2000000, 1000000, 0)),
    ]),
  ];
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  return root.querySelector<HTMLElement>(".pg-properties")!;
}
const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
const element = (id: string) => ui.canvas.editor.deck.slides[0]!.elements.find((el) => el.id === id) as ShapeElement;
/** その欄が閉じた詳細の中にあれば、詳細の名前を返す。 */
const detailsOf = (panel: HTMLElement, label: string) =>
  panel.querySelector(`[aria-label="${label}"]`)?.closest<HTMLElement>("details")?.dataset.details ?? null;
/** タブごとの節の見出し（詳細の中の見出しは除く）。 */
const headings = (panel: HTMLElement, tab: string) =>
  [...panel.querySelectorAll(`[data-inspector-tab="${tab}"] .pg-fields > h3`)]
    .filter((h) => !h.closest("details"))
    .map((h) => h.firstChild?.textContent);
const tabs = (panel: HTMLElement) => [...panel.querySelectorAll('[role="tab"]')].map((t) => t.textContent);
/**
 * Press the summary as a browser does. happy-dom opens or closes the details while the click bubbles, before the
 * listeners of the panel. A browser does it after the click, and after the microtasks that its listeners queued.
 */
async function toggle(details: HTMLDetailsElement) {
  const before = details.open;
  details.addEventListener("click", (event) => event.preventDefault(), { once: true });
  details.querySelector("summary")!.click();
  await Promise.resolve();
  details.open = !before;
}

it("文字を持つ図形は、普段の項目を見せ、細かい設定を節ごとの詳細に入れる", () => {
  const panel = setup();
  ui.canvas.select(["a"]);
  for (const label of ["日本語フォント", "欧文フォント", "文字サイズ(pt)", "文字色", "太字", "下線", "横揃え", "行間", "箇条書き"])
    expect(detailsOf(panel, label), label).toBeNull();
  expect(detailsOf(panel, "文字の方向")).toBeNull();
  expect(detailsOf(panel, "大文字・小型大文字")).toBe("文字の詳細");
  expect(detailsOf(panel, "上付き・下付き")).toBe("文字の詳細");
  expect(detailsOf(panel, "リンク(URL)")).toBe("文字の詳細");
  expect(detailsOf(panel, "段落前の間隔")).toBe("段落の間隔・インデント・タブ");
  expect(detailsOf(panel, "本文位置 (pt)")).toBe("段落の間隔・インデント・タブ");
  expect(detailsOf(panel, "既定のタブ間隔 (pt)")).toBe("段落の間隔・インデント・タブ");
  expect(detailsOf(panel, "上余白(pt)")).toBe("余白");
  // 線のないテキストボックスでは、線の節は見出しと追加のボタンだけにする。
  expect(detailsOf(panel, "線種")).toBeNull();
  expect(panel.querySelector('[aria-label="線を追加"]')).not.toBeNull();
  expect(detailsOf(panel, "テキストの自動調整")).toBeNull();
  // 書式は種類ごとのタブに分け、1つのタブを短くする。
  expect(tabs(panel)).toEqual(["スタイル", "テキスト", "配置"]);
  expect(headings(panel, "style")).toEqual(["塗り", "線"]);
  expect(headings(panel, "text")).toEqual(["文字", "箇条書き", "テキストボックス"]);
  expect(headings(panel, "arrange")).toEqual(["整列", "位置とサイズ", "重なりとグループ", "名前と代替テキスト"]);
  expect(panel.querySelectorAll("details:not([open])").length).toBeGreaterThan(0);
});

it("箇条書きの種類はアイコンで選び、階層の変更も同じ節で行う", async () => {
  const panel = setup();
  ui.canvas.select(["a"]);
  const bullets = [...panel.querySelectorAll<HTMLElement>(".pg-fields")].find((s) => s.querySelector("h3")?.textContent === "箇条書き")!;
  bullets.querySelector<HTMLButtonElement>('[role="radio"][aria-label="番号の箇条書き"]')!.click();
  await frame();
  expect(element("a").text!.paragraphs[0]!.bullet.kind).toBe("number");
  const next = panel.querySelector<HTMLElement>('[aria-label="番号形式"]')!;
  expect(next.closest("details")).toBeNull();
  const indent = [...panel.querySelectorAll<HTMLElement>(".pg-fields")]
    .find((s) => s.querySelector("h3")?.textContent === "箇条書き")!
    .querySelector<HTMLButtonElement>('[aria-label="箇条書きの階層を下げる"]')!;
  indent.click();
  await frame();
  expect(element("a").text!.paragraphs[0]!.level).toBe(1);
});

it("下線のトグルは一重にし、二重の下線は詳細で選べる", async () => {
  const panel = setup();
  ui.canvas.select(["a"]);
  const toggle = panel.querySelector<HTMLInputElement>('[aria-label="下線"]')!;
  toggle.checked = true;
  toggle.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  expect(element("a").text!.paragraphs[0]!.inlines[0]).toMatchObject({ style: { underline: "single" } });
  const kind = panel.querySelector<HTMLSelectElement>('[aria-label="下線の種類"]')!;
  kind.value = "double";
  kind.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  expect(element("a").text!.paragraphs[0]!.inlines[0]).toMatchObject({ style: { underline: "double" } });
  expect(panel.querySelector<HTMLInputElement>('[aria-label="下線"]')!.checked).toBe(true);
});

it("keeps the details that the user opened open when another element is selected", async () => {
  const panel = setup();
  ui.canvas.select(["a"]);
  const open = (name: string) => panel.querySelector<HTMLDetailsElement>(`details[data-details="${name}"]`)!;
  await toggle(open("文字の詳細"));
  expect(open("文字の詳細").open).toBe(true);
  ui.canvas.select(["b"]);
  expect(open("文字の詳細").open).toBe(true);
  expect(open("余白").open).toBe(false);
  await toggle(open("文字の詳細"));
  ui.canvas.select(["a"]);
  expect(open("文字の詳細").open).toBe(false);
});

it("keeps the details that the user opened or closed when a field change redraws the panel", async () => {
  const panel = setup();
  ui.canvas.select(["a"]);
  const details = (name: string) => panel.querySelector<HTMLDetailsElement>(`details[data-details="${name}"]`)!;
  const bold = async () => {
    const field = panel.querySelector<HTMLInputElement>('[aria-label="太字"]')!;
    field.checked = !field.checked;
    field.dispatchEvent(new Event("change", { bubbles: true }));
    await frame();
    // The change redrew the panel, so the details are new elements.
    expect(panel.querySelector('[aria-label="太字"]')).not.toBe(field);
  };
  const opened = details("文字の詳細");
  await toggle(opened);
  await bold();
  expect(details("文字の詳細")).not.toBe(opened);
  expect(details("文字の詳細").open).toBe(true);
  expect(details("余白").open).toBe(false);
  await toggle(details("文字の詳細"));
  await bold();
  expect(details("文字の詳細").open).toBe(false);
});

it("線の図形では線種と矢印を常に見せ、図形の形状の数値は詳細に入れる", () => {
  const panel = setup();
  ui.canvas.select(["line"]);
  expect(detailsOf(panel, "線種")).toBeNull();
  expect(panel.querySelector('[aria-label="終点の矢印"]')!.closest("details")).toBeNull();
  ui.canvas.select(["rect"]);
  expect(detailsOf(panel, "角丸半径(短辺の%)")).toBe("数値で調整");
  expect(tabs(panel)).toEqual(["スタイル", "配置"]);
  expect(headings(panel, "style")).toEqual(["塗り", "線", "形状"]);
});

it("複数エディタのテーマ・本文・箇条書きで候補の制限を保ち、一覧の差し替えも混ぜない", async () => {
  const create = (family: string) => {
    const deck = createEmptyDeck();
    deck.theme.fonts = { major: { latin: family, eastAsian: family }, minor: { latin: family, eastAsian: family } };
    deck.slides = [
      createSlide("s", [
        createTextBox(
          "t",
          createFrame(0, 0, 3000000, 1000000),
          createTextBody([
            createParagraph([createTextRun("本文")], {
              bullet: { kind: "char", char: "•", font: { kind: "name", value: family }, size: 100000 },
            }),
          ]),
        ),
      ]),
    ];
    const root = document.createElement("div");
    document.body.append(root);
    const editor = new StandardEditor(root, {
      deck,
      fonts: { catalog: standardFontCatalog.filter((f) => f.family === family) },
    });
    return { root, editor };
  };
  const first = create("Arial");
  const second = create("Courier New");
  const fields = (root: HTMLElement) => [...root.querySelectorAll<HTMLSelectElement>("select[data-ptica-font]")];
  const expectChoices = async (root: HTMLElement, names: string[]) => {
    await vi.waitFor(() => {
      expect(fields(root).length).toBeGreaterThan(0);
      for (const field of fields(root)) {
        expect(field.getAttribute("aria-busy")).toBe("false");
        expect([...field.options].map((option) => option.value)).toEqual(names);
      }
    });
  };
  try {
    first.editor.showScope("document");
    second.editor.showScope("document");
    await expectChoices(first.root, ["Arial"]);
    await expectChoices(second.root, ["Courier New"]);
    expect(fields(first.root)).toHaveLength(4);
    first.editor.canvas.select(["t"]);
    second.editor.canvas.select(["t"]);
    first.editor.showInspectorTab("text");
    second.editor.showInspectorTab("text");
    await expectChoices(first.root, ["Arial"]);
    await expectChoices(second.root, ["Courier New"]);
    expect(first.root.querySelector('[aria-label="記号・番号の指定フォント"]')).not.toBeNull();
    // 端末から取得したフォントは、ホストが一覧に足して片方のエディタにだけ渡す。
    const catalog = standardFontCatalog.filter((f) => f.family === "Courier New");
    second.editor.setFonts({ catalog: extendFontCatalog(catalog, ["Arial", "Company Font"], { script: "latin", category: "sans" }) });
    await expectChoices(first.root, ["Arial"]);
    await expectChoices(second.root, ["Courier New", "Arial", "Company Font"]);
    expect([...fields(second.root)[0]!.options].some((option) => option.textContent?.includes("未対応"))).toBe(false);
    first.editor.showScope("document");
    await expectChoices(first.root, ["Arial"]);
  } finally {
    first.editor.dispose();
    second.editor.dispose();
  }
});

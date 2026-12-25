// @vitest-environment happy-dom
import { extendFontCatalog, standardFontCatalog } from "@ptica/core/engine";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { nextFrame as frame, openPopover, press, setField } from "../../../tests/fixtures/panel.ts";
import { StandardEditor } from "./standard-editor.ts";
import type { ViewStorage } from "./view-storage.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);
function setup(options: Partial<ConstructorParameters<typeof StandardEditor>[1]> = {}) {
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createTextBox("a", createFrame(0, 0, 3000000, 600000), text("本文")),
      createTextBox("b", createFrame(0, 1000000, 3000000, 600000), text("別")),
      createShape("rect", "roundRect", createFrame(0, 2000000, 1000000, 1000000)),
      createLine("line", { x: 2000000, y: 2000000 }, { x: 3000000, y: 2000000 }),
      createTable("table", createFrame(3500000, 0, 3000000, 1000000), 2, 2),
      createGroup("group", [
        createShape("c1", "rect", createFrame(4000000, 3000000, 500000, 500000), { text: text("計画") }),
        createShape("c2", "ellipse", createFrame(5000000, 3000000, 500000, 500000)),
      ]),
    ]),
  ];
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck, ...options });
  return root.querySelector<HTMLElement>(".pg-properties")!;
}
const element = (id: string) => ui.canvas.editor.deck.slides[0]!.elements.find((el) => el.id === id) as ShapeElement;
const sections = (panel: HTMLElement) => [...panel.querySelectorAll<HTMLElement>(".pg-section")];
const isOpen = (section: HTMLElement) => section.querySelector(".pg-section-head")!.getAttribute("aria-expanded") === "true";
/** The sections in their order, those that are open with a star. */
const outline = (panel: HTMLElement) =>
  sections(panel)
    .map((node) => `${isOpen(node) ? "*" : ""}${node.dataset.section}`)
    .join(" ");
const section = (panel: HTMLElement, id: string) => panel.querySelector<HTMLElement>(`[data-section="${id}"]`)!;
const head = (panel: HTMLElement, id: string) => section(panel, id).querySelector<HTMLButtonElement>(".pg-section-head")!;
const shownValue = (panel: HTMLElement, id: string) => section(panel, id).querySelector(".pg-section-value")?.textContent;
const foldOf = (panel: HTMLElement, label: string) =>
  panel.querySelector(`[aria-label="${label}"]`)!.closest<HTMLElement>("details")?.dataset.details;
/**
 * Press the summary as a browser does. happy-dom opens or closes the details while the click bubbles. A browser does it
 * after the click, and after the microtasks that its listeners queued.
 */
async function toggle(details: HTMLDetailsElement) {
  const before = details.open;
  details.addEventListener("click", (event) => event.preventDefault(), { once: true });
  details.querySelector("summary")!.click();
  await Promise.resolve();
  details.open = !before;
}

it("has the sections of what is selected in one column, the most used first and open, and 配置 and 代替テキスト last", async () => {
  const panel = setup();
  const shown = (ids: string[]) => {
    ui.canvas.select(ids);
    return outline(panel);
  };
  expect(shown(["a"])).toBe("*text *paragraph text-box fill line arrange description");
  expect(shown(["rect"])).toBe("*fill *line shape arrange description");
  ui.canvas.execute([{ type: "setElementProps", elementId: "rect", props: { text: text("文字") } }]);
  expect(shown(["rect"])).toBe("*fill *line shape *text paragraph text-box arrange description");
  expect(shown(["line"])).toBe("*line *line-ends *arrange description");
  expect(shown(["table"])).toBe("*table *cell *borders text paragraph rows-and-columns arrange description");
  expect(shown(["group"])).toBe("*children *arrange description");
  expect(shown(["a", "b"])).toBe("*fill *line *text paragraph text-box *arrange");
  expect(shown([])).toBe("*layout *background *visibility");
  ui.showScope("document");
  expect(outline(panel)).toBe("*theme-colors *theme-fonts *page-numbering *header-footer *masters");
  ui.canvas.select(["a"]);
  ui.canvas.startEditing("a");
  await vi.waitFor(() => expect(panel.querySelector('.pg-scope-bar [aria-current="page"]')!.textContent).toBe("文字"));
  expect(outline(panel)).toBe("*text *paragraph text-box fill line arrange description");
});

it("says beside each closed title the value that its fields show", async () => {
  const panel = setup();
  ui.canvas.select(["rect"]);
  await setField(panel.querySelector<HTMLInputElement>('[aria-label="角の丸み"]')!, "20");
  expect(["fill", "line", "shape", "arrange", "description"].map((id) => shownValue(panel, id))).toEqual([
    "アクセント 1",
    "なし",
    "角の丸み 20 %",
    "2.8 × 2.8 cm",
    "未入力",
  ]);
  await setField(panel.querySelector<HTMLTextAreaElement>('[aria-label="代替テキスト"]')!, "四角");
  await setField(panel.querySelector<HTMLInputElement>('[aria-label="横幅(cm)"]')!, "5");
  expect([shownValue(panel, "description"), shownValue(panel, "arrange")]).toEqual(["四角", "5.0 × 2.8 cm"]);
  ui.canvas.select(["group"]);
  expect(head(panel, "children").textContent).toBe("中身 2");
  expect([...section(panel, "children").querySelectorAll("li")].map((node) => node.textContent)).toEqual(["図形「計画」", "図形"]);
  section(panel, "children").querySelector<HTMLButtonElement>("li button")!.click();
  expect(ui.canvas.state.selection).toEqual(["c1"]);
  // The path leads back through the group.
  expect([...panel.querySelectorAll(".pg-scope")].map((node) => node.textContent)).toEqual(["文書", "スライド1", "グループ", "図形"]);
  panel.querySelectorAll<HTMLButtonElement>(".pg-scope")[2]!.click();
  expect(ui.canvas.state.selection).toEqual(["group"]);
});

it("has only the sections that apply to every selected element", () => {
  const panel = setup();
  const shown = (ids: string[]) => {
    ui.canvas.select(ids);
    return outline(panel);
  };
  expect(shown(["a", "line"])).toBe("*line *arrange");
  expect(shown(["a", "rect"])).toBe("*fill *line *arrange");
  expect(shown(["a", "group"])).toBe("*arrange");
  expect(shown(["a", "table"])).toBe("*text paragraph text-box *arrange");
});

it("has the direction of the text of several elements beside the title of 枠と文字, and changes it for all of them", async () => {
  const panel = setup();
  ui.canvas.select(["a"]);
  const direction = () => panel.querySelector<HTMLSelectElement>('[aria-label="文字の向き"]')!;
  await setField(direction(), "eaVert");
  ui.canvas.select(["a", "b"]);
  expect(shownValue(panel, "text-box")).toBe("混在");
  await setField(direction(), "vert270");
  expect(shownValue(panel, "text-box")).toBe("左へ90°");
  const elements = ui.canvas.editor.deck.slides[0]!.elements.filter(({ id }) => id === "a" || id === "b");
  expect(elements.map((element) => element.type === "shape" && element.text!.vertical)).toEqual(["vert270", "vert270"]);
});

it("remembers for each kind which sections the person left open", () => {
  const kept = new Map<string, string>();
  const viewStorage: ViewStorage = { getItem: (key) => kept.get(key) ?? null, setItem: (key, value) => void kept.set(key, value) };
  const panel = setup({ viewStorage });
  ui.canvas.select(["a"]);
  head(panel, "arrange").click();
  head(panel, "paragraph").click();
  const chosen = "*text paragraph text-box fill line *arrange description";
  expect(outline(panel)).toBe(chosen);
  ui.canvas.select(["b"]);
  expect(outline(panel)).toBe(chosen);
  ui.canvas.select(["rect"]);
  expect(outline(panel)).toBe("*fill *line shape arrange description");
  ui.dispose();
  // The next editor starts with what the person chose.
  const next = setup({ viewStorage });
  ui.canvas.select(["a"]);
  expect(outline(next)).toBe(chosen);
});

it("keeps a section as the person left it where the page can store nothing", async () => {
  const fails = () => {
    throw new Error("No storage in this page");
  };
  const panel = setup({ viewStorage: { getItem: fails, setItem: fails } });
  ui.canvas.select(["rect"]);
  head(panel, "arrange").click();
  await setField(panel.querySelector<HTMLInputElement>('[aria-label="横幅(cm)"]')!, "5");
  expect(isOpen(section(panel, "arrange"))).toBe(true);
});

it("opens a section on request until something else is selected, and gives its first field the focus", () => {
  const panel = setup();
  ui.canvas.select(["rect"]);
  ui.showSection("arrange");
  expect(isOpen(section(panel, "arrange"))).toBe(true);
  expect(section(panel, "arrange").contains(document.activeElement)).toBe(true);
  ui.canvas.select(["a"]);
  ui.canvas.select(["rect"]);
  expect(isOpen(section(panel, "arrange"))).toBe(false);
});

it("has the settings that few need in folds, and none that nothing on the screen shows", () => {
  const panel = setup();
  ui.canvas.select(["a"]);
  for (const label of ["文字の大きさ(pt)", "文字の色", "太字", "下線", "揃え", "上下", "行間", "段落前の間隔", "箇条書き"])
    expect(foldOf(panel, label), label).toBeUndefined();
  for (const label of ["下線の種類", "上付き・下付き", "大文字", "文字の間隔(pt)", "リンク: なし", "日本語と欧文を分ける"])
    expect(foldOf(panel, label), label).toBe("文字の詳細");
  expect(foldOf(panel, "2行目からの位置(cm)")).toBe("字下げと Tab");
  for (const label of ["名前", "行間の削減(%)", "グループ化"]) expect(panel.querySelector(`[aria-label="${label}"]`), label).toBeNull();
  ui.canvas.select(["rect"]);
  // A closed outline draws no arrows.
  expect(section(panel, "line-ends")).toBeNull();
});

it("chooses the kind of a bullet by its icon, and its level beside it", async () => {
  const panel = setup();
  ui.canvas.select(["a"]);
  section(panel, "paragraph").querySelector<HTMLButtonElement>('[role="radio"][aria-label="番号"]')!.click();
  await frame();
  expect(element("a").text!.paragraphs[0]!.bullet.kind).toBe("number");
  section(panel, "paragraph").querySelector<HTMLButtonElement>('[aria-label="段を下げる"]')!.click();
  await frame();
  expect(element("a").text!.paragraphs[0]!.level).toBe(1);
});

it("turns on a single underline by the letter, and a double one in the fold", async () => {
  const panel = setup();
  ui.canvas.select(["a"]);
  await setField(panel.querySelector<HTMLInputElement>('[aria-label="下線"]')!, true);
  expect(element("a").text!.paragraphs[0]!.inlines[0]).toMatchObject({ style: { underline: "single" } });
  panel.querySelector<HTMLElement>('[aria-label="下線の種類"] [aria-label="二重"]')!.click();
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
  expect(open("字下げと Tab").open).toBe(false);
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
  expect(details("字下げと Tab").open).toBe(false);
  await toggle(details("文字の詳細"));
  await bold();
  expect(details("文字の詳細").open).toBe(false);
});

it("offers in each editor the fonts of its own host, also after one of them gets others", async () => {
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
    const theme = ["+major", "+minor"];
    await expectChoices(first.root, [...theme, "Arial"]);
    await expectChoices(second.root, [...theme, "Courier New"]);
    openPopover(first.root.querySelector<HTMLElement>('[aria-label="記号の種類・色・開始番号"]')!);
    const ofBullet = first.root.querySelector<HTMLSelectElement>('[aria-label="箇条書きのフォント"]')!;
    await vi.waitFor(() => expect([...ofBullet.options].map((option) => option.value)).toEqual(["", ...theme, "Arial"]));
    press(ofBullet, "Escape");
    // The fonts of the device go to the editor whose host adds them.
    const catalog = standardFontCatalog.filter((f) => f.family === "Courier New");
    second.editor.setFonts({ catalog: extendFontCatalog(catalog, ["Arial", "Company Font"], { script: "latin", category: "sans" }) });
    await expectChoices(first.root, [...theme, "Arial"]);
    await expectChoices(second.root, [...theme, "Courier New", "Arial", "Company Font"]);
    expect([...fields(second.root)[0]!.options].some((option) => option.title)).toBe(false);
    first.editor.showScope("document");
    await expectChoices(first.root, ["Arial"]);
  } finally {
    first.editor.dispose();
    second.editor.dispose();
  }
});

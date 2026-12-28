// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  type Deck,
  type Diagnostic,
} from "@ptica/extension-office/model";
import { ZipReader } from "@ptica/zip";
import { afterEach, expect, it, vi } from "vitest";
import type { FileTransfers } from "./document-file.ts";
import { type ExportedFile, exportLosses } from "./export-report.ts";
import { StandardEditor } from "./standard-editor.ts";

const box = (id: string) => createShape(id, "rect", createFrame(0, 0, 1000000, 1000000), { name: `箱 ${id}` });
function sample(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", [box("a")]), createSlide("s2", []), createSlide("s3", [createGroup("g", [box("b")])]));
  return deck;
}
const loss = (code: string, path: Diagnostic["path"], message = "") => ({ severity: "warning" as const, code, message, path });

const editors: StandardEditor[] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.dispose();
  document.body.replaceChildren();
});
function mount(files: FileTransfers) {
  const root = document.createElement("div");
  document.body.append(root);
  const ui = new StandardEditor(root, { deck: sample(), files: { owner: "application", ...files } });
  editors.push(ui);
  const menu = root.querySelector<HTMLElement>('[data-command-menu="書き出す"]')!;
  const item = (label: string) => [...menu.querySelectorAll("button")].find((button) => !button.hidden && button.textContent === label)!;
  return { ui, root, item, label: () => menu.querySelector("summary")!.textContent, items: () => [...menu.querySelectorAll("button")] };
}

it("shows how far an export is on its button, and takes no other until it ends", async () => {
  const download = vi.fn(async () => true);
  const { ui, item, items, label } = mount({ download });
  let finish!: () => void;
  vi.spyOn(ui.canvas.output, "exportPdf").mockImplementation(async (_width, onProgress) => {
    onProgress!(2, 3);
    await new Promise<void>((resolve) => (finish = resolve));
    return new Uint8Array([1]);
  });
  item("PDF　全スライド").click();
  expect(label()).toBe("書き出し中 2 / 3");
  expect(items().every((button) => button.disabled)).toBe(true);
  finish();
  await vi.waitFor(() => expect(label()).toBe("書き出す"));
  expect(items().some((button) => button.disabled)).toBe(false);
  expect(download).toHaveBeenCalledExactlyOnceWith(new Uint8Array([1]), "slides.pdf");
  expect(ui.notice).toEqual({ kind: "info", text: "PDF を書き出しました" });
});

it("says nothing about an export that the person canceled", async () => {
  const exportPptx = vi.fn(async () => undefined);
  const { ui, label, item } = mount({ exportPptx, download: async () => false });
  vi.spyOn(ui.canvas.output, "renderSlidePng").mockResolvedValue(new Uint8Array([1]));
  await ui.downloadPptx();
  item("PNG　このスライド").click();
  await vi.waitFor(() => expect(label()).toBe("書き出す"));
  expect(exportPptx).toHaveBeenCalledOnce();
  expect(ui.notice).toBeUndefined();
});

it("puts a picture of each slide in one archive, by the number of the slide", async () => {
  const download = vi.fn(async (_data: Uint8Array, _name: string) => true);
  const { ui, item } = mount({ download });
  const pictures = ["s1", "s3"].map((slideId, index) => ({ slideId, data: new Uint8Array([index]) }));
  vi.spyOn(ui.canvas.output, "renderSlidePngs").mockResolvedValue(pictures);
  item("PNG　全スライド").click();
  await vi.waitFor(() => expect(download).toHaveBeenCalledOnce());
  const [data, name] = download.mock.calls[0]!;
  expect(name).toBe("slides.zip");
  const archive = new ZipReader(data, {
    limits: { compressedBytes: 1000, expandedBytes: 1000, files: 10 },
    format: "archive",
    entryName: (entry) => entry,
    error: (_code, message) => new Error(message),
  });
  expect(archive.names()).toEqual(["slide-1.png", "slide-3.png"]);
  expect(archive.read("slide-3.png")).toEqual(new Uint8Array([1]));
});

it("says that hidden slides are left out, and takes them too when the person chooses so", async () => {
  const { ui, item, items } = mount({ download: async () => true });
  const pdf = vi.spyOn(ui.canvas.output, "exportPdf").mockResolvedValue(new Uint8Array([1]));
  const hide = (hidden: true | null, ...ids: string[]) =>
    ui.canvas.execute(
      ids.map((slideId) => ({ type: "setSlideProps", slideId, props: { hidden } })),
      "Hide",
    );
  const run = async (label: string) => {
    item(label).click();
    await vi.waitFor(() => expect(items().some((button) => button.disabled)).toBe(false));
    return pdf.mock.lastCall![2];
  };
  const choice = "非表示のスライドも含める";
  expect(item(choice)).toBeUndefined();
  hide(true, "s2");
  expect(item("PNG　非表示を除く2枚")).toBeDefined();
  expect(await run("PDF　非表示を除く2枚")).toEqual({ includeHidden: false });
  // The choice leaves the menu open for the export that follows.
  const menu = item(choice).closest("details")!;
  menu.open = true;
  item(choice).click();
  expect([menu.open, item(choice).getAttribute("aria-pressed")]).toEqual([true, "true"]);
  expect(await run("PDF　全スライド")).toEqual({ includeHidden: true });
  item(choice).click();
  hide(true, "s1", "s3");
  expect(item("PDF　非表示を除く0枚").disabled).toBe(true);
  hide(null, "s1", "s2", "s3");
  expect([item(choice), item("PDF　全スライド").disabled]).toEqual([undefined, false]);
});

it("lists what a PPTX could not reproduce, and goes to the slide of an item", async () => {
  const made: ExportedFile = {
    deck: sample(),
    diagnostics: [
      loss("custom-rasterized", ["slides", 2, "elements", 0, "children", 0]),
      loss("role-not-exported", ["slides", 0, "elements", 0, "role"]),
      loss("default-layout-not-exported", ["defaultMasterLayoutId"]),
    ],
  };
  const { ui, root } = mount({ exportPptx: async () => made });
  await ui.downloadPptx();
  expect(ui.notice).toEqual({ kind: "info", text: "PowerPoint を書き出しました。再現できなかったもの 3 件" });
  root.querySelector<HTMLButtonElement>(".pg-notice-action")!.click();
  const rows = [...root.querySelectorAll<HTMLElement>(".pg-export-loss")];
  expect(rows.map((row) => row.querySelector("strong")!.textContent)).toEqual([
    "スライド 3　図形「箱 b」",
    "スライド 1　図形「箱 a」",
    "文書",
  ]);
  rows[0]!.click();
  expect(ui.canvas.state).toMatchObject({ slideId: "s3", selection: ["g"] });
  // The list stays for the next item. What belongs to the whole document has no slide to go to.
  rows[1]!.click();
  expect(ui.canvas.state).toMatchObject({ slideId: "s1", selection: ["a"] });
  expect(rows[2]!.tagName).toBe("DIV");

  ui.canvas.execute([{ type: "deleteSlide", slideId: "s3" }], "Delete");
  rows[0]!.click();
  expect(ui.canvas.state.slideId).toBe("s1");
  expect(ui.notice?.text).toBe("このスライドは、書き出したあとに削除されました");

  rows[0]!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
  expect(root.querySelector(".pg-export-report")).toBeNull();
});

it("offers the formats of the application last, and says which one was made", async () => {
  const { ui, item, items } = mount({ exportOther: async () => ({ format: "KPI JSON" }) });
  expect(items().at(-1)!.textContent).toBe("ほかの形式…");
  item("ほかの形式…").click();
  await vi.waitFor(() => expect(ui.notice).toEqual({ kind: "info", text: "KPI JSON を書き出しました" }));
  expect(mount({}).item("ほかの形式…")).toBeUndefined();
});

it("makes one item of what an element loses several times, and shows the message of a code it does not know", () => {
  const deck = sample();
  const diagnostics = [
    loss("custom-rasterized", ["slides", 0, "elements", 0]),
    loss("custom-rasterized", ["slides", 0, "elements", 0, "text"]),
    loss("test-own-code", ["masters", 0, "elements", 5], "The host lost something."),
    { ...loss("font-not-bundled", ["slides", 1]), font: "Example Sans" },
  ];
  expect(exportLosses({ deck, diagnostics }, () => "図形")).toEqual([
    {
      place: "スライド 1　図形「箱 a」",
      text: "画像として書き出しました。PowerPoint では中身を編集できません",
      slideId: "s1",
      elementId: "a",
    },
    { place: "文書", text: "The host lost something." },
    { place: "スライド 2", text: "フォント「Example Sans」がない環境では、別のフォントで表示されます", slideId: "s2" },
  ]);
});

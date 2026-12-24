// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
} from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

// Renders the full editor in happy-dom, where style updates take most of the time.
// Each test draws several panels, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
  vi.restoreAllMocks();
});
function setup() {
  const deck = createEmptyDeck();
  const text = createTextBody([createParagraph([createTextRun("本文")])]);
  deck.slides = [
    createSlide("s", [
      createShape("shape", "roundRect", createFrame(0, 0, 2000000, 1000000), {
        text,
        fill: {
          kind: "gradient",
          angle: 0,
          scaled: false,
          stops: [0, 50000, 100000].map((position) => ({ position, color: { kind: "theme", value: "accent1" } })),
        },
      }),
      createTable("table", createFrame(0, 2000000, 3000000, 1000000), 2, 2),
    ]),
    createSlide("second"),
  ];
  deck.sections = [{ id: "section", name: "はじめに", slideIds: ["s", "second"] }];
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
  return root;
}
/** The words that a control shows, without what assistive technology skips. The style sheet hides the label of an icon button. */
function shownText(control: Element): string {
  if (control.matches(".pg-icon-button")) return "";
  const copy = control.cloneNode(true) as Element;
  for (const hidden of copy.querySelectorAll('[aria-hidden="true"], input, select')) hidden.remove();
  return copy.textContent ?? "";
}

it("names every control that shows only an icon, and says the name in its tooltip", { timeout: HEAVY_TEST_TIMEOUT }, () => {
  const root = setup();
  const seen = new Set<string>();
  for (const selection of [[], ["shape"], ["table"]]) {
    ui.canvas.select(selection);
    for (const control of root.querySelectorAll<HTMLElement>("button, summary, .pg-toggle")) {
      // A thumbnail shows its slide and a sample its color or line, which are no icons.
      if (control.closest(".cx-slide, .cx-handles, .pg-thumb") || /\p{Letter}/u.test(shownText(control))) continue;
      const name = (control.matches(".pg-toggle") ? control.querySelector("input")! : control).getAttribute("aria-label");
      expect(name, control.outerHTML).toBeTruthy();
      expect(control.title, control.outerHTML).toContain(name);
      seen.add(name!);
    }
  }
  expect(seen.size).toBeGreaterThan(40);
  for (const name of ["元に戻す", "太字", "左揃え", "行高を均等に", "分岐点を追加", "折りたたむ: はじめに", "拡大"])
    expect(seen).toContain(name);
});

it("adds the keys of a control to its tooltip, as the keyboard of the platform names them", { timeout: HEAVY_TEST_TIMEOUT }, () => {
  const tips = (platform: string) => {
    vi.spyOn(navigator, "platform", "get").mockReturnValue(platform);
    const root = setup();
    ui.canvas.select(["shape"]);
    const result = ['.pg-history [aria-label="元に戻す"]', '.pg-history [aria-label="やり直し"]'].map(
      (selector) => root.querySelector<HTMLElement>(selector)!.title,
    );
    result.push(root.querySelector<HTMLElement>('.pg-properties [aria-label="太字"]')!.closest("label")!.title);
    ui.dispose();
    document.body.replaceChildren();
    return result;
  };
  expect(tips("Win32")).toEqual(["元に戻す　Ctrl+Z", "やり直し　Ctrl+Shift+Z", "太字　Ctrl+B"]);
  expect(tips("MacIntel")).toEqual(["元に戻す　⌘Z", "やり直し　⇧⌘Z", "太字　⌘B"]);
});

// @vitest-environment happy-dom

import { standardFontCatalog } from "@ptica/core/engine";
import { createDeck } from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { createEditorSdk } from "./editor-sdk.ts";
import { StandardEditor, type StandardEditorOptions } from "./standard-editor.ts";

// Opening master editing builds a second standard editor with master and layout previews in happy-dom. The test takes
// about 0.4 s alone and several times that in a full run.
vi.setConfig({ testTimeout: 20_000 });

const fonts = (family: string) => ({ catalog: standardFontCatalog.filter((font) => font.family === family) });
let ui: StandardEditor | undefined;
afterEach(() => {
  for (const dialog of document.querySelectorAll("dialog")) dialog.close();
  ui?.dispose();
  document.body.replaceChildren();
  vi.restoreAllMocks();
});

it("exports PPTX and opens master editing with the fonts that setFonts gives, and keeps the host's options", async () => {
  vi.spyOn(URL, "createObjectURL").mockReturnValue("blob:pptx");
  vi.spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
  vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => {});
  const sdk = createEditorSdk();
  const exportPptx = vi.spyOn(sdk, "exportPptx").mockResolvedValue({ data: new Uint8Array(), diagnostics: [] });
  const options: StandardEditorOptions = { deck: createDeck(), sdk, fonts: fonts("Arial") };
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, options);

  ui.setFonts(fonts("Courier New"));
  await ui.downloadPptx();
  expect(exportPptx.mock.lastCall![2]?.fonts).toEqual(fonts("Courier New"));
  expect(options.fonts).toEqual(fonts("Arial"));

  [...root.querySelectorAll("button")].find((b) => b.textContent === "マスターを編集")!.click();
  const dialog = root.querySelector<HTMLDialogElement>('dialog[aria-label="マスター編集"]')!;
  dialog.querySelector<HTMLButtonElement>('.pg-scope-bar button[data-scope="document"]')!.click();
  const font = dialog.querySelector<HTMLSelectElement>('[aria-label="本文 日本語フォント"]')!;
  await vi.waitFor(() => expect(font.getAttribute("aria-busy")).toBe("false"));
  const choices = [...font.options].map((option) => option.value);
  expect(choices).toContain("Courier New");
  expect(choices).not.toContain("Arial");

  for (const dialog of document.querySelectorAll("dialog")) dialog.close();
  ui.setFonts(undefined);
  await ui.downloadPptx();
  expect(exportPptx.mock.lastCall![2]).not.toHaveProperty("fonts");
});

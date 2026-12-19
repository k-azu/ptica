import { execFileSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { officeExtension } from "@ptica/extension-office";
import { Editor } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { createDeckTools } from "@ptica/llm-tools";
import { createSlideSdk } from "@ptica/sdk";
import { expect, it } from "vitest";
import { createTextCardExtensions, TEXT_CARD_ID, textCardExtension } from "./index.ts";

// Runs the .NET Open XML SDK validator in a child process.
// It takes over four seconds in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 30_000;

it("DOMなしで拡張の発見・提案・承認・PPTX生成を行い、Open XML SDKで検証する", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
  expect("document" in globalThis).toBe(false);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const extensions = createTextCardExtensions(),
    editor = new Editor(deck, { extensions }),
    tools = createDeckTools(editor);
  const response = tools.execute("propose_edits", {
    baseVersion: 0,
    edits: [
      {
        type: "addContent",
        slideId: "s",
        content: { type: "custom", extension: TEXT_CARD_ID, id: "c", width: 320, input: { title: "見出し", body: "本文" } },
      },
    ],
    label: "追加",
  });
  expect(response.isError, response.content).toBe(false);
  expect(tools.accept(JSON.parse(response.content).proposalId).ok).toBe(true);
  const directory = mkdtempSync(join(tmpdir(), "ptica-text-card-"));
  try {
    const path = join(directory, "text-card.pptx");
    const sdk = createSlideSdk(officeExtension, textCardExtension);
    writeFileSync(path, (await sdk.exportPptx(sdk.storeDocument(editor.deck))).data);
    execFileSync(
      "dotnet",
      ["run", "--no-build", "--project", new URL("../../../tools/ooxml-validate", import.meta.url).pathname, "--", path],
      { stdio: "pipe" },
    );
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
});

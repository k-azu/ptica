import { execFileSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createEmptyDeck, createSlide, Editor } from "@ptica/extension-office/model";
import { exportPptx } from "@ptica/extension-office/pptx";
import { createDeckTools } from "@ptica/llm-tools";
import { expect, it } from "vitest";
import { createTextCardExtensions } from "./index.ts";

// Runs the .NET Open XML SDK validator in a child process.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 30_000;

it(
  "DOMなしで拡張の発見・提案・承認・PPTX生成を行い、Open XML SDKで検証する",
  { timeout: HEAVY_TEST_TIMEOUT },
  () => {
    expect("document" in globalThis).toBe(false);
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s"));
    const extensions = createTextCardExtensions(),
      editor = new Editor(deck, { extensions }),
      tools = createDeckTools(editor);
    const response = tools.execute("propose_extension", {
      baseVersion: 0,
      command: "example.textCard.insert",
      arguments: { slideId: "s", id: "c", title: "見出し", body: "本文" },
      label: "追加",
    });
    expect(response.isError, response.content).toBe(false);
    expect(tools.accept(JSON.parse(response.content).proposalId).ok).toBe(true);
    const directory = mkdtempSync(join(tmpdir(), "ptica-text-card-"));
    try {
      const path = join(directory, "text-card.pptx");
      writeFileSync(path, exportPptx(editor.deck, { extensions }).data);
      execFileSync(
        "dotnet",
        ["run", "--no-build", "--project", new URL("../../../tools/ooxml-validate", import.meta.url).pathname, "--", path],
        { stdio: "pipe" },
      );
    } finally {
      rmSync(directory, { recursive: true, force: true });
    }
  },
  30000,
);

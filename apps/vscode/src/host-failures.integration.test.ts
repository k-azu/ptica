import { readdirSync, readFileSync } from "node:fs";
import { failureAdvice } from "@ptica/canvas";
import { OperationError } from "@ptica/extension-office/model";
import { beforeEach, expect, it, vi } from "vitest";
import type { WebviewPanel } from "vscode";
import { ADVICE, tellFailure } from "./failures.ts";
import { HOST_ADVICE } from "./host-failures.ts";
import { createView, documents, type OpenDocument } from "./open-documents.ts";

const { shown, logged } = vi.hoisted(() => ({ shown: [] as string[][], logged: [] as string[] }));
vi.mock("vscode", async () => ({
  ...(await import("../../../tests/fixtures/vscode-l10n.ts")),
  window: {
    createOutputChannel: () => ({ error: (text: string) => logged.push(text), show: () => {} }),
    showErrorMessage: async (...message: string[]) => void shown.push(message),
  },
}));
beforeEach(() => {
  documents.clear();
  shown.length = 0;
  logged.length = 0;
});

function open(name: string, panels: { visible: boolean; active: boolean }[]) {
  const posted: unknown[][] = panels.map(() => []);
  const views = panels.map((panel, i) => {
    const view = createView({
      ...panel,
      webview: { postMessage: async (message: unknown) => posted[i]!.push(message) },
    } as unknown as WebviewPanel);
    view.ready.resolve();
    return view;
  });
  const model = { document: { uri: { path: `/${name}` } }, views: new Set(views) } as unknown as OpenDocument;
  documents.set(name, model);
  return { model, posted };
}
const denied = Object.assign(new Error("EBUSY: resource busy or locked, open 'a.pptx'"), { code: "Unknown" });

it("tells of a failure in the view that the person looks at, and else in a message of VS Code", async () => {
  const split = open("a.ptica", [
    { visible: false, active: false },
    { visible: true, active: false },
    { visible: true, active: true },
  ]);
  tellFailure("save", denied, split.model);
  await vi.waitFor(() => expect(split.posted[2]).toHaveLength(1));
  expect(split.posted).toEqual([[], [], [{ kind: "failure", operation: "save", message: denied.message, code: "EBUSY" }]]);
  expect(shown).toEqual([]);

  // A document behind another tab has no view that the person sees, also when another document has one.
  const hidden = open("b.ptica", [{ visible: false, active: false }]);
  tellFailure("save", denied, hidden.model);
  expect(shown).toEqual([["Cannot save b.ptica. Close the file in the other application.", "Show Document"]]);
  expect(logged).toEqual([expect.stringContaining("EBUSY: resource busy or locked")]);
  expect(hidden.posted).toEqual([[]]);

  // A command without a document tells of its failure in the editor in front, and in VS Code when there is none.
  tellFailure("import-pptx", new OperationError("not-powerpoint", "No parts."));
  await vi.waitFor(() => expect(split.posted[2]).toHaveLength(2));
  documents.clear();
  tellFailure("import-pptx", new Error("Something else."));
  expect(shown.at(-1)).toEqual(["Cannot import the PPTX file.", "Show Log"]);
});

it("has a sentence in the view and in VS Code for each code of the extension host", () => {
  const src = new URL("./", import.meta.url);
  // What agents ask for goes back to them, and the view has its own table.
  const files = readdirSync(src).filter((name) => name.endsWith(".ts") && !/\.test\.ts$|^mcp|^webview\.ts$/.test(name));
  const codes = files.flatMap((name) =>
    [...readFileSync(new URL(name, src), "utf8").matchAll(/new OperationError\(\s*"([a-z-]+)"/g)].map((match) => match[1]!),
  );
  const forAgents = ["invalid-layout"];
  const forView = ["unsupported-format"];
  const reaching = [...new Set([...codes, "document-exists"])].filter((code) => !forAgents.includes(code));
  expect(reaching.length).toBeGreaterThan(5);
  expect(reaching.filter((code) => !failureAdvice(new OperationError(code, ""), HOST_ADVICE))).toEqual([]);
  expect(reaching.filter((code) => !forView.includes(code) && !Object.hasOwn(ADVICE, code))).toEqual([]);
});

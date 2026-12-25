import { expect, it, vi } from "vitest";
import type { Uri, WebviewPanel } from "vscode";
import { createView, type OpenDocument } from "./open-documents.ts";
import { SlideFile } from "./slide-file.ts";

const uri = { path: "/deck.ptica" } as Uri;
function setup() {
  const openings: { resolve: (model: OpenDocument) => void; reject: (error: Error) => void }[] = [];
  const file = new SlideFile(uri, undefined, () => new Promise((resolve, reject) => openings.push({ resolve, reject })));
  const posted: unknown[] = [];
  file.views.add(createView({ webview: { postMessage: async (message: unknown) => posted.push(message) } } as unknown as WebviewPanel));
  const dispose = vi.fn();
  const model = { document: { dispose } } as unknown as OpenDocument;
  return { file, openings, posted, model, dispose };
}

it("opens a document that did not open again, one time after another, and tells the views each time", async () => {
  const { file, openings, posted, model } = setup();
  const truncated = file.open();
  // The file changes while it is read, so what the read finds can be old.
  const first = file.retry();
  const second = file.retry();
  openings[0]!.reject(new Error("truncated"));
  await expect(truncated).rejects.toThrow("truncated");
  await vi.waitFor(() => expect(openings).toHaveLength(2));
  openings[1]!.reject(new Error("still truncated"));
  await first;
  expect(posted).toEqual([{ kind: "reopened" }]);
  await vi.waitFor(() => expect(openings).toHaveLength(3));
  openings[2]!.resolve(model);
  await second;
  expect(posted).toHaveLength(2);
  expect(await file.open()).toBe(model);
  expect(file.model).toBe(model);

  // An open document reads its file by itself.
  await file.retry();
  expect(openings).toHaveLength(3);
  expect(posted).toHaveLength(2);
});

it("lets go of a document that opens after its tab closed", async () => {
  const { file, openings, model, dispose } = setup();
  file.dispose();
  expect(dispose).not.toHaveBeenCalled();
  openings[0]!.resolve(model);
  await file.open();
  expect(dispose).toHaveBeenCalledOnce();
});

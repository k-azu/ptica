import { beforeEach, expect, it } from "vitest";
import type { ExtensionContext, Memento, Uri } from "vscode";
import {
  copyFileChoices,
  dropFileChoices,
  fileChoices,
  keepFileChoice,
  keepGeneralChoice,
  keepViewChoicesIn,
  openPanels,
} from "./view-choices.ts";

const uri = (path: string) => ({ toString: () => `file://${path}` }) as Uri;
const memento = () => {
  const kept = new Map<string, unknown>();
  return {
    get: (key: string, other?: unknown) => (kept.has(key) ? kept.get(key) : other),
    keys: () => [...kept.keys()],
    update: async (key: string, value: unknown) => void (value === undefined ? kept.delete(key) : kept.set(key, value)),
  } as Memento;
};
beforeEach(() => keepViewChoicesIn({ globalState: memento(), workspaceState: memento() } as unknown as ExtensionContext));

it("moves the choices of a file, and of the files of a folder, with a rename", async () => {
  await keepFileChoice(uri("/old/a.ptica"), "ptica.place", "a");
  await keepFileChoice(uri("/old/deep/b.ptica"), "ptica.place", "b");
  await keepFileChoice(uri("/older/c.ptica"), "ptica.place", "c");
  await copyFileChoices(uri("/old"), uri("/new"));
  await dropFileChoices(uri("/old"));
  expect(["/new/a.ptica", "/new/deep/b.ptica", "/older/c.ptica", "/old/a.ptica"].map((path) => fileChoices(uri(path)))).toEqual([
    { "ptica.place": "a" },
    { "ptica.place": "b" },
    { "ptica.place": "c" },
    {},
  ]);
});

it("opens the panels as they were in the file, and else as the person left them last", async () => {
  const file = uri("/a.ptica");
  expect(openPanels(file)).toEqual({ slides: true, panel: true });
  await keepGeneralChoice("ptica.panels", JSON.stringify({ slides: false, panel: true }));
  expect(openPanels(file)).toEqual({ slides: false, panel: true });
  await keepFileChoice(file, "ptica.panels", JSON.stringify({ slides: true, panel: false }));
  expect(openPanels(file)).toEqual({ slides: true, panel: false });
});

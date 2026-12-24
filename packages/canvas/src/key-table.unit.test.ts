import { expect, it } from "vitest";
import { canvasKeys, type KeyPress, KeyTable, keyLabel, textKeys } from "./key-table.ts";

const press = (key: string, modifiers: { ctrl?: boolean; meta?: boolean; alt?: boolean; shift?: boolean } = {}) => ({
  key,
  ctrlKey: modifiers.ctrl === true,
  metaKey: modifiers.meta === true,
  altKey: modifiers.alt === true,
  shiftKey: modifiers.shift === true,
});
const canvasKey = (...args: Parameters<typeof press>) => canvasKeys.find(press(...args));

it("finds the command of a key press with Ctrl or ⌘, and none with another modifier or without it", () => {
  expect(canvasKey("b", { ctrl: true })).toBe("bold");
  expect(canvasKey("b", { meta: true })).toBe("bold");
  expect(canvasKey("b", { ctrl: true, alt: true })).toBeUndefined();
  expect(canvasKey("b", { ctrl: true, shift: true })).toBeUndefined();
  expect(canvasKey("b")).toBeUndefined();
  expect(canvasKey("Z", { ctrl: true, shift: true })).toBe("redo");
  expect(canvasKey("y", { ctrl: true })).toBe("redo");
  expect(canvasKey("C", { ctrl: true, shift: true })).toBe("copyFormat");
  expect(canvasKey("c", { ctrl: true })).toBe("copy");
  expect([canvasKey("Delete"), canvasKey("Backspace"), canvasKey("Delete", { shift: true })]).toEqual(["delete", "delete", "delete"]);
  expect(canvasKey("Delete", { ctrl: true })).toBeUndefined();
  expect([canvasKey("Tab"), canvasKey("Tab", { shift: true })]).toEqual(["next", "previous"]);
});

it("gives a key its own meaning in text", () => {
  expect(textKeys.find(press("Tab"))).toBe("indent");
  expect(textKeys.find(press("v", { ctrl: true, shift: true }))).toBe("pastePlain");
  expect(textKeys.find(press("Delete"))).toBeUndefined();
});

it("names the keys as the keyboard of the platform does", () => {
  const labels = (platform: string) => [canvasKeys.label("bold", platform), canvasKeys.label("redo", platform)];
  expect(labels("Win32")).toEqual(["Ctrl+B", "Ctrl+Shift+Z"]);
  expect(labels("Linux x86_64")).toEqual(["Ctrl+B", "Ctrl+Shift+Z"]);
  expect(labels("MacIntel")).toEqual(["⌘B", "⇧⌘Z"]);
  expect(labels("iPad")).toEqual(["⌘B", "⇧⌘Z"]);
  const keys: KeyPress[] = [{ key: "ArrowUp", shift: "any" }, { key: " " }, { key: "Escape" }, { key: "Delete" }];
  expect(keys.map((key) => keyLabel(key, "Win32"))).toEqual(["↑", "Space", "Esc", "Delete"]);
});

it("shows a person the keys of commands without their aliases", () => {
  const table = new KeyTable({ add: [{ key: "+" }, { key: "=", alias: true }], close: [{ key: "Escape" }] });
  expect(table.presses("close", "add")).toEqual([{ key: "Escape" }, { key: "+" }]);
});

it("tells a key with Alt from the same key without it", () => {
  const table = new KeyTable({ bubble: [{ key: "F10", alt: true }], menu: [{ key: "F10", shift: true }] });
  expect(table.find(press("F10", { alt: true }))).toBe("bubble");
  expect(table.find(press("F10", { shift: true }))).toBe("menu");
  expect([table.find(press("F10")), table.find(press("F10", { alt: true, shift: true }))]).toEqual([undefined, undefined]);
  expect([table.label("bubble", "Win32"), table.label("bubble", "MacIntel")]).toEqual(["Alt+F10", "⌥F10"]);
});

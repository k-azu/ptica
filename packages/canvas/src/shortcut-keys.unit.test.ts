import { expect, it } from "vitest";
import { shortcutLabel, shortcutOf } from "./shortcut-keys.ts";

const press = (key: string, modifiers: { ctrl?: boolean; meta?: boolean; alt?: boolean; shift?: boolean } = {}) =>
  shortcutOf({
    key,
    ctrlKey: modifiers.ctrl === true,
    metaKey: modifiers.meta === true,
    altKey: modifiers.alt === true,
    shiftKey: modifiers.shift === true,
  });

it("finds the shortcut of a key press with Ctrl or ⌘, and none with Alt or without the modifier", () => {
  expect(press("b", { ctrl: true })).toBe("bold");
  expect(press("b", { meta: true })).toBe("bold");
  expect(press("b", { ctrl: true, alt: true })).toBeUndefined();
  expect(press("b", { ctrl: true, shift: true })).toBeUndefined();
  expect(press("b")).toBeUndefined();
  expect(press("Z", { ctrl: true, shift: true })).toBe("redo");
  expect(press("y", { ctrl: true })).toBe("redo");
  expect(press("C", { ctrl: true, shift: true })).toBe("copyFormat");
  expect(press("c", { ctrl: true })).toBe("copy");
  expect([press("Delete"), press("Backspace"), press("Delete", { shift: true })]).toEqual(["delete", "delete", "delete"]);
  expect(press("Delete", { ctrl: true })).toBeUndefined();
});

it("names the keys as the keyboard of the platform does", () => {
  expect([shortcutLabel("bold", "Win32"), shortcutLabel("redo", "Linux x86_64"), shortcutLabel("delete", "Win32")]).toEqual([
    "Ctrl+B",
    "Ctrl+Shift+Z",
    "Delete",
  ]);
  expect([shortcutLabel("bold", "MacIntel"), shortcutLabel("redo", "MacIntel"), shortcutLabel("copyFormat", "iPad")]).toEqual([
    "⌘B",
    "⇧⌘Z",
    "⇧⌘C",
  ]);
});

import { afterEach, expect, it, vi } from "vitest";
import { uniqueId } from "./unique-id.ts";

afterEach(() => {
  vi.unstubAllGlobals();
});

it("creates IDs on browser pages without randomUUID, such as plain HTTP pages on a local network", () => {
  const { crypto } = globalThis;
  vi.stubGlobal("crypto", { getRandomValues: (array: Uint8Array<ArrayBuffer>) => crypto.getRandomValues(array) });
  const first = uniqueId();
  expect(first).toMatch(/^[0-9a-f]{32}$/);
  expect(uniqueId()).not.toBe(first);
});

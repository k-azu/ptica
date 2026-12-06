import { expect, it } from "vitest";
import { base64 } from "./base64.ts";

it("converts large images and empty data to Base64 without loss", () => {
  const data = Uint8Array.from({ length: 2 * 1024 * 1024 + 3 }, (_, i) => i % 256);
  expect(base64(data)).toBe(Buffer.from(data).toString("base64"));
  expect(base64(new Uint8Array())).toBe("");
});

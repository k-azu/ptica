import { afterEach, expect, it, vi } from "vitest";
import { ImageUrls, imageDataUrl } from "./image-urls.ts";

const photo = { id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 } as const;
afterEach(() => vi.restoreAllMocks());

it("keeps the bytes in a data: URL, also those of a large image", () => {
  const bytes = Uint8Array.from({ length: 20000 }, (_, i) => i % 256);
  const [head, body] = imageDataUrl("image/png", bytes).split(",");
  expect(head).toBe("data:image/png;base64");
  expect(Uint8Array.from(atob(body!), (c) => c.charCodeAt(0))).toEqual(bytes);
});

it("makes a blob: URL for the screen and a data: URL for an SVG image, each once until the image changes", () => {
  const make = vi.spyOn(URL, "createObjectURL").mockReturnValueOnce("blob:1").mockReturnValueOnce("blob:2");
  const revoke = vi.spyOn(URL, "revokeObjectURL").mockReturnValue();
  const urls = new ImageUrls();
  const old = Uint8Array.of(1);
  expect([urls.get(photo, old), urls.get(photo, old), urls.get(photo, old, true)]).toEqual([
    "blob:1",
    "blob:1",
    "data:image/png;base64,AQ==",
  ]);
  urls.release("photo");
  expect(revoke.mock.calls).toEqual([["blob:1"]]);
  const next = Uint8Array.of(2);
  expect([urls.get(photo, next), urls.get(photo, next, true)]).toEqual(["blob:2", "data:image/png;base64,Ag=="]);
  urls.dispose();
  expect(revoke.mock.calls).toEqual([["blob:1"], ["blob:2"]]);
  expect(make).toHaveBeenCalledTimes(2);
});

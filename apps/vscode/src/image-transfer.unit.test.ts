import { expect, it } from "vitest";
import { ImageTransfer } from "./image-transfer.ts";

it("sends an image again only when it is added, replaced or the view connects again, not after undo or redo", () => {
  const transfer = new ImageTransfer();
  const images = { a: new Uint8Array([1, 2]) };
  expect(transfer.take(images)).toEqual({ a: new Uint8Array([1, 2]) });
  expect(transfer.take(images)).toEqual({});
  const added = { ...images, b: new Uint8Array([3]) };
  expect(transfer.take(added)).toEqual({ b: new Uint8Array([3]) });
  expect(transfer.take(images)).toEqual({});
  expect(transfer.take(added)).toEqual({});
  transfer.forget("b");
  expect(transfer.take(added)).toEqual({ b: new Uint8Array([3]) });
  expect(transfer.take({ a: new Uint8Array([4]) })).toEqual({ a: new Uint8Array([4]) });
  expect(transfer.take(images, true)).toEqual({ a: new Uint8Array([1, 2]) });
  expect(new ImageTransfer().take(images)).toEqual({ a: new Uint8Array([1, 2]) });
});

it("does not send an image again when a read of the file gives new bytes that are the same", () => {
  const transfer = new ImageTransfer();
  expect(transfer.take({ a: new Uint8Array([1, 2]) })).toEqual({ a: new Uint8Array([1, 2]) });
  expect(transfer.take({ a: new Uint8Array([1, 2]) })).toEqual({});
  expect(transfer.take({ a: new Uint8Array([1, 3]) })).toEqual({ a: new Uint8Array([1, 3]) });
  expect(transfer.take({ a: new Uint8Array([1, 3, 0]).subarray(0, 2) })).toEqual({});
});

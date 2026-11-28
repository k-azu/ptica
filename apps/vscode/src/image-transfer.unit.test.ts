import { expect, it } from "vitest";
import { ImageTransfer } from "./image-transfer.ts";

it("Undo/Redoで未変更画像を再送せず、追加・差し替え・再接続は送る", () => {
  const transfer = new ImageTransfer();
  const images = { a: new Uint8Array([1, 2]) };
  expect(transfer.take(images)).toEqual({ a: [1, 2] });
  expect(transfer.take(images)).toEqual({});
  const added = { ...images, b: new Uint8Array([3]) };
  expect(transfer.take(added)).toEqual({ b: [3] });
  expect(transfer.take(images)).toEqual({});
  expect(transfer.take(added)).toEqual({});
  transfer.forget("b");
  expect(transfer.take(added)).toEqual({ b: [3] });
  expect(transfer.take({ a: new Uint8Array([4]) })).toEqual({ a: [4] });
  expect(transfer.take(images, true)).toEqual({ a: [1, 2] });
  expect(new ImageTransfer().take(images)).toEqual({ a: [1, 2] });
});

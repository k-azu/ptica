import { createEmptyDeck } from "@ptica/extension-office/model";
import { expect, expectTypeOf, it } from "vitest";
import {
  type HostArgs,
  type HostEvent,
  hostCall,
  hostReceives,
  hostResult,
  replyError,
  type ToHost,
  type ViewResult,
  viewCall,
  viewError,
  viewReceives,
  viewResult,
} from "./protocol.ts";

it("passes an editor view error's message and code to the extension", () => {
  expect(replyError(viewError("editor-busy", "Finish the composition."))).toEqual({
    error: "Finish the composition.",
    code: "editor-busy",
  });
  expect(replyError(new TypeError("Bad value."))).toEqual({ error: "Bad value." });
  expect(replyError("Plain")).toEqual({ error: "Plain" });
});

it("types the arguments and the result of each request from one definition", () => {
  expectTypeOf<HostArgs<"transact">["images"]>().toEqualTypeOf<{ [id: string]: Uint8Array }>();
  expectTypeOf<HostArgs<"download">["data"]>().toEqualTypeOf<Uint8Array>();
  expectTypeOf<HostArgs<"state">>().toEqualTypeOf<undefined>();
  expectTypeOf<ViewResult<"prepare_custom">["images"]>().toEqualTypeOf<{ [id: string]: Uint8Array }>();
  expectTypeOf<ViewResult<"idle">>().toEqualTypeOf<boolean>();
  // @ts-expect-error A request names one of the methods of the extension host.
  const unknown: ToHost = { kind: "request", id: 1, method: "unknown", args: undefined };
  // @ts-expect-error The arguments of a request are those of its method.
  const mismatched: ToHost = { kind: "request", id: 1, method: "undoLatest", args: { name: "x" } };
  // @ts-expect-error An event of the extension host is one of its kinds.
  const event: HostEvent = { kind: "unknown" };
  expect([unknown, mismatched, event]).toHaveLength(3);
});

it("passes requests whose arguments match their method, with images as bytes", () => {
  const images = Object.assign(Object.create(null), { constructor: new Uint8Array([1]), buffer: Buffer.from([2]) });
  const args = { baseVersion: 3, operations: [{ type: "deleteSlide", slideId: "s" }], images, mergeKey: "typing" };
  const request = hostReceives({ kind: "request", id: 1, method: "transact", args, extensions: [{ id: "office", version: 1 }] });
  expect(request.kind).toBe("request");
  expect(hostCall(request as { method: string; args?: unknown })).toEqual({ method: "transact", args });
  expect(hostCall({ method: "state" })).toEqual({ method: "state", args: undefined });
  expect(viewCall({ method: "prepare_imported_tables", args: createEmptyDeck() }).method).toBe("prepare_imported_tables");
});

it("refuses a request of an unknown method or with arguments that do not match it", () => {
  expect(() => hostCall({ method: "unknown" })).toThrow("Unknown request from the view: unknown.");
  expect(() => viewCall({ method: "transact", args: {} })).toThrow("Unknown request from the extension: transact.");
  // Images as arrays of numbers, as before bytes were sent as they are.
  const numbers = { baseVersion: 3, operations: [], images: { a: [1, 2] } };
  expect(() => hostCall({ method: "transact", args: numbers })).toThrow("Invalid arguments of transact: /images/a must be a Uint8Array.");
  expect(() => hostCall({ method: "download", args: {} })).toThrow(/^Invalid arguments of download/);
  expect(() => hostCall({ method: "undoLatest", args: { version: 1 } })).not.toThrow();
  expect(() => hostReceives({ kind: "request", method: "state" })).toThrow(/^Invalid request/);
});

it("checks the result of a request by its method", () => {
  expect(hostResult("transact", { version: 4 })).toEqual({ version: 4 });
  expect(() => hostResult("transact", {})).toThrow(/^Invalid result of transact/);
  expect(hostResult("loadDocumentSource", null)).toBeNull();
  const png = new Uint8Array([137, 80]);
  expect(viewResult("decode_image", { mimeType: "image/png", pixelWidth: 2, pixelHeight: 1, png }).png).toBe(png);
  expect(() => viewResult("decode_image", { mimeType: "image/png", pixelWidth: 2, pixelHeight: 1, png: [137, 80] })).toThrow(
    "Invalid result of decode_image: /png must be a Uint8Array.",
  );
  expect(() => viewResult("flush", false)).toThrow(/^Invalid result of flush/);
});

it("checks the events of the extension host in the view and leaves messages of other kinds to others", () => {
  const patch = { baseVersion: -1, version: 2, operations: [], images: {} };
  expect(viewReceives({ kind: "patch", patch })).toEqual({ kind: "patch", patch });
  expect(() => viewReceives({ kind: "patch", patch: { ...patch, images: { a: [1] } } })).toThrow(
    "Invalid patch message: /patch/images/a must be a Uint8Array.",
  );
  expect(viewReceives({ kind: "changes", arrived: { id: "c1", slides: ["s"], elsewhere: false } })).toEqual({
    kind: "changes",
    arrived: { id: "c1", slides: ["s"], elsewhere: false },
  });
  expect(viewReceives({ kind: "reply", id: 1, value: true })).toEqual({ kind: "reply", id: 1, value: true });
  // A library may post its own messages to the window of the view.
  expect(viewReceives("setImmediate$0.1")).toBeUndefined();
  expect(viewReceives({ kind: "other" })).toBeUndefined();
});

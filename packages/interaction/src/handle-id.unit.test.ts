import { expect, it } from "vitest";
import { formatHandle, type HandleId, parseHandle } from "./handle-id.ts";

it("reads back each kind of handle from the data-handle it writes", () => {
  const handles: HandleId[] = [
    { kind: "rotate" },
    { kind: "pan" },
    { kind: "line", end: "start" },
    { kind: "line", end: "end" },
    { kind: "shape", direction: "nw" },
    { kind: "table", direction: "s" },
    { kind: "image", direction: "se" },
    { kind: "group", direction: "ne" },
    { kind: "crop", edge: "bottom" },
    { kind: "row", index: 0 },
    { kind: "column", index: 12 },
    { kind: "adjust", index: 3 },
    { kind: "segment", index: 1 },
  ];
  for (const handle of handles) expect(parseHandle(formatHandle(handle))).toEqual(handle);
  expect(handles.map(formatHandle)).toEqual([
    "rotate",
    "pan",
    "line:start",
    "line:end",
    "shape:nw",
    "table:s",
    "image:se",
    "group:ne",
    "crop:bottom",
    "row:0",
    "column:12",
    "adjust:3",
    "segment:1",
  ]);
});

it("names no handle for text outside the forms", () => {
  for (const text of [
    "",
    "move",
    "rotate:0",
    "line:middle",
    "shape:x",
    "image:n",
    "group:e",
    "crop:nw",
    "row:",
    "adjust:-1",
    "adjust:1.5",
    "segment:1:2",
  ])
    expect(parseHandle(text)).toBeUndefined();
});

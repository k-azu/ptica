import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { FileChangeReader, watchPatterns } from "./file-change-reader.ts";

beforeEach(() => vi.useFakeTimers());
afterEach(() => vi.useRealTimers());

/** A read that waits until the test settles it. */
function setup() {
  const reads: { settle(value: boolean | Error): void }[] = [];
  const read = vi.fn(
    () =>
      new Promise<boolean>((resolve, reject) => {
        reads.push({ settle: (value) => (value instanceof Error ? reject(value) : resolve(value)) });
      }),
  );
  const failed = vi.fn();
  return { reader: new FileChangeReader(read, failed), read, failed, reads };
}

it("reads a file once it has not changed for a moment", async () => {
  const { reader, read } = setup();
  reader.changed();
  await vi.advanceTimersByTimeAsync(200);
  reader.changed();
  await vi.advanceTimersByTimeAsync(200);
  expect(read).not.toHaveBeenCalled();
  await vi.advanceTimersByTimeAsync(100);
  expect(read).toHaveBeenCalledTimes(1);
});

it("reads once after a change during a read that is put off", async () => {
  const { reader, read, reads } = setup();
  reader.changed();
  await vi.advanceTimersByTimeAsync(300);
  // The file changes again while the view puts off the read.
  reader.changed();
  reads[0]!.settle(false);
  await vi.advanceTimersByTimeAsync(300);
  expect(read).toHaveBeenCalledTimes(2);
  reads[1]!.settle(true);
  await vi.advanceTimersByTimeAsync(5000);
  expect(read).toHaveBeenCalledTimes(2);
});

it("reads again later when a read is put off, and once more before it reports a failure", async () => {
  const { reader, read, reads, failed } = setup();
  reader.changed();
  await vi.advanceTimersByTimeAsync(300);
  reads[0]!.settle(false);
  await vi.advanceTimersByTimeAsync(1000);
  expect(read).toHaveBeenCalledTimes(2);
  reads[1]!.settle(new Error("EBUSY"));
  await vi.advanceTimersByTimeAsync(1000);
  expect(read).toHaveBeenCalledTimes(3);
  expect(failed).not.toHaveBeenCalled();
  reads[2]!.settle(new Error("EBUSY"));
  await vi.advanceTimersByTimeAsync(0);
  expect(failed).toHaveBeenCalledTimes(1);
  // A failure of a read before a change is left to the read after it.
  reader.changed();
  await vi.advanceTimersByTimeAsync(300);
  reader.changed();
  reads[3]!.settle(new Error("EBUSY"));
  await vi.advanceTimersByTimeAsync(300);
  expect(read).toHaveBeenCalledTimes(5);
  expect(failed).toHaveBeenCalledTimes(1);
  reader.dispose();
  reads[4]!.settle(false);
  await vi.advanceTimersByTimeAsync(5000);
  expect(read).toHaveBeenCalledTimes(5);
});

it("watches a document in a workspace folder only through patterns that VS Code serves from its watcher of the workspace", () => {
  // A watcher of a folder below the workspace folder keeps it open, so that its parents cannot be renamed on Windows.
  // VS Code watches a pattern with a path segment or `**` recursively, from its watcher of the workspace.
  for (const images of [false, true]) {
    for (const { folder, pattern } of watchPatterns(true, images)) {
      expect(folder).toBe("");
      expect(pattern).toMatch(/\/|\*\*/);
    }
  }
  // Outside a workspace, the watchers do not watch the folders below the document.
  expect(watchPatterns(false, false)).toEqual([{ folder: "", pattern: "*" }]);
  expect(watchPatterns(false, true)).toEqual([
    { folder: "", pattern: "*" },
    { folder: "assets", pattern: "*" },
  ]);
});

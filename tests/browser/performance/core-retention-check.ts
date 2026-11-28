import assert from "node:assert/strict";
import { setImmediate } from "node:timers/promises";
import { createEmptyDeck, createFrame, createShape, createSlide, Editor } from "../../../packages/extension-office/src/model.ts";
import { createDeckTools } from "../../../packages/llm-tools/src/index.ts";

const gc = (globalThis as { gc?: () => void }).gc;
if (!gc) throw new Error("node --expose-gc tests/browser/performance/core-retention-check.ts で実行してください");
const collect = async () => {
  for (let i = 0; i < 3; i++) {
    await setImmediate();
    gc();
  }
  return process.memoryUsage().heapUsed;
};
const source = createEmptyDeck();
for (let s = 0; s < 20; s++)
  source.slides.push(
    createSlide(
      `s${s}`,
      Array.from({ length: 100 }, (_, i) => createShape(`e${s}-${i}`, "rect", createFrame(i * 1000, 1000, 1000, 1000))),
    ),
  );
const editor = new Editor(source, { historyLimit: 20, logLimit: 40 });
const tools = createDeckTools(editor, { snapshotLimit: 10 });
const original = new WeakRef(editor.deck);
tools.execute("read_deck", { includeModel: true, slideId: "s0" });
const heaps: number[] = [];
for (let batch = 0; batch < 3; batch++) {
  for (let i = 0; i < 100; i++) {
    assert.ok(editor.transact({ operations: [{ type: "setElementProps", elementId: "e0-0", props: { name: `変更${batch}-${i}` } }] }).ok);
    assert.equal(tools.execute("read_deck", { includeModel: true, slideId: "s0" }).isError, false);
  }
  heaps.push(await collect());
}
assert.equal(original.deref(), undefined, "上限を超えて保持対象から外れた文書を解放する");
let undoCount = 0;
while (editor.canUndo) {
  assert.ok(editor.undo()?.ok);
  undoCount++;
}
assert.equal(undoCount, 20, "利用側が指定した履歴上限を守る");
console.log(
  JSON.stringify(
    {
      slides: 20,
      elements: 2000,
      historyLimit: 20,
      logLimit: 40,
      snapshotLimit: 10,
      heapMiB: heaps.map((n) => +(n / 1024 / 1024).toFixed(2)),
      releasedInitialSnapshot: true,
      undoCount,
    },
    null,
    2,
  ),
);

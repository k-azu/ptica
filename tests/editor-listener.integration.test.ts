import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { expect, it } from "vitest";

// Runs a Node.js child process.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

it("keeps Node alive with the default listener error reporter", { timeout: HEAVY_TEST_TIMEOUT }, () => {
  // テストランナーの未処理拒否ハンドラに影響されない、通常の Node プロセスで確かめる。
  const result = spawnSync(
    process.execPath,
    [
      "--unhandled-rejections=strict",
      "--input-type=module",
      "-e",
      `
    import assert from 'node:assert/strict';
    import { Editor, createEmptyDeck, createSlide } from './packages/extension-office/src/model.ts';
    const deck = createEmptyDeck();
    deck.slides = [createSlide('s')];
    const editor = new Editor(deck);
    const seen = [];
    editor.subscribe(() => { throw new Error('listener failed'); });
    editor.subscribe(event => seen.push(event.kind));
    assert(editor.transact({ operations: [{ type: 'setSlideProps', slideId: 's', props: { notes: 'edited' } }] }).ok);
    await new Promise(resolve => setTimeout(resolve, 0));
    assert(editor.undo().ok);
    assert.equal(editor.deck.slides[0].notes, '');
    assert(editor.redo().ok);
    await new Promise(resolve => setTimeout(resolve, 0));
    assert.equal(editor.deck.slides[0].notes, 'edited');
    assert.deepEqual(seen, ['transact', 'undo', 'redo']);
    console.log('completed');
  `,
    ],
    { cwd: fileURLToPath(new URL("..", import.meta.url)), encoding: "utf8" },
  );
  expect(result.error).toBeUndefined();
  expect(result.status, result.stderr).toBe(0);
  expect(result.stdout).toContain("completed");
  expect(result.stderr).toContain("listener failed");
});

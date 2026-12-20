import { execFileSync } from "node:child_process";
import { readFile } from "node:fs/promises";
import { expect, it } from "vitest";
import { generatedSchemaFiles } from "../../tools/gen-schema.ts";

it("matches the schemas and static validators that pnpm gen-schema writes", async () => {
  for (const [path, content] of await generatedSchemaFiles())
    expect(await readFile(new URL(`../../${path}`, import.meta.url), "utf8"), path).toBe(content);
});
it("validates documents and operations where code generation from strings is disallowed", () => {
  const result = execFileSync(
    process.execPath,
    [
      "--disallow-code-generation-from-strings",
      "--input-type=module",
      "-e",
      `
    import assert from 'node:assert/strict';
    import { createEmptyDeck, createSlide, createShape, createFrame, Editor, moveBy } from '@ptica/core/engine';
    const deck = createEmptyDeck(); deck.slides.push(createSlide('s', [createShape('a', 'rect', createFrame(0, 0, 100, 100))]));
    const editor = new Editor(deck);
    assert(editor.transact({operations: moveBy(editor.deck, ['a'], 10, 20)}).ok);
    assert(!editor.transact({operations: [{type:'setElementProps', elementId:'a', props:{frame:{...deck.slides[0].elements[0].frame, cx:-1}}}]}).ok);
    assert(editor.undo().ok); assert(editor.redo().ok);
    console.log('ok');
  `,
    ],
    { cwd: new URL("../..", import.meta.url), encoding: "utf8" },
  );
  expect(result.trim()).toBe("ok");
});

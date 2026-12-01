import { execFileSync } from "node:child_process";
import { readFile } from "node:fs/promises";
import { expect, it } from "vitest";
import * as office from "../../packages/extension-office/src/validation.ts";
import { DiagramData } from "../../packages/extension-smartart/src/schema.ts";
import { schemaCheckCode } from "../../tools/schema-check-code.ts";

it("事前生成した検証器が正本のスキーマ・Operationと一致する", async () => {
  expect(await readFile(new URL("../../packages/extension-smartart/src/schema-checks.generated.ts", import.meta.url), "utf8")).toBe(
    await schemaCheckCode({ diagram: DiagramData }),
  );
  expect(await readFile(new URL("../../packages/extension-office/src/schema-checks.generated.ts", import.meta.url), "utf8")).toBe(
    await schemaCheckCode(office.checkSchemas, office.jsonSchemaOf),
  );
  expect(await readFile(new URL("../../packages/core/src/schema-checks.generated.ts", import.meta.url), "utf8")).toBe(
    await schemaCheckCode(),
  );
});
it("動的コード生成が禁止されても文書と操作を検証できる", () => {
  const result = execFileSync(
    process.execPath,
    [
      "--disallow-code-generation-from-strings",
      "--input-type=module",
      "-e",
      `
    import assert from 'node:assert/strict';
    import { createEmptyDeck, createSlide, createShape, createFrame, Editor, moveBy } from './packages/core/src/index.ts';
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

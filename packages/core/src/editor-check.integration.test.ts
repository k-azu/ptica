import {
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  type Deck,
  type Diagnostic,
  Editor,
  type EditorDrawing,
  type EditorOptions,
  type Operation,
  OperationError,
  type TransactionCheck,
} from "@ptica/core/app-api";
import { describe, expect, it } from "vitest";

function deck() {
  const d = createEmptyDeck();
  d.slides.push(
    createSlide("s", [
      createShape("locked", "rect", createFrame(0, 0, 1000, 1000)),
      createShape("free", "rect", createFrame(0, 0, 1000, 1000)),
    ]),
  );
  return d;
}

const move = (elementId: string, x: number): Operation => ({
  type: "setElementProps",
  elementId,
  props: { frame: { ...createFrame(x, 0, 1000, 1000) } },
});

/** LLMからは locked を変えられない、という利用側の規則。 */
const lockForLlm: EditorOptions["checkTransaction"] = (check) =>
  check.origin === "llm" && check.changes.elements.includes("locked")
    ? [{ severity: "error", code: "locked", message: "この要素はAIからは変更できません", path: [] }]
    : [];

describe("checkTransaction", () => {
  it("検証器と再利用条件を一緒に切り替えても、以前の検証器の診断を再利用しない", () => {
    const resolve = (doc: Deck) => doc;
    const policy = (code: string) => ({
      resolve,
      validate: (): Diagnostic[] => [{ severity: "warning", code, message: "描画の警告", path: [] }],
      preservesDiagnostics: () => true,
    });
    const first = policy("first");
    const drawing: EditorDrawing = {
      resolve,
      validate: first.validate,
      diagnosticReuse: first,
      store: (doc) => doc,
      storeOperations: (_doc, _view, operations) => operations,
    };
    const editor = new Editor(deck(), { drawing });
    const second = policy("second");
    drawing.validate = second.validate;
    drawing.diagnosticReuse = second;
    expect(editor.transact({ operations: [move("free", 10)] })).toMatchObject({ ok: true, diagnostics: [{ code: "second" }] });
  });

  it("描画検証器が配列を使い回しても、未承認の提案の警告を正本の編集へ持ち込まない", () => {
    const diagnostics: Diagnostic[] = [];
    const resolve = (doc: Deck) => doc;
    function validate(view: Deck) {
      diagnostics.length = 0;
      if (view.slides[0]!.notes) diagnostics.push({ severity: "warning", code: "note", message: "ノートあり", path: ["slides", 0] });
      return diagnostics;
    }
    const editor = new Editor(deck(), {
      drawing: {
        resolve,
        validate,
        store: (doc) => doc,
        storeOperations: (_doc, _view, operations) => operations,
        diagnosticReuse: {
          resolve,
          validate,
          preservesDiagnostics: (operations) => operations.every((op) => op.type === "setElementProps"),
        },
      },
    });
    const proposal = editor.propose({ baseVersion: 0, operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "未確定" } }] });
    expect(proposal.preview?.slides[0]?.notes).toBe("未確定");
    expect(editor.transact({ operations: [move("free", 10)] })).toMatchObject({ ok: true, diagnostics: [] });
  });

  it("errorを返すと何も適用せず、版・履歴・通知も変えない", () => {
    const editor = new Editor(deck(), { checkTransaction: lockForLlm });
    const events: unknown[] = [];
    editor.subscribe((e) => events.push(e));
    const before = editor.deck;
    const result = editor.transact({ operations: [move("free", 10), move("locked", 10)], origin: "llm" });
    expect(result).toEqual({
      ok: false,
      errors: [{ severity: "error", code: "locked", message: "この要素はAIからは変更できません", path: [] }],
    });
    expect(editor.deck).toBe(before);
    expect(editor.version).toBe(0);
    expect(editor.canUndo).toBe(false);
    expect(events).toEqual([]);
    // 同じ操作でも、出どころが違えば通る。
    expect(editor.transact({ operations: [move("locked", 10)], origin: "user" }).ok).toBe(true);
  });

  it("warningは結果の診断に加わる。検査には変更前後の文書と導出した操作も渡す", () => {
    const seen: TransactionCheck[] = [];
    const editor = new Editor(deck(), {
      deriveOperations: (_, changes) => (changes.elements.includes("free") ? [move("locked", 99)] : []),
      checkTransaction: (check) => {
        seen.push(check);
        return [{ severity: "warning", code: "note", message: "確認", path: [] }];
      },
    });
    const before = editor.deck;
    const result = editor.transact({ operations: [move("free", 5)] });
    expect(result.ok && result.diagnostics.map((d) => d.code)).toEqual(["note"]);
    expect(seen).toHaveLength(1);
    const check = seen[0]!;
    expect(check.before).toBe(before);
    expect(check.after).toBe(editor.deck);
    expect(check.operations).toHaveLength(2);
    expect(check.kind).toBe("transact");
    expect(check.origin).toBe("user");
    expect(Object.isFrozen(check) && Object.isFrozen(check.operations)).toBe(true);
    // Undo/Redo では呼ばない。
    editor.undo();
    editor.redo();
    expect(seen).toHaveLength(1);
  });

  it("提案のプレビューでも検査し、承認時にも改めて検査する", () => {
    let allow = true;
    const editor = new Editor(deck(), {
      checkTransaction: (check) =>
        allow || check.origin !== "llm" ? [] : [{ severity: "error", code: "denied", message: "拒否", path: [] }],
    });
    const blocked = new Editor(deck(), { checkTransaction: lockForLlm }).propose({ baseVersion: 0, operations: [move("locked", 3)] });
    expect(blocked.operations).toBeNull();
    expect(blocked.errors.map((e) => e.code)).toEqual(["locked"]);
    const proposal = editor.propose({ baseVersion: 0, operations: [move("free", 3)] });
    expect(proposal.operations).not.toBeNull();
    allow = false;
    const accepted = editor.accept(proposal);
    expect(accepted).toMatchObject({ ok: false, errors: [{ code: "denied" }] });
    expect(editor.version).toBe(0);
  });

  it("例外や不正な戻り値は、変更を確定しないエラーにする", () => {
    const throwing = new Editor(deck(), {
      checkTransaction: () => {
        throw new Error("壊れた検査");
      },
    });
    const thrown = throwing.transact({ operations: [move("free", 1)] });
    expect(thrown.ok === false && thrown.errors[0]!.code).toBe("transaction-check");
    expect(throwing.version).toBe(0);
    const coded = new Editor(deck(), {
      checkTransaction: () => {
        throw new OperationError("extension-data", "Invalid data.");
      },
    });
    expect(coded.transact({ operations: [move("free", 1)] })).toMatchObject({
      ok: false,
      errors: [{ code: "transaction-check", message: "Change validation failed: Invalid data." }],
    });
    const invalid = new Editor(deck(), { checkTransaction: () => "ok" as never });
    expect(invalid.transact({ operations: [move("free", 1)] })).toMatchObject({ ok: false, errors: [{ code: "transaction-check" }] });
  });
});

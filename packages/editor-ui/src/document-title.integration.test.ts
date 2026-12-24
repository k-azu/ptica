// @vitest-environment happy-dom
import { afterEach, expect, it, vi } from "vitest";
import { DocumentTitle } from "./document-title.ts";

const titles: DocumentTitle[] = [];
const failed = (error: unknown) => `この名前にできませんでした。${(error as Error).message}`;
afterEach(() => {
  for (const title of titles.splice(0)) title.dispose();
  document.body.replaceChildren();
});
function mount(rename = vi.fn(async (name: string) => name)) {
  const title = new DocumentTitle(document, "資料", rename, failed);
  titles.push(title);
  const next = document.createElement("button");
  next.textContent = "次の操作";
  document.body.append(title.element, next);
  title.button.click();
  return { title, next, rename };
}

it("ホストが名前変更を提供しない場合は表示だけにする", () => {
  const title = new DocumentTitle(document, "資料", undefined, failed);
  titles.push(title);
  expect(title.button.disabled).toBe(true);
  expect(title.input.hidden).toBe(true);
  expect(title.button.textContent).toBe("資料");
});

it("同名の状態通知で入力を消さず、遅れた改名応答で外部の名前を戻さない", async () => {
  let resolve!: (name: string) => void;
  const pending = new Promise<string>((done) => {
    resolve = done;
  });
  const title = new DocumentTitle(document, "資料", () => pending, failed);
  titles.push(title);
  document.body.append(title.element);
  title.button.click();
  title.input.value = "入力中";
  title.setTitle("資料");
  expect(title.input.value).toBe("入力中");
  title.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" }));
  expect(title.input.readOnly).toBe(true);
  title.setTitle("外部から変更");
  resolve("入力中");
  await pending;
  expect(title.title).toBe("外部から変更");
  expect(title.button.textContent).toBe("外部から変更");
  expect(title.input.hidden).toBe(true);
  expect(title.input.readOnly).toBe(false);
});

it("フォーカス離脱で一度だけ確定し、移動先のフォーカスを戻さない", async () => {
  const { title, next, rename } = mount();
  title.input.value = "新しい名前";
  next.focus();
  await vi.waitFor(() => expect(rename).toHaveBeenCalledExactlyOnceWith("新しい名前"));
  expect(title.title).toBe("新しい名前");
  expect(document.activeElement).toBe(next);
});
it("Escapeは取消となり、後続のblurでも改名しない", async () => {
  const { title, next, rename } = mount();
  title.input.value = "取り消し";
  title.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape" }));
  next.focus();
  await new Promise((resolve) => setTimeout(resolve, 10));
  expect(rename).not.toHaveBeenCalled();
  expect(title.title).toBe("資料");
  expect(title.input.hidden).toBe(true);
});
it("IME中のEnterとblurは待機し、compositionend後の最終値を使う", async () => {
  const { title, next, rename } = mount();
  title.input.dispatchEvent(new CompositionEvent("compositionstart"));
  title.input.value = "にほん";
  title.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" }));
  next.focus();
  expect(rename).not.toHaveBeenCalled();
  title.input.dispatchEvent(new CompositionEvent("compositionend"));
  title.input.value = "日本語";
  title.input.dispatchEvent(new InputEvent("input"));
  await vi.waitFor(() => expect(rename).toHaveBeenCalledExactlyOnceWith("日本語"));
});
it("クリック先の操作より先に改名を開始しない", async () => {
  const { title, next, rename } = mount();
  title.input.value = "変更";
  next.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true }));
  next.focus();
  await new Promise((resolve) => setTimeout(resolve, 10));
  expect(rename).not.toHaveBeenCalled();
  next.dispatchEvent(new PointerEvent("pointerup", { bubbles: true }));
  expect(rename).not.toHaveBeenCalled();
  await vi.waitFor(() => expect(rename).toHaveBeenCalledOnce());
});
it("keeps a name that the host could not use, and says so below it until the person corrects it", async () => {
  const rename = vi.fn(async (name: string) => {
    if (name === "重複") throw new Error("同名です");
    return name;
  });
  const { title, next } = mount(rename);
  title.input.value = "重複";
  next.focus();
  await vi.waitFor(() => expect(title.error.hidden).toBe(false));
  expect(title.error.textContent).toContain("この名前にできませんでした");
  expect(title.input.value).toBe("重複");
  expect(title.input.hidden).toBe(false);
  expect(title.input.getAttribute("aria-invalid")).toBe("true");
  expect(document.activeElement).toBe(next);
  title.input.focus();
  title.input.value = "修正";
  title.input.dispatchEvent(new InputEvent("input"));
  title.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" }));
  await vi.waitFor(() => expect(title.title).toBe("修正"));
  expect(title.error.hidden).toBe(true);
  expect(document.activeElement).toBe(title.button);
});
it("同名や空欄でホストを呼ばず、空欄は訂正できる", async () => {
  const { title, rename } = mount();
  title.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" }));
  expect(rename).not.toHaveBeenCalled();
  title.button.click();
  title.input.value = " ";
  title.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" }));
  expect(rename).not.toHaveBeenCalled();
  expect(title.input.hidden).toBe(false);
  expect(title.error.hidden).toBe(false);
});
it("遅い確定中のEnterとblurを重複送信せず、完了時にフォーカスを奪わない", async () => {
  let resolve!: (value: string) => void;
  const pending = new Promise<string>((done) => {
    resolve = done;
  });
  const rename = vi.fn(() => pending);
  const { title, next } = mount(rename);
  title.input.value = "遅い変更";
  title.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" }));
  title.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" }));
  next.focus();
  resolve("正規化した変更");
  await pending;
  expect(rename).toHaveBeenCalledOnce();
  expect(title.title).toBe("正規化した変更");
  expect(document.activeElement).toBe(next);
});
it("破棄後に遅延したblurを実行しない", async () => {
  const { title, next, rename } = mount();
  title.input.value = "破棄";
  next.focus();
  title.dispose();
  await new Promise((resolve) => setTimeout(resolve, 10));
  expect(rename).not.toHaveBeenCalled();
});

it.each([false, true])("文書切替前の改名応答が新しい改名の表示を上書きしない（失敗=%s）", async (fail) => {
  let resolveOld!: (name: string) => void;
  let rejectOld!: (error: Error) => void;
  const oldRequest = new Promise<string>((resolve, reject) => {
    resolveOld = resolve;
    rejectOld = reject;
  });
  let resolveNew!: (name: string) => void;
  const newRequest = new Promise<string>((resolve) => {
    resolveNew = resolve;
  });
  const rename = vi.fn().mockReturnValueOnce(oldRequest).mockReturnValueOnce(newRequest);
  const { title } = mount(rename);
  title.input.value = "旧文書の名前";
  title.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" }));
  title.reset();
  title.setTitle("資料");
  expect(title.input.hidden).toBe(true);
  expect(title.input.readOnly).toBe(false);
  title.button.click();
  title.input.value = "新文書の名前";
  title.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" }));
  if (fail) rejectOld(new Error("旧文書のエラー"));
  else resolveOld("旧文書の名前");
  await oldRequest.catch(() => {});
  expect(title.title).toBe("資料");
  expect(title.input.value).toBe("新文書の名前");
  expect(title.input.readOnly).toBe(true);
  expect(title.element.getAttribute("aria-busy")).toBe("true");
  expect(title.error.hidden).toBe(true);
  resolveNew("新文書の名前");
  await newRequest;
  expect(title.title).toBe("新文書の名前");
  expect(title.input.hidden).toBe(true);
  expect(title.input.readOnly).toBe(false);
  expect(title.element.hasAttribute("aria-busy")).toBe(false);
  expect(rename.mock.calls).toEqual([["旧文書の名前"], ["新文書の名前"]]);
});

it("文書切替でIME確定待ちを取り消し、新しい文書を編集できる", async () => {
  const { title, next, rename } = mount();
  title.input.dispatchEvent(new CompositionEvent("compositionstart"));
  title.input.value = "旧文書の変換中";
  next.focus();
  title.reset();
  title.input.dispatchEvent(new CompositionEvent("compositionend"));
  await new Promise((resolve) => setTimeout(resolve, 0));
  expect(rename).not.toHaveBeenCalled();
  title.button.click();
  title.input.value = "新文書の名前";
  title.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" }));
  await vi.waitFor(() => expect(title.title).toBe("新文書の名前"));
  expect(rename).toHaveBeenCalledExactlyOnceWith("新文書の名前");
});

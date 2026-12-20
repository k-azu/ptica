import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { autoSaveDelay, DocumentAutoSave } from "./auto-save.ts";

beforeEach(() => vi.useFakeTimers());
afterEach(() => vi.useRealTimers());
function setup() {
  let dirty = true;
  let delay: number | undefined = 1000;
  const host = {
    dirty: () => dirty,
    delay: () => delay,
    prepare: vi.fn(async () => true),
    save: vi.fn(async () => {
      dirty = false;
      return true;
    }),
    error: vi.fn(),
  };
  const autoSave = new DocumentAutoSave(host);
  return {
    host,
    autoSave,
    dirty: (value: boolean) => {
      dirty = value;
    },
    delay: (value: number | undefined) => {
      delay = value;
    },
  };
}
function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((done) => {
    resolve = done;
  });
  return { promise, resolve };
}

describe("Ptica専用の自動保存", () => {
  it("変更通知の後から未保存状態になった文書も保存する", async () => {
    const { autoSave, host, dirty } = setup();
    dirty(false);
    autoSave.changed();
    dirty(true);
    await vi.advanceTimersByTimeAsync(1000);
    expect(host.save).toHaveBeenCalledTimes(1);
  });
  it("標準afterDelayへ任せ、設定値を検証する", () => {
    expect(autoSaveDelay("off", 1000, "off")).toBeUndefined();
    expect(autoSaveDelay("afterDelay", 1000, "afterDelay")).toBeUndefined();
    expect(autoSaveDelay("afterDelay", 300, "off")).toBe(300);
    expect(autoSaveDelay("afterDelay", 300, "onFocusChange")).toBe(300);
    for (const invalid of [0, -1, 1.5, NaN, Infinity, 60001, "1000", undefined])
      expect(autoSaveDelay("afterDelay", invalid, "off")).toBe(1000);
  });
  it("連続編集は最後の編集からの待ち時間でまとめる", async () => {
    const { autoSave, host } = setup();
    autoSave.changed();
    await vi.advanceTimersByTimeAsync(900);
    autoSave.changed();
    await vi.advanceTimersByTimeAsync(900);
    expect(host.save).not.toHaveBeenCalled();
    await vi.advanceTimersByTimeAsync(100);
    expect(host.save).toHaveBeenCalledTimes(1);
  });
  it("無効化と終了は予約を破棄する", async () => {
    for (const close of [false, true]) {
      const { autoSave, host, delay } = setup();
      autoSave.changed();
      if (close) autoSave.dispose();
      else {
        delay(undefined);
        autoSave.changed();
      }
      await vi.advanceTimersByTimeAsync(2000);
      expect(host.prepare).not.toHaveBeenCalled();
    }
  });
  it("手動保存が先に終われば保存しない", async () => {
    const { autoSave, host, dirty } = setup();
    autoSave.changed();
    dirty(false);
    await vi.advanceTimersByTimeAsync(1000);
    expect(host.save).not.toHaveBeenCalled();
  });
  it("IME変換中は通知せず延期し、確定後に保存する", async () => {
    const { autoSave, host } = setup();
    host.prepare.mockResolvedValue(false);
    autoSave.changed();
    await vi.advanceTimersByTimeAsync(3000);
    expect(host.save).not.toHaveBeenCalled();
    expect(host.error).not.toHaveBeenCalled();
    host.prepare.mockResolvedValue(true);
    await vi.advanceTimersByTimeAsync(1000);
    expect(host.save).toHaveBeenCalledTimes(1);
  });
  it("同期を待つ間の設定変更・終了では保存を開始しない", async () => {
    for (const close of [false, true]) {
      const { autoSave, host, delay } = setup();
      const ready = deferred<boolean>();
      host.prepare.mockReturnValue(ready.promise);
      autoSave.changed();
      await vi.advanceTimersByTimeAsync(1000);
      if (close) autoSave.dispose();
      else {
        delay(undefined);
        autoSave.changed();
      }
      ready.resolve(true);
      await vi.advanceTimersByTimeAsync(2000);
      expect(host.save).not.toHaveBeenCalled();
    }
  });
  it("保存中の追加編集は並行保存せず、完了後に改めて予約する", async () => {
    const { autoSave, host } = setup();
    const saving = deferred<boolean>();
    host.save.mockReturnValueOnce(saving.promise);
    autoSave.changed();
    await vi.advanceTimersByTimeAsync(1000);
    autoSave.changed();
    await vi.advanceTimersByTimeAsync(2000);
    expect(host.save).toHaveBeenCalledTimes(1);
    saving.resolve(true);
    await vi.advanceTimersByTimeAsync(999);
    expect(host.save).toHaveBeenCalledTimes(1);
    await vi.advanceTimersByTimeAsync(1);
    expect(host.save).toHaveBeenCalledTimes(2);
  });
  it("入力同期中の追加編集は待ち直してから保存する", async () => {
    const { autoSave, host } = setup();
    const ready = deferred<boolean>();
    host.prepare.mockReturnValueOnce(ready.promise);
    autoSave.changed();
    await vi.advanceTimersByTimeAsync(1000);
    autoSave.changed();
    ready.resolve(true);
    await vi.advanceTimersByTimeAsync(999);
    expect(host.save).not.toHaveBeenCalled();
    await vi.advanceTimersByTimeAsync(1);
    expect(host.save).toHaveBeenCalledTimes(1);
  });
  it("保存失敗は無限に再試行せず、次の編集で再試行する", async () => {
    const { autoSave, host } = setup();
    host.save.mockRejectedValueOnce(new Error("外部変更との競合"));
    autoSave.changed();
    await vi.advanceTimersByTimeAsync(10000);
    expect(host.save).toHaveBeenCalledTimes(1);
    expect(host.error).toHaveBeenCalledTimes(1);
    autoSave.changed();
    await vi.advanceTimersByTimeAsync(1000);
    expect(host.save).toHaveBeenCalledTimes(2);
  });
  it("reports a save that the API refuses, in English, and does not repeat the report for consecutive failures", async () => {
    const { autoSave, host } = setup();
    host.save.mockResolvedValue(false);
    autoSave.changed();
    await vi.advanceTimersByTimeAsync(1000);
    autoSave.changed();
    await vi.advanceTimersByTimeAsync(1000);
    expect(host.error).toHaveBeenCalledTimes(1);
    expect(host.error).toHaveBeenCalledWith(new Error("Could not save the document."));
  });
  it("文書を閉じた後の同期失敗は通知しない", async () => {
    const { autoSave, host } = setup();
    const ready = deferred<boolean>();
    host.prepare.mockReturnValue(
      ready.promise.then(() => {
        throw new Error("画面を閉じました");
      }),
    );
    autoSave.changed();
    await vi.advanceTimersByTimeAsync(1000);
    autoSave.dispose();
    ready.resolve(true);
    await vi.advanceTimersByTimeAsync(1000);
    expect(host.error).not.toHaveBeenCalled();
  });
  it("複数文書の待ち時間と終了を独立して扱う", async () => {
    const first = setup(),
      second = setup();
    first.autoSave.changed();
    second.autoSave.changed();
    first.autoSave.dispose();
    await vi.advanceTimersByTimeAsync(1000);
    expect(first.host.save).not.toHaveBeenCalled();
    expect(second.host.save).toHaveBeenCalledTimes(1);
  });
});

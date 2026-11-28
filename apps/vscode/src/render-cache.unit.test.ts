import { expect, it, vi } from "vitest";
import { RenderCache } from "./render-cache.ts";

it("同じ描画条件の同時要求と再取得を共有し、最後の1件だけを保持する", async () => {
  const cache = new RenderCache<string>(),
    render = vi.fn(async () => "PNG");
  const first = cache.get("slide-a/1280", render);
  expect(cache.get("slide-a/1280", render)).toBe(first);
  expect(await first).toBe("PNG");
  await cache.get("slide-a/1280", render);
  expect(render).toHaveBeenCalledTimes(1);
  await cache.get("slide-a/640", render);
  await cache.get("slide-a/1280", render);
  expect(render).toHaveBeenCalledTimes(3);
  cache.clear();
  await cache.get("slide-a/1280", render);
  expect(render).toHaveBeenCalledTimes(4);
});

it("失敗は再試行し、古い要求の失敗で新しいキャッシュを捨てない", async () => {
  const cache = new RenderCache<string>();
  let reject!: (error: Error) => void;
  const old = cache.get(
    "old",
    () =>
      new Promise((_, fail) => {
        reject = fail;
      }),
  );
  await Promise.resolve();
  const current = cache.get("new", async () => "最新");
  reject(new Error("失敗"));
  await expect(old).rejects.toThrow("失敗");
  expect(cache.get("new", async () => "使わない")).toBe(current);
  const fail = vi.fn(async () => {
    throw new Error("失敗");
  });
  await expect(cache.get("error", fail)).rejects.toThrow("失敗");
  await expect(cache.get("error", fail)).rejects.toThrow("失敗");
  expect(fail).toHaveBeenCalledTimes(2);
});

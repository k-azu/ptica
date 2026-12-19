import { expect, it } from "vitest";
import { OperationError } from "./apply.ts";
import { HookGuard } from "./editor-hook-guard.ts";

const reentry = (run: () => unknown) => {
  try {
    run();
  } catch (error) {
    return error instanceof OperationError ? error.code : error;
  }
  return undefined;
};

it("keeps the guard up after a nested run ends, until the outermost run ends", () => {
  const guard = new HookGuard();
  const inside: unknown[] = [];
  const outer = () =>
    guard.run(() => {
      guard.run(() => undefined);
      inside.push(reentry(() => guard.assertOutside()));
    });
  expect(reentry(outer)).toBe("hook-reentry");
  expect(inside).toEqual(["hook-reentry"]);
  expect(reentry(() => guard.assertOutside())).toBeUndefined();
});

it("fails the outer run for a reentry before a nested run, even when the hook caught the error", () => {
  const guard = new HookGuard();
  const outer = () =>
    guard.run(() => {
      reentry(() => guard.assertOutside());
      guard.run(() => undefined);
    });
  expect(reentry(outer)).toBe("hook-reentry");
});

it("fails the outer run for a reentry inside a nested run that the outer hook caught", () => {
  const guard = new HookGuard();
  const outer = () =>
    guard.run(() => {
      reentry(() => guard.run(() => reentry(() => guard.assertOutside())));
      return "done";
    });
  expect(reentry(outer)).toBe("hook-reentry");
  // The next run starts without the reentry of the failed one.
  expect(guard.run(() => "next")).toBe("next");
});

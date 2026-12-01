import { expect, it } from "vitest";
import { prepareValidator } from "../../../tools/ooxml-validate/global-setup.ts";

it("SDK不足をテスト開始前のエラーにする", () => {
  expect(() => prepareValidator(() => ({ status: 1, stdout: "", stderr: "" }))).toThrow(".NET SDK");
});
it("DLLだけ残った起動不能状態を再ビルドで修復する", () => {
  const calls: string[][] = [];
  let probes = 0;
  prepareValidator((args) => {
    calls.push(args);
    if (args[0] === "run")
      return ++probes === 1 ? { status: 1, stdout: "", stderr: "" } : { status: 2, stdout: "", stderr: "usage: ooxml-validate" };
    return { status: 0, stdout: "", stderr: "" };
  });
  expect(calls.filter((args) => args[0] === "build")).toHaveLength(2);
  expect(calls.some((args) => args.includes("-t:Rebuild"))).toBe(true);
});
it("再ビルド後も起動しなければ明示的に失敗する", () => {
  expect(() => prepareValidator((args) => ({ status: args[0] === "run" ? 1 : 0, stdout: "", stderr: "" }))).toThrow(
    "Cannot start the validator",
  );
});

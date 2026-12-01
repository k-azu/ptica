import { expect, it } from "vitest";
import { runBrowserCheck } from "./cli.ts";
import { checks } from "./registry.ts";

it.each([0, 1])("通常の検証の終了コード%sによらず、測定を別プロセスで最後まで実行する", (status) => {
  const runs: { name: string; phase: string }[] = [];
  const code = runBrowserCheck(undefined, [], (_command, _args, options) => {
    runs.push({ name: options.env!.PTICA_BROWSER_CASE!, phase: options.env!.PTICA_BROWSER_PHASE! });
    return { status: runs.length === 1 ? status : 0 };
  });
  expect(code).toBe(status);
  expect(runs).toEqual([
    { name: "", phase: "functional" },
    { name: "complexity-check", phase: "" },
    { name: "page-numbering-check", phase: "" },
  ]);
  const files = runs.flatMap(({ name }) =>
    name
      ? [checks[name]!.file]
      : Object.values(checks)
          .filter((check) => check.place === "A" && !check.isolated)
          .map((check) => check.file),
  );
  expect(files.sort()).toEqual(
    Object.values(checks)
      .filter((check) => check.place === "A")
      .map((check) => check.file)
      .sort(),
  );
});

it.each(["complexity-check", "page-numbering-check", "visual"])("%sを指定した実行へ他の検証を混ぜない", (name) => {
  let count = 0;
  expect(
    runBrowserCheck(name, ["--reference", "desktop"], (_command, args, options) => {
      expect(args.at(-2)).toBe("--output");
      expect(args.at(-1)).toContain(`${process.pid}-${name}`);
      count++;
      expect(options.env!.PTICA_BROWSER_CASE).toBe(name);
      expect(JSON.parse(options.env!.PTICA_CHECK_ARGS!)).toEqual(["--reference", "desktop"]);
      return { status: 1 };
    }),
  ).toBe(1);
  expect(count).toBe(1);
});

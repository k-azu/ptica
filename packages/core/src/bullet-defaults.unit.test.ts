import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { defaultBulletIndent } from "./bullet-defaults.ts";

const reference = JSON.parse(readFileSync(new URL("../../../tools/visual/fixtures/bullet-defaults.json", import.meta.url), "utf8")) as {
  cases: { id: string; kind: string; size: number; marginLeft: number; indent: number }[];
};
it.each(reference.cases)("PowerPointの標準ボタンで設定される$idのぶら下げ幅に一致する", (c) => {
  expect(defaultBulletIndent(c.size, c.kind === "number")).toBe(c.marginLeft);
  expect(-defaultBulletIndent(c.size, c.kind === "number")).toBe(c.indent);
});

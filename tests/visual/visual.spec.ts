import assert from "node:assert/strict";
import { checkArgs, measurementFonts, test } from "../playwright/fixtures.ts";
import { runVisual } from "./commands.ts";
import { POWERPOINT_TIMEOUT_MS } from "./powerpoint.ts";

test.use({ launchOptions: measurementFonts, deviceScaleFactor: 1 });
test("visual", async ({ page }) => {
  // PowerPointの出力は描画の比較とは別に上限を持つ。比較の時間はそのまま残す。
  if (checkArgs()[0] === "powerpoint") test.setTimeout(test.info().timeout + POWERPOINT_TIMEOUT_MS);
  assert.equal(await runVisual(checkArgs(), page), 0, "描画の比較結果が合格する");
});
